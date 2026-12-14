import asyncio
import json
import os
import re
import shutil
import subprocess
import sys
import time
import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from urllib.parse import urljoin, urlparse
from playwright.async_api import async_playwright, TimeoutError as PWTimeout

# ================= SETTINGS =================
# Everything can be overridden with environment variables (used by the GitHub workflow).
BASE = os.getenv("BASE_URL", "https://www.redgifs.com/explore")
LIST_URL = BASE + os.getenv("LIST_PATH", "/creators")

SCRAPER = os.getenv("SCRAPER", "api")                 # "api" (RedGifs API, default) | "browser" (Playwright)
CREATOR_ORDER = os.getenv("CREATOR_ORDER", "best")    # api discover order: best | latest | ...
MODE = os.getenv("MODE", "discover")                  # "discover" | "seed" | "add" | "html"
# add  = put the SEED usernames in the queue, then continue EVERYTHING that is still pending
# seed = only process the SEED usernames
SEED = [s for s in os.getenv("SEED", "kyliedesire1,petrabanx").split(",") if s.strip()]
LIST_HTML = os.getenv("LIST_HTML", "creators.html")

TARGET_CREATORS = int(os.getenv("TARGET_CREATORS") or 5)   # total creators in the sheet
MAX_VIDEOS = int(os.getenv("MAX_VIDEOS") or 30)            # videos per creator: 1, 30, ... ; 0 = ALL videos
ALL_VIDEOS = MAX_VIDEOS <= 0
MAX_STALE = 6 if ALL_VIDEOS else 3   # stop after this many scrolls in a row with nothing new
MAX_SCROLLS = 3000 if ALL_VIDEOS else 300
SCROLL_WAIT_MS = 6000      # how long to wait for new tiles after each scroll
ATTEMPTS = 3               # reload-and-retry per creator if below target
FETCH_WATCH_PAGE = os.getenv("FETCH_WATCH_PAGE", "0") == "1"   # open each /watch/ page (slow)
BLOCK_HEAVY = True
BLOCK_IMAGES = os.getenv("BLOCK_IMAGES", "0") == "1"   # keep 0: lazy-loaded thumbs need images to load
RESET_STATUS = os.getenv("RESET_STATUS", "0") == "1"     # revisit creators already marked done
VERIFY_FULL_THUMB = os.getenv("VERIFY_FULL_THUMB", "1") == "1"
DOWNLOAD_VIDEOS = os.getenv("DOWNLOAD_VIDEOS", "1") == "1"    # save the video files
DOWNLOAD_THUMBS = os.getenv("DOWNLOAD_THUMBS", "1") == "1"    # save the full-size thumbnail images
DOWNLOAD_DIR = os.getenv("DOWNLOAD_DIR", "downloads")        # downloads/<creator>/<id>.mp4
# 1 = one sub-folder per creator (redgif/<creator>/<id>.mp4)
# 0 = everything in ONE flat folder, no sub-folders (redgif/<id>.mp4)
CREATOR_FOLDERS = os.getenv("CREATOR_FOLDERS", "1") != "0"
DOWNLOAD_DELAY = float(os.getenv("DOWNLOAD_DELAY") or 1.0)   # seconds between videos
ENRICH_META = os.getenv("ENRICH_META", "1") == "1"           # fill description + hashtags from the API

# ---- Local Excel file (all data lives here; the workflow keeps it as a downloadable artifact) ----
DATA_FILE = os.getenv("DATA_FILE", "redgif_data.xlsx")
SAVE_EVERY = int(os.getenv("SAVE_EVERY") or 20)     # min seconds between file writes

# ---- Mega upload with multiple accounts (rclone remotes) - VIDEO/THUMBNAIL FILES ONLY ----
# MEGA_REMOTES = comma-separated rclone remote names in the order they should be filled,
# e.g. "mega1,mega2,mega3". Files go to the first account that stays under MEGA_LIMIT_GB;
# when it is full the next account is used.
MEGA_REMOTES = [r.strip().rstrip(":") for r in os.getenv("MEGA_REMOTES", "").split(",") if r.strip()]
MEGA_FOLDER = os.getenv("MEGA_FOLDER", "redgif")
MEGA_LIMIT = int(float(os.getenv("MEGA_LIMIT_GB") or 19.8) * 1024 ** 3)   # switch account at this usage
# Folders removed from EVERY account before anything else (then the trash is emptied). Never MEGA_FOLDER.
CLEAN_FOLDERS = [f.strip().strip("/") for f in os.getenv("CLEAN_FOLDERS", "redgifm").split(",") if f.strip().strip("/")]
MEGA_FULL = False                                                          # True when every account is full
MEGA_MIN_FREE = int(float(os.getenv("MEGA_MIN_FREE_GB") or 0.2) * 1024 ** 3)   # below this = account counts as full

# ---- GitHub time limit: a job may run 360 min max. Stop starting new work at RUN_MINUTES and
# ---- let the workflow start a follow-up run (unless Mega storage is full).
RUN_MINUTES = float(os.getenv("RUN_MINUTES") or 345)
START_TIME = time.time()
DEADLINE_HIT = False
RETRY_LATER = False      # a creator could not be fetched completely (rate limit etc.) -> follow-up run
PROGRESS = 0             # new videos listed + files downloaded in this run (guards against endless chains)


def time_up():
    global DEADLINE_HIT
    if time.time() - START_TIME > RUN_MINUTES * 60:
        DEADLINE_HIT = True
    return DEADLINE_HIT


def write_output(key, value):
    """tell the workflow whether a follow-up run is needed (GitHub step output)"""
    path = os.getenv("GITHUB_OUTPUT")
    if path:
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"{key}={value}\n")

RG_API = "https://api.redgifs.com/v2"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")

CREATOR_COLS = ["creator_path", "username", "display_name", "verified", "bio",
                "avatar_url", "post_count", "followers", "views", "links", "status"]
VIDEO_COLS = ["creator_path", "video_id", "title", "description", "hashtags",
              "watch_url", "thumbnail_full_url", "uploaded_at", "video_file", "thumbnail_file", "meta_checked",
              "mega_account"]

SEL = {
    "display_name": ".creatorInfo .userName",
    "avatar": ".creatorInfo .profileImage",
    "stats": ".creatorInfo .profileStats span",
    "bio": ".creatorInfo .profileBio",
    "bio_more": ".creatorInfo .profileBioToggle",
    "social": ".creatorInfo .socialItem a",
    "tile": ".tileItem",
}

TILE_JS = """els => els.map(e => {
    const ok = u => u && !u.startsWith('data:') && !u.includes('/static/') && !/placeholder|blank|spacer|pixel/i.test(u);
    const parts = s => (s || '').split(',').map(x => x.trim().split(/\\s+/)[0]).filter(Boolean);
    const img = e.querySelector('img.thumbnail') || e.querySelector('img');
    const srcset = img?.getAttribute('srcset') || img?.getAttribute('data-srcset')
                   || e.querySelector('picture source')?.getAttribute('srcset') || '';
    const sp = parts(srcset);
    let thumb = [img?.getAttribute('src'), img?.getAttribute('data-src'),
                 img?.currentSrc, sp[0]].find(ok) || '';
    if (!thumb) {                                   // background-image fallback
        const bg = e.querySelector('[style*="background-image"]')?.style.backgroundImage || '';
        const m = bg.match(/url\\(["']?(.*?)["']?\\)/);
        if (m && ok(m[1])) thumb = m[1];
    }
    const best = sp.length ? sp[sp.length - 1] : '';
    return {
        id: e.getAttribute('data-feed-item-id'),
        href: e.querySelector('a.clickArea')?.getAttribute('href'),
        thumb: thumb,
        thumb_best: ok(best) ? best : '',
        label: e.querySelector('a.clickArea')?.getAttribute('aria-label')
    };
})"""

# ================= EXCEL FILE (resume + save) =================
def _load(name, cols):
    """read one tab of the .xlsx; a damaged file stops the run instead of being overwritten"""
    if not os.path.exists(DATA_FILE):
        return pd.DataFrame(columns=cols)
    with pd.ExcelFile(DATA_FILE) as book:
        if name not in book.sheet_names:
            return pd.DataFrame(columns=cols)
        return book.parse(name, dtype=str, keep_default_na=False)


creators = _load("Creators", CREATOR_COLS)
videos = _load("Videos", VIDEO_COLS)

# migrate older files that lack columns / have a different order
for col in VIDEO_COLS:
    if col not in videos.columns:
        videos[col] = ""
videos = videos[VIDEO_COLS]
for col in CREATOR_COLS:
    if col not in creators.columns:
        creators[col] = ""
creators = creators[CREATOR_COLS]
# pandas 3 uses read-only string arrays; plain object columns allow in-place edits
creators = creators.astype(object)
videos = videos.astype(object)

_last_save = 0.0


def save(force=False):
    """Write both tabs to the .xlsx file. Throttled (SAVE_EVERY seconds) unless force=True."""
    global _last_save
    if not force and time.time() - _last_save < SAVE_EVERY:
        return
    try:
        book = Workbook()
        book.remove(book.active)
        for name, df, cols in (("Creators", creators, CREATOR_COLS), ("Videos", videos, VIDEO_COLS)):
            ws = book.create_sheet(name)
            ws.append(cols)
            for row in df[cols].astype(str).values.tolist():
                ws.append([ILLEGAL_CHARACTERS_RE.sub("", v)[:32767] for v in row])
                for cell in ws[ws.max_row]:
                    if cell.data_type == "f":        # scraped text starting with "=" is not a formula
                        cell.data_type = "s"
        book.save(DATA_FILE + ".tmp")
        os.replace(DATA_FILE + ".tmp", DATA_FILE)     # never leaves a half-written file
        _last_save = time.time()
    except Exception as e:
        print(f"  !! saving {DATA_FILE} failed: {type(e).__name__}: {str(e)[:150]}")


def unfreeze():
    """pandas 3 turns columns into read-only 'str' arrays after row-appends via .loc[len]=;
    cast back to plain object columns so .at[...] edits keep working."""
    global creators, videos
    creators = creators.astype(object).copy()
    videos = videos.astype(object).copy()


# ================= HELPERS =================
def tags_from(text):
    return " ".join(sorted(set(t.lower() for t in re.findall(r"#\w+", text or ""))))


def stat_num(text):
    m = re.search(r"([\d,.]+)\s*([KkMm]?)", text or "")
    if not m:
        return ""
    try:
        n = float(m.group(1).replace(",", ""))
    except ValueError:
        return ""
    n *= {"k": 1_000, "m": 1_000_000}.get(m.group(2).lower(), 1)
    return str(int(n))


def add_creator_paths(paths):
    global creators
    known = set(creators["creator_path"])
    added = 0
    for h in paths:
        if MODE not in ("seed", "add") and len(creators) >= TARGET_CREATORS:
            break
        if not h or not h.startswith("/users/") or h in known:
            continue
        known.add(h)
        creators.loc[len(creators)] = [h, h.rsplit("/", 1)[-1], "", "", "", "", "", "", "", "", "pending"]
        added += 1
    unfreeze()
    save(force=True)
    print(f"added {added} new creators; total {len(creators)} (target {TARGET_CREATORS})")


def absu(u):
    if not u or "/static/" in u or u.startswith("data:"):
        return ""
    return urljoin(BASE, u)


MOBILE_RE = re.compile(r"-(mobile|small|thumb)\.\w+(\?.*)?$", re.I)


def is_bad_url(u):
    """empty, site URL, placeholder, or still the small '-mobile' size"""
    return ((not u) or u in (BASE, LIST_URL) or "/static/" in u
            or u.startswith("data:") or bool(MOBILE_RE.search(u)))


def post_total(profile_or_row):
    v = str(profile_or_row.get("post_count", "") if hasattr(profile_or_row, "get") else "")
    return int(v) if v.isdigit() else None


def target_for(pc):
    """How many videos we want for a creator with `pc` posts (None = unknown)."""
    if ALL_VIDEOS:
        return pc                       # None -> unknown, scroll until nothing new
    return min(MAX_VIDEOS, pc) if pc is not None else MAX_VIDEOS


def poster_url(thumb):
    """RedGifs' biggest still image is the '-poster.jpg' next to the '-mobile.jpg' thumb."""
    base = re.sub(r"\?.*$", "", thumb)
    root = re.sub(r"-(mobile|small|thumb)\.\w+$", "", base)
    return f"{root}-poster.jpg"


_thumb_cache = {}


async def full_thumb(ctx_request, t):
    """Return the full-size (poster) image URL for a tile, never the mobile one."""
    thumb = absu(t.get("thumb"))
    best = absu(t.get("thumb_best"))
    if best and not MOBILE_RE.search(best):
        return best                      # page already offers a bigger one
    if not thumb:
        return ""
    if not MOBILE_RE.search(thumb):
        return thumb                     # already full size
    if thumb in _thumb_cache:
        return _thumb_cache[thumb]
    poster = poster_url(thumb)
    result = poster                      # pattern is known; used even if the HEAD check is blocked
    if VERIFY_FULL_THUMB:
        try:
            r = await ctx_request.head(poster, timeout=8000)
            if r.status == 404:          # poster really missing -> keep the original image
                result = thumb
        except Exception:
            pass
    _thumb_cache[thumb] = result
    return result


async def block_heavy(route):
    rt = route.request.resource_type
    if rt in ("media", "font") or (BLOCK_IMAGES and rt == "image"):
        await route.abort()
    else:
        await route.continue_()


async def new_page(p):
    b = await p.chromium.launch(headless=True, args=["--no-sandbox"])
    ctx = await b.new_context(user_agent=UA, viewport={"width": 1366, "height": 900}, locale="en-US")
    page = await ctx.new_page()
    if BLOCK_HEAVY:
        await page.route("**/*", block_heavy)
    return b, page


async def debug_dump(page, tag):
    tag = re.sub(r"\W+", "_", tag)[:40]
    try:
        await page.screenshot(path=f"debug_{tag}.png", full_page=True)
        with open(f"debug_{tag}.html", "w", encoding="utf-8") as f:
            f.write(await page.content())
        print(f"  saved debug_{tag}.png / .html  (title: {await page.title()!r})")
    except Exception as e:
        print("  could not save debug:", e)


async def safe_goto(page, url, selector, tries=3):
    for attempt in range(1, tries + 1):
        try:
            resp = await page.goto(url, wait_until="domcontentloaded", timeout=60000)
            status = resp.status if resp else None
            if status in (403, 429, 503):
                print(f"  blocked by site (HTTP {status}) at {url}")
                await debug_dump(page, url.rsplit("/", 1)[-1] or "page")
                return False
            await page.wait_for_selector(selector, timeout=45000)
            return True
        except PWTimeout:
            print(f"  attempt {attempt}/{tries} timed out: {url}")
            await page.wait_for_timeout(3000 * attempt)
        except Exception as e:
            print(f"  attempt {attempt}/{tries} error: {type(e).__name__}: {str(e)[:120]}")
            await page.wait_for_timeout(3000 * attempt)
    await debug_dump(page, url.rsplit("/", 1)[-1] or "page")
    return False


async def collect_items(page, selector, js, key, enough, label=""):
    """Scroll and collect items into a dict WHILE scrolling.
    Keeps going while new items appear; stops after MAX_STALE scrolls in a row
    with nothing new, or as soon as `enough` unique items are collected."""
    found = {}

    async def grab():
        for it in await page.eval_on_selector_all(selector, js):
            k = it.get(key)
            if not k:
                continue
            old = found.get(k)
            if old is None:
                found[k] = it
            else:                       # fill fields that were empty the first time (lazy-load)
                for f, v in it.items():
                    if v and not old.get(f):
                        old[f] = v

    await grab()
    stale = 0
    for _ in range(MAX_SCROLLS):                           # hard safety cap
        if len(found) >= enough or stale >= MAX_STALE:
            break
        before = len(found)
        for _ in range(4):
            await page.mouse.wheel(0, 900)
            await page.wait_for_timeout(250)
            await grab()
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        for _ in range(SCROLL_WAIT_MS // 500):             # wait for lazy-load
            await page.wait_for_timeout(500)
            await grab()
            if len(found) > before:
                break
        stale = 0 if len(found) > before else stale + 1
        print(f"  {label} scroll -> {len(found)} found (stale {stale}/{MAX_STALE})")
    return list(found.values())


# ================= STEP 1: creator paths =================
async def paths_from_live():
    async with async_playwright() as p:
        b, page = await new_page(p)
        paths = []
        if await safe_goto(page, LIST_URL, ".gifList .tileItem a.clickArea"):
            items = await collect_items(
                page, ".gifList .tileItem",
                "els => els.map(e => ({href: e.querySelector('a.clickArea')?.getAttribute('href')}))",
                key="href", enough=TARGET_CREATORS + 10, label="creators")
            paths = [i["href"] for i in items if i["href"].startswith("/users/")]
        await b.close()
    return paths


def paths_from_html(file):
    from bs4 import BeautifulSoup
    if not os.path.exists(file):
        print(f"  {file} not found")
        return []
    with open(file, encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "lxml")
    out = []
    for a in soup.select(".gifList .tileItem a.clickArea"):
        h = a.get("href")
        if h and h.startswith("/users/") and h not in out:
            out.append(h)
    return out


def paths_from_seed():
    return [f"/users/{u.strip().strip('/')}" for u in SEED if u.strip()]


async def get_creator_paths():
    need = TARGET_CREATORS - len(creators)
    if MODE not in ("seed", "add") and need <= 0:
        print("creator target already met")
        return
    if MODE == "discover":
        paths = await paths_from_live()
        if len(paths) < need:
            print("live discovery found too few -> adding saved HTML, then SEED")
            paths += paths_from_html(LIST_HTML) + paths_from_seed()
    elif MODE == "html":
        paths = paths_from_html(LIST_HTML)
    else:
        paths = paths_from_seed()
    add_creator_paths(paths)


# ================= STEP 2: creator profile + video tiles =================
async def read_profile(page):
    try:
        btn = await page.query_selector(SEL["bio_more"])
        if btn:
            await btn.click(timeout=2000)
    except Exception:
        pass
    profile = await page.evaluate("""(S) => {
        const q = s => document.querySelector(s);
        const stats = {};
        document.querySelectorAll(S.stats).forEach(sp => {
            const num = sp.querySelector('strong')?.textContent.trim() || '';
            stats[sp.textContent.replace(num, '').trim().toLowerCase()] = num;
        });
        const name = q(S.display_name);
        return {
            display_name: name ? [...name.childNodes].filter(n => n.nodeType === 3)
                                 .map(n => n.textContent).join('').trim() : '',
            verified: q('.creatorInfo .VerifiedIcon') ? 'yes' : 'no',
            avatar_url: q(S.avatar)?.getAttribute('src') || '',
            bio: q(S.bio)?.textContent.trim() || '',
            post_count: stats['posts'] || '',
            followers: stats['followers'] || '',
            views: stats['views'] || '',
            links: [...document.querySelectorAll(S.social)]
                .map(a => a.querySelector('.link')?.textContent.trim())
                .filter(Boolean).join(' | ')
        };
    }""", SEL)
    for k in ("post_count", "followers", "views"):
        profile[k] = stat_num(profile[k])
    return profile


async def hydrate_thumbs(page, tiles):
    """Scroll each tile that still has no real thumbnail into view and re-read it."""
    missing = [t for t in tiles if not t.get("thumb") and t.get("id")]
    if missing:
        print(f"  hydrating {len(missing)} tiles without thumbnails")
    for t in missing:
        sel = f'[data-feed-item-id="{t["id"]}"]'
        try:
            loc = page.locator(sel).first
            await loc.scroll_into_view_if_needed(timeout=3000)
        except Exception:
            continue                      # tile no longer in the DOM (virtualised list)
        for _ in range(10):               # up to ~3s for the lazy image to swap in
            await page.wait_for_timeout(300)
            try:
                res = await page.eval_on_selector_all(sel, TILE_JS)
            except Exception:
                break
            if res and res[0].get("thumb"):
                t["thumb"] = res[0]["thumb"]
                t["thumb_best"] = res[0].get("thumb_best") or t.get("thumb_best", "")
                break


async def scrape_creator(page, path, need):
    """one attempt: load profile, scroll-collect up to `need` new video tiles"""
    if not await safe_goto(page, urljoin(BASE, path), SEL["tile"]):
        return None
    profile = await read_profile(page)
    if ALL_VIDEOS:
        pc = post_total(profile)
        need = pc + 5 if pc is not None else 10**9
    tile_sel = ".ProfileGifList .tileItem" if await page.locator(".ProfileGifList .tileItem").count() else SEL["tile"]
    tiles = await collect_items(page, tile_sel, TILE_JS, key="id",
                                enough=need, label=path.rsplit("/", 1)[-1])
    await hydrate_thumbs(page, tiles)
    return profile, tiles


# ================= STEP 3: /watch/ page (optional) =================
async def watch_details(page, url):
    await page.goto(url, wait_until="domcontentloaded", timeout=60000)
    await page.wait_for_timeout(1500)
    return await page.evaluate("""() => ({
        title: document.querySelector('meta[property="og:title"]')?.content || document.title || '',
        desc: document.querySelector('meta[property="og:description"]')?.content
              || document.querySelector('meta[name="description"]')?.content || '',
        time: document.querySelector('time')?.getAttribute('datetime') || ''
    })""")


# ================= STEP 4: API metadata + downloads + Mega upload =================
# RedGifs media links are tied to the IP + User-Agent that asked the API for them,
# so the API call and the download both use the same requests.Session (same UA, same IP).
def _session():
    sess = requests.Session()
    sess.headers.update({"User-Agent": UA,
                         "Referer": "https://www.redgifs.com/",
                         "Origin": "https://www.redgifs.com"})
    return sess


def _api_token(sess):
    r = sess.get(f"{RG_API}/auth/temporary", timeout=30)
    r.raise_for_status()
    return r.json()["token"]


def _api_gif(sess, token, vid):
    """returns (gif dict, token) - refreshes the token once if it expired"""
    for attempt in range(3):
        r = sess.get(f"{RG_API}/gifs/{vid.lower()}",
                     headers={"Authorization": f"Bearer {token}"}, timeout=30)
        if r.status_code == 401:
            token = _api_token(sess)
            continue
        if r.status_code == 429:
            time.sleep(10 * (attempt + 1))
            continue
        r.raise_for_status()
        return r.json()["gif"], token
    raise RuntimeError("API kept refusing (401/429)")


def _fetch_file(sess, url, dest):
    tmp = dest + ".part"
    with sess.get(url, stream=True, timeout=120) as r:
        r.raise_for_status()
        with open(tmp, "wb") as f:
            for chunk in r.iter_content(1 << 20):
                f.write(chunk)
    os.replace(tmp, dest)


def _ext(url, default):
    return os.path.splitext(urlparse(url).path)[1] or default


# ---------- Mega: multi-account rotation (video + thumbnail files only) ----------
_mega_used = {}          # remote -> bytes used (read once via `rclone about`, then tracked locally)


def _mega_about(remote):
    """bytes used on the whole account (this is what Mega counts against the 20 GB)"""
    try:
        r = subprocess.run(["rclone", "about", f"{remote}:", "--json"],
                           capture_output=True, text=True, timeout=180)
        return int(json.loads(r.stdout).get("used") or 0)
    except Exception as e:
        print(f"  could not read usage of {remote}: {str(e)[:80]}")
        return None


def _rclone(*args):
    try:
        return subprocess.run(["rclone", *args], capture_output=True, text=True, timeout=900)
    except subprocess.TimeoutExpired:
        return subprocess.CompletedProcess(args, 1, "", "rclone timed out")


def _used_text(remote):
    used = _mega_about(remote)
    return "?" if used is None else f"{used / 1024 ** 3:.2f} GB"


def mega_cleanup():
    """Runs BEFORE scraping/downloading/uploading, on every account:
    permanently delete CLEAN_FOLDERS if present, empty the trash, show the space."""
    if not MEGA_REMOTES or not shutil.which("rclone"):
        return
    for remote in MEGA_REMOTES:
        print(f"cleaning {remote}: used before = {_used_text(remote)}")
        for folder in CLEAN_FOLDERS:
            if folder.lower() == MEGA_FOLDER.strip("/").lower():
                print(f"  !! not deleting '{folder}': it is the upload folder")
                continue
            for _ in range(10):          # Mega allows several folders with the same name
                ls = _rclone("lsf", f"{remote}:", "--dirs-only")
                if ls.returncode != 0:
                    print(f"  !! cannot list {remote}: {ls.stderr.strip()[-200:]}")
                    break
                if folder not in [d.rstrip("/") for d in ls.stdout.splitlines()]:
                    print(f"  no folder '{folder}'")
                    break
                res = _rclone("purge", f"{remote}:{folder}", "--mega-hard-delete")
                if res.returncode != 0:
                    print(f"  !! delete of '{folder}' failed: {res.stderr.strip()[-200:]}")
                    break
                print(f"  deleted folder '{folder}'")
        res = _rclone("cleanup", f"{remote}:")
        print("  trash emptied" if res.returncode == 0
              else f"  !! emptying trash failed: {res.stderr.strip()[-200:]}")
        print(f"  used after = {_used_text(remote)}")


def mega_pick(size):
    """first account that can still take `size` more bytes without passing MEGA_LIMIT"""
    for r in MEGA_REMOTES:
        if r not in _mega_used:
            u = _mega_about(r)
            _mega_used[r] = u if u is not None else 0
            print(f"  {r}: {_mega_used[r] / 1024 ** 3:.2f} GB used")
        if _mega_used[r] + size <= MEGA_LIMIT:
            return r
    return None


def mega_push():
    """Upload downloaded video/thumbnail files one by one, moving to the next Mega account
    when one is full. Records the account of each video in the .xlsx (column mega_account).
    The .xlsx itself is never sent to Mega."""
    global MEGA_FULL
    if not MEGA_REMOTES:
        return
    if not shutil.which("rclone"):
        print("  MEGA_REMOTES is set but rclone is not installed - skipping upload")
        return
    flags = ["--retries", "5", "--low-level-retries", "10"]
    if os.path.isdir(DOWNLOAD_DIR) and not MEGA_FULL:
        for root, _, files in os.walk(DOWNLOAD_DIR):
            for fn in sorted(files):
                if fn.endswith(".part"):
                    continue
                src = os.path.join(root, fn)
                size = os.path.getsize(src)
                remote = mega_pick(size)
                if remote is None:
                    MEGA_FULL = True
                    print("  !! ALL Mega accounts are full - add another account to the RCLONE_CONF secret")
                    break
                rel = (os.path.relpath(src, DOWNLOAD_DIR).replace(os.sep, "/")
                       if CREATOR_FOLDERS else fn)          # flat mode: no sub-folders on Mega either
                res = subprocess.run(["rclone", "moveto", src, f"{remote}:{MEGA_FOLDER}/{rel}", *flags])
                if res.returncode == 0:
                    _mega_used[remote] += size
                    if fn.rsplit(".", 1)[-1].lower() in ("mp4", "webm", "mov"):
                        videos.loc[videos["video_file"] == fn, "mega_account"] = remote
            if MEGA_FULL:
                break
        for root, dirs, _ in os.walk(DOWNLOAD_DIR, topdown=False):   # remove emptied folders
            for d in dirs:
                try:
                    os.rmdir(os.path.join(root, d))
                except OSError:
                    pass
    save()        # record mega_account values in the .xlsx (throttled; final force-save is in run())


def mega_all_full():
    """True when every Mega account is (almost) full - checked once at the start of a run"""
    return bool(MEGA_REMOTES) and bool(shutil.which("rclone")) and mega_pick(MEGA_MIN_FREE) is None


def revert_leftovers():
    """Files still on the runner were NOT uploaded to Mega (storage full / upload failed).
    Clear their names in the Excel file so the next run downloads them again."""
    if not MEGA_REMOTES or not os.path.isdir(DOWNLOAD_DIR):
        return
    n = 0
    for root, _, files in os.walk(DOWNLOAD_DIR):
        for fn in files:
            if fn.endswith(".part"):
                continue
            if "-poster" in fn:
                videos.loc[videos["thumbnail_file"] == fn, "thumbnail_file"] = ""
            elif fn.rsplit(".", 1)[-1].lower() in ("mp4", "webm", "mov"):
                videos.loc[videos["video_file"] == fn, "video_file"] = ""
            n += 1
    if n:
        print(f"  {n} files were not uploaded to Mega -> marked as pending again in the Excel file")


def download_all():
    """For every row still missing something: fetch description/hashtags from the API and
    download the video + thumbnail. Safe to re-run - the Excel file records what is done
    (filenames, meta_checked). Files are uploaded to Mega every few videos.
    In seed mode only the seeded creators are processed (single-creator runs)."""
    global PROGRESS
    if not (DOWNLOAD_VIDEOS or DOWNLOAD_THUMBS or ENRICH_META) or videos.empty:
        return
    unfreeze()
    sess, token = _session(), None
    # seed mode -> restrict downloads to the usernames listed in SEED
    only = {u.rsplit("/", 1)[-1].lower() for u in paths_from_seed()} if MODE == "seed" else None
    rows = []
    for idx in videos.index:
        if only and videos.at[idx, "creator_path"].rsplit("/", 1)[-1].lower() not in only:
            continue
        need_v = DOWNLOAD_VIDEOS and not videos.at[idx, "video_file"]
        need_t = DOWNLOAD_THUMBS and not videos.at[idx, "thumbnail_file"]
        need_m = ENRICH_META and not videos.at[idx, "meta_checked"]
        if need_v or need_t or need_m:
            rows.append((idx, need_v, need_t, need_m))
    print(f"\nAPI/download pass for {len(rows)} videos -> {DOWNLOAD_DIR}/ "
          f"[{'per-creator folders' if CREATOR_FOLDERS else 'single flat folder'}] "
          f"{('-> ' + ','.join(MEGA_REMOTES)) if MEGA_REMOTES else ''}")

    for n, (idx, need_v, need_t, need_m) in enumerate(rows, 1):
        if MEGA_FULL:
            print("  stopping downloads: all Mega accounts are full "
                  "(the rest stays pending in the Excel file for the next run)")
            break
        if time_up():
            print("  time budget reached - stopping downloads (rest continues in the next run)")
            break
        row = videos.loc[idx]
        vid = row["video_id"]
        cdir = (os.path.join(DOWNLOAD_DIR, row["creator_path"].rsplit("/", 1)[-1])
                if CREATOR_FOLDERS else DOWNLOAD_DIR)
        gif = {}
        try:
            if token is None:
                token = _api_token(sess)
            gif, token = _api_gif(sess, token, vid)
        except Exception as e:
            print(f"  [{n}/{len(rows)}] {vid}: API failed ({str(e)[:80]})")
        urls = gif.get("urls") or {}

        if need_m and gif:
            desc = (gif.get("description") or "").strip()
            tags = [t for t in (gif.get("tags") or []) if t]
            api_tags = " ".join("#" + re.sub(r"\W+", "", t.lower()) for t in tags)
            if desc and not videos.at[idx, "description"]:
                videos.at[idx, "description"] = desc
            merged = set((videos.at[idx, "hashtags"] + " " + api_tags + " " + tags_from(desc)).split())
            videos.at[idx, "hashtags"] = " ".join(sorted(merged))
            videos.at[idx, "meta_checked"] = "1"

        if need_v:
            vurl = urls.get("hd") or urls.get("sd")
            if vurl:
                os.makedirs(cdir, exist_ok=True)
                dest = os.path.join(cdir, vid + _ext(vurl, ".mp4"))
                try:
                    if not os.path.exists(dest):
                        _fetch_file(sess, vurl, dest)
                    videos.at[idx, "video_file"] = os.path.basename(dest)
                except Exception as e:
                    print(f"  [{n}/{len(rows)}] {vid}: video failed ({str(e)[:80]})")

        if need_t:
            for turl in (urls.get("poster"), row["thumbnail_full_url"], urls.get("thumbnail")):
                if not turl:
                    continue
                os.makedirs(cdir, exist_ok=True)
                dest = os.path.join(cdir, vid + "-poster" + _ext(turl, ".jpg"))
                try:
                    if not os.path.exists(dest):
                        _fetch_file(sess, turl, dest)
                    videos.at[idx, "thumbnail_file"] = os.path.basename(dest)
                    break
                except Exception as e:
                    print(f"  [{n}/{len(rows)}] {vid}: thumbnail failed ({str(e)[:80]})")

        if videos.at[idx, "video_file"] or videos.at[idx, "thumbnail_file"]:
            PROGRESS += 1
        if n % 10 == 0 or n == len(rows):
            save()
            mega_push()
            print(f"  processed {n}/{len(rows)}")
        time.sleep(DOWNLOAD_DELAY)
    save(force=True)
    mega_push()


# ================= API SCRAPER (default; no browser needed) =================
class RG:
    """Tiny RedGifs API client: temporary token, retry on 401/429, same UA/IP for everything."""
    def __init__(self):
        self.s = _session()
        self.token = None

    def get(self, path, **params):
        last = None
        for attempt in range(8):
            if not self.token:
                self.token = _api_token(self.s)
            url = path if path.startswith("http") else f"{RG_API}{path}"
            r = self.s.get(url, params=params, timeout=30,
                           headers={"Authorization": f"Bearer {self.token}"})
            if r.status_code == 401:
                self.token = None
                continue
            if r.status_code == 429:
                try:
                    wait = int(r.headers.get("Retry-After", ""))
                except ValueError:
                    wait = 0
                wait = min(max(wait, 15 * (attempt + 1)), 180)
                print(f"  rate limited (429) - waiting {wait}s")
                time.sleep(wait)
                continue
            if r.status_code >= 400:
                last = f"HTTP {r.status_code}: {r.text[:150]}"
                break
            return r.json()
        raise RuntimeError(last or "API refused (401/429)")


PROFILE_CACHE = {}


def api_discover(rg, need):
    paths, page = [], 1
    order = CREATOR_ORDER
    while len(paths) < need + 10 and page <= 30:
        try:
            data = rg.get("/creators/search", page=page, order=order)
        except Exception as e:
            if order != "latest":
                print(f"  creators order '{order}' failed ({str(e)[:80]}) -> trying 'latest'")
                order = "latest"
                continue
            print("  creator discovery failed:", str(e)[:120])
            break
        items = data.get("items") or data.get("creators") or []
        if not items:
            break
        for it in items:
            if it.get("username"):
                PROFILE_CACHE[it["username"].lower()] = it
                paths.append(f"/users/{it['username']}")
        if page >= (data.get("pages") or page):
            break
        page += 1
        time.sleep(0.5)
    return paths


def get_creator_paths_api(rg):
    need = TARGET_CREATORS - len(creators)
    if MODE not in ("seed", "add") and need <= 0:
        print("creator target already met")
        return
    if MODE == "discover":
        paths = api_discover(rg, need)
        if len(paths) < need:
            print("API discovery found too few -> adding saved HTML, then SEED")
            paths += paths_from_html(LIST_HTML) + paths_from_seed()
    elif MODE == "html":
        paths = paths_from_html(LIST_HTML)
    else:
        paths = paths_from_seed()
    add_creator_paths(paths)


def _profile_from(u, username):
    links = []
    for l in (u.get("links") or []):
        links.append((l.get("url") or l.get("title") or "") if isinstance(l, dict) else str(l))

    def num(*keys):
        for k in keys:
            if u.get(k) is not None:
                return str(u[k])
        return ""
    return {
        "display_name": u.get("name") or username,
        "verified": "yes" if u.get("verified") else "no",
        "avatar_url": u.get("profileImageUrl") or u.get("profile_image_url") or "",
        "bio": (u.get("description") or "").strip(),
        "post_count": num("publishedGifs", "gifs"),
        "followers": num("followers"),
        "views": num("views"),
        "links": " | ".join(x for x in links if x),
    }


def api_profile(rg, username, search_users=None):
    """Try several sources, newest-style first; never raises (a missing profile must not block videos)."""
    sources = []
    cached = PROFILE_CACHE.get(username.lower())
    if cached:
        sources.append(("creator list", cached))
    for u in (search_users or []):
        if (u.get("username") or "").lower() == username.lower():
            sources.append(("video search", u))
    for label, url in (("v2", f"/users/{username}"), ("v1", f"https://api.redgifs.com/v1/users/{username}")):
        try:
            data = rg.get(url)
            sources.append((label, data.get("user") or data))
        except Exception as e:
            print(f"  profile endpoint {label} failed: {str(e)[:70]}")
    for label, u in sources:
        if u and (u.get("name") or u.get("username")):
            print(f"  profile from {label}")
            return _profile_from(u, username)
    print("  no profile data found - continuing with videos only")
    return _profile_from({}, username)


LIST_ORDERS = ["recent", "oldest", "top", "trending", "best", "latest"]   # each one reaches max 8000 videos
MAX_API_PAGE = 100


def api_user_gifs(rg, username, limit):
    """Newest first; limit=None -> everything the API will give.
    RedGifs refuses pages past 100 (8000 videos) per ordering, so for bigger creators the
    listing is repeated with other orderings (oldest first, top, ...) and merged by id.
    returns (gifs, users-from-first-page, complete). complete=False after a transient API error
    (the gifs fetched so far are KEPT)."""
    out, seen, users, total = [], set(), [], None
    for order in LIST_ORDERS:
        page, got_new = 1, 0
        while True:
            try:
                data = rg.get(f"/users/{username}/search", page=page, count=80, order=order, type="g")
            except Exception as e:
                msg = str(e)
                if "HTTP 400" in msg or "BadPageNumber" in msg:     # order not supported / page cap reached
                    break
                if not out:
                    raise
                print(f"  {username}: stopped ({msg[:80]}) - keeping {len(out)} gifs, resuming next run")
                return (out[:limit] if limit else out), users, False
            gifs = data.get("gifs") or []
            if not users:
                users = data.get("users") or []
            if total is None:
                total = data.get("total")
            for g in gifs:
                if g.get("id") and g["id"] not in seen:
                    seen.add(g["id"])
                    out.append(g)
                    got_new += 1
            pages = data.get("pages") or 1
            print(f"  {username}: [{order}] page {page}/{pages} -> {len(out)} unique gifs")
            if (not gifs or page >= pages or page >= MAX_API_PAGE or (limit and len(out) >= limit)
                    or (total is not None and len(out) >= int(total))):
                break
            page += 1
            time.sleep(0.5)
        if limit and len(out) >= limit:
            break
        if total is not None and len(out) >= int(total):
            break                                   # got everything
        if order == "recent" and (total is None or int(total) <= MAX_API_PAGE * 80):
            break                                   # one ordering covers the whole creator
        if got_new == 0 and order != "recent":
            continue
    if total is not None and len(out) < int(total) and not limit:
        print(f"  {username}: API only exposes {len(out)} of {total} videos")
    return (out[:limit] if limit else out), users, True


def run_api(pending, rg):
    global videos, RETRY_LATER, PROGRESS
    for path in pending:
        if time_up():
            print("  time budget reached - remaining creators continue in the next run")
            break
        username = path.rsplit("/", 1)[-1]
        print("->", path)
        i = creators.index[creators.creator_path == path][0]

        have = int((videos["creator_path"] == path).sum())
        want = None if ALL_VIDEOS else MAX_VIDEOS
        try:
            gifs, users, complete = api_user_gifs(rg, username, None if want is None else want + have)
        except Exception as e:
            msg = str(e)
            print("  gif list failed:", msg[:150])
            if "404" in msg:                       # creator no longer exists
                creators.at[i, "status"] = "missing"
                save()
            else:
                RETRY_LATER = True                 # rate limit etc. -> try again in a follow-up run
            continue
        if not complete:
            RETRY_LATER = True

        profile = api_profile(rg, username, users)
        for k, v in profile.items():
            if v or not creators.at[i, k]:
                creators.at[i, k] = v

        known = set(videos["video_id"])
        added = 0
        for g in gifs:
            gid = g.get("id")
            if not gid or gid in known:
                continue
            if want is not None and have + added >= want:
                break
            desc = (g.get("description") or "").strip()
            tags = [t for t in (g.get("tags") or []) if t]
            hashtags = set("#" + re.sub(r"\W+", "", t.lower()) for t in tags) | set(tags_from(desc).split())
            urls = g.get("urls") or {}
            created = g.get("createDate")
            uploaded = ""
            if isinstance(created, (int, float)):
                uploaded = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(created))
            poster = urls.get("poster") or ""
            videos.loc[len(videos)] = [path, gid, (g.get("title") or "").strip(), desc,
                                       " ".join(sorted(h for h in hashtags if len(h) > 1)),
                                       f"https://www.redgifs.com/watch/{gid}", poster, uploaded,
                                       "", "", "1", ""]
            known.add(gid)
            added += 1
        unfreeze()
        PROGRESS += added

        total = have + added
        expected = target_for(post_total(profile))
        exhausted = complete and (want is None or len(gifs) < want + have)   # API had no more videos to give
        creators.at[i, "status"] = ("done" if (expected is None or total >= expected or exhausted) else "partial") if complete else "partial"
        save()
        print(f"  {creators.at[i, 'status']}: {total} videos (posts on profile: {profile['post_count'] or '?'})")


# ================= RUN =================
def compute_pending():
    def bad_thumb_mask():
        return videos["thumbnail_full_url"].map(is_bad_url)

    need_fix = set(videos.loc[bad_thumb_mask(), "creator_path"])

    def needs_more(path):
        row = creators.loc[creators.creator_path == path].iloc[0]
        have = int((videos["creator_path"] == path).sum())
        tgt = target_for(post_total(row))
        return tgt is not None and have < tgt

    def status_of(p):
        return creators.loc[creators.creator_path == p, "status"].iloc[0]

    pending = [p for p in creators["creator_path"]
               if status_of(p) != "missing"
               and (status_of(p) != "done" or p in need_fix or needs_more(p))]
    if MODE == "seed":                      # seed mode = only the creators you listed
        wanted = set(paths_from_seed())
        pending = [p for p in pending if p in wanted]
    print("creators to process:", len(pending))
    return pending


async def run_browser(pending):
    global creators, videos
    def bad_thumb_mask():
        return videos["thumbnail_full_url"].map(is_bad_url)

    async with async_playwright() as p:
        b, page = await new_page(p)
        for path in pending:
            if time_up():
                print("  time budget reached - remaining creators continue in the next run")
                break
            print("->", path)
            i = creators.index[creators.creator_path == path][0]
            collected, profile, all_tiles = {}, None, {}

            for attempt in range(1, ATTEMPTS + 1):
                have = int((videos["creator_path"] == path).sum())
                if profile:
                    tgt = target_for(post_total(profile))
                    if tgt is not None and have + len(collected) >= tgt:
                        break
                result = await scrape_creator(page, path, need=10**9 if ALL_VIDEOS else MAX_VIDEOS + 10)
                if result is None:
                    print(f"  attempt {attempt}/{ATTEMPTS}: page did not load")
                    continue
                profile, tiles = result
                for t in tiles:
                    if t["id"]:
                        all_tiles[t["id"]] = t
                known = set(videos["video_id"])
                for t in tiles:
                    if t["id"] and t["id"] not in known:
                        collected.setdefault(t["id"], t)

                expected = target_for(post_total(profile))
                if expected is None or have + len(collected) >= expected:
                    break                      # unknown total (all-mode): one full scroll is all we can do
                print(f"  attempt {attempt}/{ATTEMPTS}: {have + len(collected)}/{expected} -> retrying")

            if not profile:
                print("  skipped (never loaded)")
                continue
            for k, v in profile.items():
                creators.at[i, k] = v

            # backfill thumbnails that were saved empty / as the site URL on earlier runs
            mask = (videos["creator_path"] == path) & bad_thumb_mask()
            for idx in videos.index[mask]:
                t = all_tiles.get(videos.at[idx, "video_id"])
                if t and t.get("thumb"):
                    videos.at[idx, "thumbnail_full_url"] = await full_thumb(page.context.request, t)

            have = int((videos["creator_path"] == path).sum())
            todo = list(collected.values())
            if not ALL_VIDEOS:
                todo = todo[:max(0, MAX_VIDEOS - have)]
            for t in todo:
                watch_url = urljoin(BASE, t["href"] or f"/watch/{t['id']}")
                label = t.get("label") or ""
                m = re.search(r"uploaded by .+? on (.+)$", label)
                uploaded = m.group(1) if m else ""
                title = re.sub(r"\s*uploaded by .*$", "", label).replace(t["id"], "").strip()
                desc = ""
                if FETCH_WATCH_PAGE:
                    try:
                        d = await watch_details(page, watch_url)
                        title, desc = d["title"] or title, d["desc"]
                        uploaded = d["time"] or uploaded
                    except Exception as e:
                        print("  watch page skipped:", t["id"], str(e)[:80])
                    await page.wait_for_timeout(1200)

                full = await full_thumb(page.context.request, t)
                videos.loc[len(videos)] = [path, t["id"], title, desc,
                                           tags_from(f"{title} {desc}"),
                                           watch_url, full, uploaded, "", "", "", ""]
            unfreeze()

            total = have + len(todo)
            expected = target_for(post_total(profile))
            creators.at[i, "status"] = "done" if (expected is None or total >= expected) else "partial"
            save()
            print(f"  {creators.at[i, 'status']}: {total} videos (posts on profile: {profile['post_count'] or '?'})")
        await b.close()


async def run():
    global creators, videos, MEGA_FULL
    try:
        mega_cleanup()          # first of all: free space on every account
        if mega_all_full():
            MEGA_FULL = True
            print("All Mega accounts are full - nothing to do. Add another account to the RCLONE_CONF secret "
                  "(and/or new usernames) and re-run the workflow manually; it resumes from the Excel file.")
            write_output("continue", "false")
            return

        if RESET_STATUS:
            creators["status"] = "pending"
            save(force=True)

        if SCRAPER == "api":
            rg = RG()
            await asyncio.to_thread(get_creator_paths_api, rg)
            pending = compute_pending()
            await asyncio.to_thread(run_api, pending, rg)
        else:
            await get_creator_paths()
            pending = compute_pending()
            await run_browser(pending)

        await asyncio.to_thread(download_all)
        await asyncio.to_thread(mega_push)

        print("\nfinished. creators:", len(creators), "| videos:", len(videos))
        if len(videos):
            print(videos.groupby("creator_path").size())

        # follow-up run only when time ran out with work left AND Mega still has room
        # (a rate-limited creator also needs a follow-up, but only if this run made progress -> no endless loop)
        more = (DEADLINE_HIT or (RETRY_LATER and PROGRESS > 0)) and not MEGA_FULL
        if RETRY_LATER and PROGRESS == 0 and not DEADLINE_HIT:
            print("API kept failing and nothing new was done -> stopping (re-run manually later)")
        if more and RETRY_LATER and not DEADLINE_HIT:
            print("  cooling down 5 min before the follow-up run")
            time.sleep(300)
        write_output("continue", "true" if more else "false")
        if more:
            print("work left -> the workflow will start a follow-up run")
        elif MEGA_FULL:
            print("Mega is full -> stopping. Add accounts / usernames and re-run manually.")
    finally:
        revert_leftovers()
        save(force=True)          # always leave the Excel file fully up to date, even after a crash


if __name__ == "__main__":
    if "--push-only" in sys.argv:      # used by the workflow's safety-net step
        mega_push()
        revert_leftovers()
        save(force=True)
    else:
        asyncio.run(run())
