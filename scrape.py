import asyncio
import os
import re
import shutil
import subprocess
import time
import pandas as pd
import requests
from urllib.parse import urljoin, urlparse
from playwright.async_api import async_playwright, TimeoutError as PWTimeout

# ================= SETTINGS =================
# Everything can be overridden with environment variables (used by the GitHub workflow).
BASE = os.getenv("BASE_URL", "https://www.redgifs.com/explore")
LIST_URL = BASE + os.getenv("LIST_PATH", "/creators")

MODE = os.getenv("MODE", "discover")                  # "discover" | "seed" | "html"
SEED = [s for s in os.getenv("SEED", "kyliedesire1,petrabanx").split(",") if s.strip()]
LIST_HTML = os.getenv("LIST_HTML", "creators.html")

TARGET_CREATORS = int(os.getenv("TARGET_CREATORS") or 5)   # total creators in the workbook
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
DOWNLOAD_DELAY = float(os.getenv("DOWNLOAD_DELAY") or 1.0)   # seconds between videos
ENRICH_META = os.getenv("ENRICH_META", "1") == "1"           # fill description + hashtags from the API
MEGA_REMOTE = os.getenv("MEGA_REMOTE", "")                   # e.g. "mega:redgif" -> upload via rclone
RG_API = "https://api.redgifs.com/v2"
XLSX = "foodies_data.xlsx"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")

CREATOR_COLS = ["creator_path", "username", "display_name", "verified", "bio",
                "avatar_url", "post_count", "followers", "views", "links", "status"]
VIDEO_COLS = ["creator_path", "video_id", "title", "description", "hashtags",
              "watch_url", "thumbnail_full_url", "uploaded_at", "video_file", "thumbnail_file", "meta_checked"]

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

# ================= WORKBOOK (resume) =================
if os.path.exists(XLSX):
    creators = pd.read_excel(XLSX, "Creators", dtype=str).fillna("")
    videos = pd.read_excel(XLSX, "Videos", dtype=str).fillna("")
else:
    creators = pd.DataFrame(columns=CREATOR_COLS)
    videos = pd.DataFrame(columns=VIDEO_COLS)

# migrate older workbooks that lack the new column / have a different order
for col in VIDEO_COLS:
    if col not in videos.columns:
        videos[col] = ""
videos = videos[VIDEO_COLS]
for col in CREATOR_COLS:
    if col not in creators.columns:
        creators[col] = ""
creators = creators[CREATOR_COLS]


def save():
    with pd.ExcelWriter(XLSX, engine="openpyxl") as xw:
        creators.to_excel(xw, sheet_name="Creators", index=False)
        videos.to_excel(xw, sheet_name="Videos", index=False)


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
        if MODE != "seed" and len(creators) >= TARGET_CREATORS:
            break
        if not h or not h.startswith("/users/") or h in known:
            continue
        known.add(h)
        creators.loc[len(creators)] = [h, h.rsplit("/", 1)[-1], "", "", "", "", "", "", "", "", "pending"]
        added += 1
    save()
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
    if MODE != "seed" and need <= 0:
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


def mega_push(with_xlsx=True):
    """Move downloaded files to MEGA_REMOTE (keeps creator sub-folders) and copy the workbook."""
    if not MEGA_REMOTE:
        return
    if not shutil.which("rclone"):
        print("  MEGA_REMOTE is set but rclone is not installed - skipping upload")
        return
    flags = ["--retries", "5", "--low-level-retries", "10"]
    if os.path.isdir(DOWNLOAD_DIR):
        subprocess.run(["rclone", "move", DOWNLOAD_DIR, MEGA_REMOTE, "--transfers", "2",
                        "--delete-empty-src-dirs", *flags], check=False)
    if with_xlsx and os.path.exists(XLSX):
        subprocess.run(["rclone", "copyto", XLSX, f"{MEGA_REMOTE}/{os.path.basename(XLSX)}", *flags],
                       check=False)


def download_all():
    """For every row still missing something: fetch description/hashtags from the API and
    download the video + thumbnail. Safe to re-run - the workbook records what is done
    (filenames, meta_checked). Files are uploaded to Mega every few videos."""
    if not (DOWNLOAD_VIDEOS or DOWNLOAD_THUMBS or ENRICH_META) or videos.empty:
        return
    sess, token = _session(), None
    rows = []
    for idx in videos.index:
        need_v = DOWNLOAD_VIDEOS and not videos.at[idx, "video_file"]
        need_t = DOWNLOAD_THUMBS and not videos.at[idx, "thumbnail_file"]
        need_m = ENRICH_META and not videos.at[idx, "meta_checked"]
        if need_v or need_t or need_m:
            rows.append((idx, need_v, need_t, need_m))
    print(f"\nAPI/download pass for {len(rows)} videos -> {DOWNLOAD_DIR}/ {('-> ' + MEGA_REMOTE) if MEGA_REMOTE else ''}")

    for n, (idx, need_v, need_t, need_m) in enumerate(rows, 1):
        row = videos.loc[idx]
        vid = row["video_id"]
        cdir = os.path.join(DOWNLOAD_DIR, row["creator_path"].rsplit("/", 1)[-1])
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

        if n % 10 == 0 or n == len(rows):
            save()
            mega_push()
            print(f"  processed {n}/{len(rows)}")
        time.sleep(DOWNLOAD_DELAY)
    save()
    mega_push()


# ================= RUN =================
async def run():
    global creators, videos
    if RESET_STATUS:
        creators["status"] = "pending"
        save()

    await get_creator_paths()
    def bad_thumb_mask():
        return videos["thumbnail_full_url"].map(is_bad_url)

    need_fix = set(videos.loc[bad_thumb_mask(), "creator_path"])
    def needs_more(path):
        row = creators.loc[creators.creator_path == path].iloc[0]
        have = int((videos["creator_path"] == path).sum())
        tgt = target_for(post_total(row))
        return tgt is not None and have < tgt

    pending = [p for p in creators["creator_path"]
               if creators.loc[creators.creator_path == p, "status"].iloc[0] != "done"
               or p in need_fix or needs_more(p)]
    if MODE == "seed":                      # seed mode = only the creators you listed
        wanted = set(paths_from_seed())
        pending = [p for p in pending if p in wanted]
    print("creators to process:", len(pending))

    async with async_playwright() as p:
        b, page = await new_page(p)
        for path in pending:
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
                                           watch_url, full, uploaded, "", "", ""]

            total = have + len(todo)
            expected = target_for(post_total(profile))
            creators.at[i, "status"] = "done" if (expected is None or total >= expected) else "partial"
            save()
            print(f"  {creators.at[i, 'status']}: {total} videos (posts on profile: {profile['post_count'] or '?'})")
        await b.close()

    await asyncio.to_thread(download_all)
    await asyncio.to_thread(mega_push)

    print("\nfinished. creators:", len(creators), "| videos:", len(videos))
    if len(videos):
        print(videos.groupby("creator_path").size())


if __name__ == "__main__":
    asyncio.run(run())
