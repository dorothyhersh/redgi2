import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

# ================= SETTINGS (environment variables, set by the workflow) =================
MODE = os.getenv("MODE", "add")          # add = new usernames + all known creators | seed = only SEED | discover
# accepts "name", "@name" or a profile URL; the same name typed twice counts once
_names = (u.strip().strip("/").rsplit("/", 1)[-1].lstrip("@") for u in os.getenv("SEED", "").split(","))
SEED = list({u.lower(): u for u in _names if u}.values())
RESET_HISTORY = os.getenv("RESET_HISTORY", "0") == "1"    # forget which usernames were used
CHAIN = int((os.getenv("CHAIN") or "0").split(".")[0])    # 0 = started by hand, 1+ = automatic follow-up
CREATOR_ORDER = os.getenv("CREATOR_ORDER", "best")
TARGET_CREATORS = int(os.getenv("TARGET_CREATORS") or 5)   # discover mode
MAX_VIDEOS = int(os.getenv("MAX_VIDEOS") or 0)             # videos per creator, 0 = all
DOWNLOAD_VIDEOS = os.getenv("DOWNLOAD_VIDEOS", "1") == "1"
DOWNLOAD_THUMBS = os.getenv("DOWNLOAD_THUMBS", "1") == "1"
DOWNLOAD_DIR = os.getenv("DOWNLOAD_DIR", "downloads")
DOWNLOAD_DELAY = float(os.getenv("DOWNLOAD_DELAY") or 0.1)
DOWNLOAD_WORKERS = max(1, int(os.getenv("DOWNLOAD_WORKERS") or 8))
UPLOAD_TRANSFERS = max(1, int(os.getenv("UPLOAD_TRANSFERS") or 6))
BATCH = max(1, int(os.getenv("BATCH") or 40))              # videos downloaded before each upload

DATA_FILE = os.getenv("DATA_FILE", "redgif_data.xlsx")
FRESH = os.getenv("DATA_MODE", "append") == "fresh"     # fresh = ignore the old .xlsx, start an empty one
SHEET = "Videos"
COLS = ["File Name", "Caption", "Hashtags", "creator_path", "video_id", "mega_account", "Status"]
# one row per file (video and image). Empty mega_account = not uploaded yet. Status is for you.

MEGA_REMOTES = [r.strip().rstrip(":") for r in os.getenv("MEGA_REMOTES", "").split(",") if r.strip()]
MEGA_FOLDER = os.getenv("MEGA_FOLDER", "redgif").strip("/")     # ONE folder, no sub-folders
MEGA_LIMIT = int(float(os.getenv("MEGA_LIMIT_GB") or 19.8) * 1024 ** 3)
MEGA_MIN_FREE = int(float(os.getenv("MEGA_MIN_FREE_GB") or 0.2) * 1024 ** 3)
CLEAN_FOLDERS = [f.strip().strip("/") for f in os.getenv("CLEAN_FOLDERS", "redgifm").split(",") if f.strip().strip("/")]
MEGA_FULL = False

RUN_MINUTES = float(os.getenv("RUN_MINUTES") or 345)
START_TIME = time.time()
DEADLINE_HIT = False
RETRY_LATER = False
PROGRESS = 0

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

try:
    sys.stdout.reconfigure(line_buffering=True)     # show every line in the Actions log at once
except AttributeError:
    pass

RG_API = "https://api.redgifs.com/v2"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")

# ================= EXCEL FILE =================
rows = []          # list of dicts with the COLS keys
# every username ever used, kept even in "fresh" mode. status: queued | listed | empty | not found
creators = {}      # lowercase username -> dict with the CREATOR_COLS keys
CREATOR_SHEET = "Creators"
CREATOR_COLS = ["username", "status", "videos", "files_on_mega", "first_added"]


def remember(username, status="queued"):
    """add a username to the history; returns False if it was used before"""
    key = username.lower()
    if key in creators:
        return False
    creators[key] = dict(zip(CREATOR_COLS, [username, status, "0", "0", time.strftime("%Y-%m-%d")]))
    return True


def tags_from(text):
    return " ".join(sorted(set(t.lower() for t in re.findall(r"#\w+", text or ""))))


def file_names(vid):
    return f"{vid}.mp4", f"{vid}-poster.jpg"


def is_video(row):
    return row["File Name"].endswith(".mp4")


def add_video(path, vid, caption, hashtags):
    video, thumb = file_names(vid)
    for name, wanted in ((video, DOWNLOAD_VIDEOS), (thumb, DOWNLOAD_THUMBS)):
        if wanted:                                      # a switched-off kind gets no rows at all
            rows.append(dict(zip(COLS, [name, caption, hashtags, path, vid, "", ""])))


def backfill():
    """switched a kind on later? add its rows for videos that are already in the file"""
    have = {r["File Name"] for r in rows}
    for r in [r for r in rows if r["video_id"]]:
        for name, wanted in zip(file_names(r["video_id"]), (DOWNLOAD_VIDEOS, DOWNLOAD_THUMBS)):
            if wanted and name not in have:
                have.add(name)
                rows.append({**r, "File Name": name, "mega_account": "", "Status": ""})


def load():
    """read the Videos tab; a file in the old layout is converted automatically"""
    if not os.path.exists(DATA_FILE):
        return
    book = load_workbook(DATA_FILE, read_only=True)     # a damaged file stops the run
    def read(name):
        if name not in book.sheetnames:
            return []
        return [["" if v is None else str(v) for v in r] for r in book[name].iter_rows(values_only=True)]
    table, history = read(SHEET), read(CREATOR_SHEET)
    book.close()
    for r in history[1:]:
        rec = dict(zip(history[0], r))
        if rec.get("username"):
            creators[rec["username"].lower()] = {c: rec.get(c, "") for c in CREATOR_COLS}
    if not table:
        return
    records = [dict(zip(table[0], r)) for r in table[1:]]
    if "File Name" in table[0]:
        rows.extend({c: r.get(c, "") for c in COLS} for r in records)
        return
    for r in records:                                   # old layout: one row per video
        if not r.get("video_id"):
            continue
        add_video(r.get("creator_path", ""), r["video_id"],
                  r.get("description") or r.get("title", ""), r.get("hashtags", ""))
        for row, col in zip(rows[-2:], ("video_file", "thumbnail_file")):
            if r.get(col):
                row["mega_account"] = r.get("mega_account", "")
    print(f"converted the old .xlsx: {len(records)} videos -> {len(rows)} file rows")


def save():
    book = Workbook()
    ws = book.active
    ws.title = SHEET
    ws.append(COLS)
    total, done = {}, {}
    for row in rows:
        ws.append([ILLEGAL_CHARACTERS_RE.sub("", row[c])[:32767] for c in COLS])
        for cell in ws[ws.max_row]:
            if cell.data_type == "f":                   # text starting with "=" is not a formula
                cell.data_type = "s"
        key = row["creator_path"].rsplit("/", 1)[-1].lower()
        total.setdefault(key, set()).add(row["video_id"])
        done[key] = done.get(key, 0) + bool(row["mega_account"])
    for letter, width in zip("ABCDEFG", (48, 45, 60, 24, 36, 16, 14)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    hs = book.create_sheet(CREATOR_SHEET)
    hs.append(CREATOR_COLS)
    for key, c in creators.items():
        if key in total:                                # counts of the current data
            c["videos"], c["files_on_mega"] = str(len(total[key])), str(done[key])
        hs.append([c[k] for k in CREATOR_COLS])
    for letter, width in zip("ABCDE", (30, 12, 10, 16, 14)):
        hs.column_dimensions[letter].width = width
    hs.freeze_panes = "A2"
    book.save(DATA_FILE + ".tmp")
    os.replace(DATA_FILE + ".tmp", DATA_FILE)


def known_paths():
    return list(dict.fromkeys(r["creator_path"] for r in rows if r["creator_path"]))


class Pace:
    """one shared speed limit for every API call: slows down after a 429, speeds up again when calm"""
    def __init__(self, gap=1.0):
        self.min_gap = self.gap = gap
        self.next = 0.0
        self.lock = threading.Lock()

    def wait(self):
        with self.lock:
            now = time.time()
            start = max(now, self.next)
            self.next = start + self.gap
        time.sleep(start - now)

    def ok(self):
        with self.lock:
            self.gap = max(self.min_gap, self.gap * 0.98)

    def limited(self, seconds):
        with self.lock:
            self.gap = min(self.gap * 1.5, 5.0)
            self.next = max(self.next, time.time() + seconds)    # every thread pauses


PACE = Pace(float(os.getenv("API_GAP") or 1.0))
URLS = {}                # video id -> file links already received with a creator's video list


def retry_after(r, attempt):
    try:
        wait = int(r.headers.get("Retry-After", ""))
    except ValueError:
        wait = 0
    return min(max(wait, 15 * (attempt + 1)), 180)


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
    for attempt in range(6):
        PACE.wait()
        r = sess.get(f"{RG_API}/gifs/{vid.lower()}",
                     headers={"Authorization": f"Bearer {token}"}, timeout=30)
        if r.status_code == 401:
            token = _api_token(sess)
            continue
        if r.status_code == 429:
            PACE.limited(retry_after(r, attempt))
            continue
        if r.status_code >= 500:                  # temporary server error
            time.sleep(3 * (attempt + 1))
            continue
        r.raise_for_status()
        PACE.ok()
        return r.json()["gif"], token
    raise RuntimeError("API kept failing (401/429/5xx)")


def _fetch_file(sess, url, dest):
    tmp = dest + ".part"
    with sess.get(url, stream=True, timeout=120) as r:
        r.raise_for_status()
        with open(tmp, "wb") as f:
            for chunk in r.iter_content(1 << 20):
                f.write(chunk)
    os.replace(tmp, dest)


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
        ls = _rclone("lsf", f"{remote}:", "--dirs-only")     # show what is taking the space
        for d in ls.stdout.splitlines() if ls.returncode == 0 else []:
            res = _rclone("size", f"{remote}:{d.rstrip('/')}", "--json")
            try:
                info = json.loads(res.stdout)
                print(f"    folder '{d.rstrip('/')}': {info['bytes'] / 1024 ** 3:.2f} GB, {info['count']} files")
            except (ValueError, KeyError):
                print(f"    folder '{d.rstrip('/')}': size unknown")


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


def organise_mega():
    """Move files from old per-creator sub-folders into the single folder, then record
    in the .xlsx which account already holds each file (so nothing is downloaded twice)."""
    if not MEGA_REMOTES or not shutil.which("rclone"):
        return
    names = {p.rsplit("/", 1)[-1] for p in known_paths()} | set(SEED)
    where = {}
    for remote in MEGA_REMOTES:
        top = f"{remote}:{MEGA_FOLDER}"
        ls = _rclone("lsf", top, "--dirs-only")
        subs = [d.rstrip("/") for d in ls.stdout.splitlines()] if ls.returncode == 0 else []
        # rclone cannot move a folder into its own parent, so go through a temporary folder
        temp = f"{remote}:{MEGA_FOLDER}_moving"
        flags = ["--transfers", str(UPLOAD_TRANSFERS)]
        for sub in [d for d in subs if d in names]:
            res = _rclone("move", f"{top}/{sub}", temp, *flags)
            if res.returncode == 0:
                _rclone("rmdirs", f"{top}/{sub}")
                print(f"  {remote}: moving files of '{sub}' into {MEGA_FOLDER}/")
            else:
                print(f"  !! {remote}: could not move '{sub}': {res.stderr.strip()[-200:]}")
        if _rclone("lsf", temp).stdout.strip():         # also finishes an interrupted earlier move
            res = _rclone("move", temp, top, *flags)
            if res.returncode == 0:
                _rclone("rmdirs", temp)
            else:
                print(f"  !! {remote}: files left in {MEGA_FOLDER}_moving: {res.stderr.strip()[-200:]}")
        ls = _rclone("lsf", top, "-R", "--files-only")
        if ls.returncode == 0:
            for f in ls.stdout.splitlines():
                where[f.rsplit("/", 1)[-1]] = remote
        elif ls.returncode != 3:                        # 3 = folder does not exist yet
            print(f"  !! cannot list {top}: {ls.stderr.strip()[-200:]}")
        for f in _rclone("lsf", temp, "-R", "--files-only").stdout.splitlines():
            where[f.rsplit("/", 1)[-1]] = remote
    for row in rows:
        if row["File Name"] in where:
            row["mega_account"] = where[row["File Name"]]


def mega_push(folder=None):
    """Upload the downloaded files into MEGA_FOLDER (rclone creates it only if it is missing),
    one rclone call per account. A video and its image go to the same account."""
    global MEGA_FULL
    folder = folder or DOWNLOAD_DIR
    if not MEGA_REMOTES or MEGA_FULL or not os.path.isdir(folder):
        return
    if not shutil.which("rclone"):
        print("  rclone is not installed - skipping upload")
        return
    groups = {}
    for name in os.listdir(folder):
        if not name.endswith(".part") and os.path.isfile(os.path.join(folder, name)):
            key = os.path.splitext(name)[0].removesuffix("-poster")
            groups.setdefault(key, []).append((name, os.path.getsize(os.path.join(folder, name))))

    plan = {}
    for key in sorted(groups):
        size = sum(n for _, n in groups[key])
        remote = mega_pick(size)
        if remote is None:
            MEGA_FULL = True
            print("  !! ALL Mega accounts are full - add another account to the RCLONE_CONF secret")
            break
        _mega_used[remote] += size
        plan.setdefault(remote, []).extend(groups[key])

    for remote, items in plan.items():
        listing = folder.rstrip("/") + ".files.txt"
        with open(listing, "w", encoding="utf-8") as f:
            f.write("".join(name + "\n" for name, _ in items))
        try:
            subprocess.run(["rclone", "move", folder, f"{remote}:{MEGA_FOLDER}",
                            "--files-from-raw", listing, "--transfers", str(UPLOAD_TRANSFERS),
                            "--retries", "5", "--low-level-retries", "10",
                            "--stats", "60s", "--stats-one-line", "--stats-log-level", "NOTICE"],
                           timeout=1800)
        except subprocess.TimeoutExpired:
            print(f"  !! upload to {remote} took over 30 minutes - stopped, retried later")
        os.remove(listing)
        done = set()
        for name, size in items:                        # gone from the runner = uploaded
            if os.path.exists(os.path.join(folder, name)):
                _mega_used[remote] -= size
            else:
                done.add(name)
        for row in rows:
            if row["File Name"] in done:
                row["mega_account"] = remote


def mega_all_full():
    """True when every Mega account is (almost) full - checked once at the start of a run"""
    return bool(MEGA_REMOTES) and bool(shutil.which("rclone")) and mega_pick(MEGA_MIN_FREE) is None


def pending_rows():
    """files that still have to be downloaded and uploaded"""
    only = {f"/users/{u}".lower() for u in SEED} if MODE == "seed" else None
    return [r for r in rows
            if (DOWNLOAD_VIDEOS if is_video(r) else DOWNLOAD_THUMBS)
            and not r["mega_account"] and r["Status"] != "gone"
            and (not only or r["creator_path"].lower() in only)]


def download_all():
    """download every file that is not uploaded yet, in batches, and upload after each batch"""
    todo = {}                                           # video id -> its pending rows
    for row in pending_rows():
        todo.setdefault(row["video_id"], []).append(row)
    jobs = list(todo.items())
    print(f"\n{len(jobs)} videos to download -> {MEGA_FOLDER}/")
    local = threading.local()
    owner = {vid: p[0]["creator_path"].rsplit("/", 1)[-1] for vid, p in jobs}
    listed, rg = set(), RG()

    def get_links(batch):
        """one list request gives the links of 80 videos, far fewer calls than one per video"""
        need = {}
        for vid, _ in batch:
            if vid.lower() not in URLS:
                need[owner[vid]] = need.get(owner[vid], 0) + 1
        for username, count in need.items():
            if username in listed or not username or time_up():
                continue
            listed.add(username)
            waiting = sum(1 for v in owner if owner[v] == username and v.lower() not in URLS)
            if waiting > 3:                             # for a few videos single calls are cheaper
                try:
                    api_user_gifs(rg, username, None)
                except Exception as e:
                    print(f"  {username}: could not list links ({str(e)[:80]})")

    def fetch(job, folder):
        """worker thread: downloads the files of one video"""
        vid, pending = job
        if not hasattr(local, "sess"):
            local.sess, local.token = _session(), None

        def lookup():
            try:
                if local.token is None:
                    local.token = _api_token(local.sess)
                gif, local.token = _api_gif(local.sess, local.token, vid)
                return gif.get("urls") or {}
            except Exception as e:
                print(f"  {vid}: API failed ({str(e)[:80]})")
                status = getattr(getattr(e, "response", None), "status_code", None)
                if status in (404, 410):                # deleted on RedGifs: never retry
                    for row in pending:
                        row["Status"] = "gone"
                return None

        cached = URLS.get(vid.lower())
        urls = cached or lookup()
        if urls is None:
            return
        for row in pending:
            dest = os.path.join(folder, row["File Name"])
            for attempt in (1, 2):
                url = (urls.get("hd") or urls.get("sd")) if is_video(row) else (urls.get("poster") or urls.get("thumbnail"))
                if not url:
                    break
                try:
                    _fetch_file(local.sess, url, dest)
                    break
                except Exception as e:
                    if attempt == 1 and cached:         # stored link may have expired: get a new one
                        cached = None
                        urls = lookup() or {}
                        continue
                    print(f"  {row['File Name']}: failed ({str(e)[:80]})")
                    break
        time.sleep(DOWNLOAD_DELAY)

    began = time.time()
    # the next batch downloads while the previous one uploads
    with ThreadPoolExecutor(max_workers=DOWNLOAD_WORKERS) as pool, ThreadPoolExecutor(max_workers=1) as uploader:
        upload = None
        for start in range(0, len(jobs), BATCH):
            if MEGA_FULL:
                break
            if time_up():
                print("  time budget reached - the rest continues in the next run")
                break
            folder = os.path.join(DOWNLOAD_DIR, f"batch{start // BATCH}")
            os.makedirs(folder, exist_ok=True)
            batch = jobs[start:start + BATCH]
            get_links(batch)
            list(pool.map(lambda job: fetch(job, folder), batch))
            if upload:
                upload.result()                         # at most one batch waiting on disk
                save()
            upload = uploader.submit(mega_push, folder)
            done = start + len(batch)
            print(f"  downloaded {done}/{len(jobs)} ({done / max(time.time() - began, 1) * 60:.0f} videos per minute)")
        if upload:
            upload.result()
            save()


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
            PACE.wait()
            r = self.s.get(url, params=params, timeout=30,
                           headers={"Authorization": f"Bearer {self.token}"})
            if r.status_code == 401:
                self.token = None
                continue
            if r.status_code == 429:
                wait = retry_after(r, attempt)
                print(f"  rate limited (429) - waiting {wait}s")
                PACE.limited(wait)
                continue
            if r.status_code >= 400:
                last = f"HTTP {r.status_code}: {r.text[:150]}"
                break
            PACE.ok()
            return r.json()
        raise RuntimeError(last or "API refused (401/429)")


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
                    if g.get("urls"):
                        URLS[g["id"].lower()] = g["urls"]
                    out.append(g)
                    got_new += 1
            pages = data.get("pages") or 1
            print(f"  {username}: [{order}] page {page}/{pages} -> {len(out)} unique gifs")
            if (not gifs or page >= pages or page >= MAX_API_PAGE or (limit and len(out) >= limit)
                    or (total is not None and len(out) >= int(total))):
                break
            page += 1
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


def discover(rg, need):
    paths, page = [], 1
    while len(paths) < need and page <= 30:
        try:
            data = rg.get("/creators/search", page=page, order=CREATOR_ORDER)
        except Exception as e:
            print("  creator discovery failed:", str(e)[:120])
            break
        items = data.get("items") or data.get("creators") or []
        if not items:
            break
        for it in items:
            path = f"/users/{it.get('username')}"
            if it.get("username") and len(paths) < need and remember(it["username"]):
                paths.append(path)
        page += 1
    return paths


def import_history():
    """add usernames from the data rows; in fresh mode, then drop the rows"""
    for r in rows:                                      # data made before the history existed
        if r["creator_path"]:
            remember(r["creator_path"].rsplit("/", 1)[-1], "listed")
    if FRESH:
        for r in pending_rows():                        # unfinished creators are scraped again, not skipped
            key = r["creator_path"].rsplit("/", 1)[-1].lower()
            if key in creators:
                creators[key]["status"] = "queued"
        rows.clear()


def queue_usernames():
    """record the new usernames before any scraping, so a follow-up run cannot lose them"""
    for u in SEED:
        if not remember(u) and CHAIN == 0:
            status = creators[u.lower()]["status"]
            print(f"'{u}': used before, " + ("not finished yet - continuing" if status == "queued"
                                             else f"skipping ({status})"))


def list_videos(rg):
    """scrape the usernames that are still queued; finished ones are never scraped again"""
    global RETRY_LATER, PROGRESS
    if MODE == "discover" and CHAIN == 0:
        print(f"discovered {len(discover(rg, TARGET_CREATORS))} new creators")
        save()
    queued = [c for c in creators.values() if c["status"] == "queued"]
    if MODE == "seed":
        wanted = {u.lower() for u in SEED}
        queued = [c for c in queued if c["username"].lower() in wanted]
    print("creators to scrape:", len(queued))
    for creator in queued:
        if time_up():
            break
        username = creator["username"]
        path = f"/users/{username}"
        print("->", path)
        known = {r["video_id"] for r in rows}
        have = len({r["video_id"] for r in rows if r["creator_path"] == path})
        if MAX_VIDEOS > 0 and have >= MAX_VIDEOS:
            creator["status"] = "listed"
            continue
        try:
            found, _, complete = api_user_gifs(rg, username, MAX_VIDEOS + have if MAX_VIDEOS > 0 else None)
        except Exception as e:
            print("  video list failed:", str(e)[:150])
            if "404" in str(e) or "410" in str(e):
                creator["status"] = "not found"
            else:
                RETRY_LATER = True
            continue
        if not complete:
            RETRY_LATER = True
        added = 0
        for g in found:
            gid = g.get("id")
            if not gid or gid in known or (MAX_VIDEOS > 0 and have + added >= MAX_VIDEOS):
                continue
            caption = (g.get("description") or g.get("title") or "").strip()
            tags = {"#" + re.sub(r"\W+", "", t.lower()) for t in (g.get("tags") or []) if t}
            tags |= set(tags_from(caption).split())
            add_video(path, gid, caption, " ".join(sorted(t for t in tags if len(t) > 1)))
            known.add(gid)
            added += 1
        PROGRESS += added
        if complete:
            creator["status"] = "listed" if have or added else "empty"
        save()
        print(f"  {added} new videos")


def run():
    global MEGA_FULL, PROGRESS
    load()
    if RESET_HISTORY:
        print("RESET_HISTORY = 1: all usernames count as new again")
        creators.clear()
        if FRESH:
            rows.clear()                                # nothing to carry over
    if FRESH:
        print("DATA_MODE = fresh: old video rows are dropped, the username history is kept")
    import_history()
    backfill()
    queue_usernames()
    save()                      # from here on a follow-up run can safely use "append"
    write_output("saved", "true")
    try:
        mega_cleanup()          # first of all: delete CLEAN_FOLDERS, empty trash
        organise_mega()
        if mega_all_full():
            MEGA_FULL = True
            print("All Mega accounts are full - add another account to the RCLONE_CONF secret and run again.")
            write_output("continue", "false")
            return
        list_videos(RG())
        uploaded = sum(1 for r in rows if r["mega_account"])
        download_all()
        files = sum(1 for r in rows if r["mega_account"])
        PROGRESS += files - uploaded
        waiting = len(pending_rows())
        queued = sum(1 for c in creators.values() if c["status"] == "queued")
        print(f"\nfinished. {files} files on Mega, {waiting} still waiting, {queued} creators not fully scraped")
        # continue while work is left; a run that achieved nothing ends the chain (no endless loop)
        left = waiting > 0 or queued > 0 or RETRY_LATER
        more = left and (DEADLINE_HIT or PROGRESS > 0) and not MEGA_FULL
        if more and not DEADLINE_HIT:
            print("  cooling down 5 min before the follow-up run")
            time.sleep(300)
        write_output("continue", "true" if more else "false")
    finally:
        save()                  # also converts the file when nothing else could be done


if __name__ == "__main__":
    if "--push-only" in sys.argv:      # safety-net step of the workflow
        load()
        for folder, _, _ in os.walk(DOWNLOAD_DIR):
            mega_push(folder)
        save()
    else:
        run()
