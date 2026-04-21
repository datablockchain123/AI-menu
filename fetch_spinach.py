"""Fetch a spinach cold-dish image from Wikimedia Commons for 39_凉拌菠菜.jpg."""
import urllib.parse, urllib.request, json, os, re, time

UA = "Mozilla/5.0 (caipu-bot; contact: bu@x2d.cc)"
OUT = "/home/admin/caipu_work/images"
IDX, CN = "39", "凉拌菠菜"

QUERIES = [
    "cold spinach sesame salad",
    "Chinese cold spinach dish",
    "goma-ae spinach",
    "liangban bocai",
    "blanched spinach salad",
    "菠菜 凉拌",
    "spinach sesame dressing",
]
MUST_ANY = ["spinach", "菠菜", "bocai", "horenso", "horen"]
MUST_NOT = ["soup", "汤", "pasta", "pizza", "lasagna", "smoothie",
            "curry", "creamed", "raw leaves only", "seedling", "plant",
            "field", "garden", "growing"]
BAD_EXT = re.compile(r"\.(pdf|djvu|svg|ogv|webm|gif)$", re.I)


def search(q, limit=20):
    params = {
        "action": "query", "format": "json", "generator": "search",
        "gsrsearch": q, "gsrnamespace": 6, "gsrlimit": limit,
        "prop": "imageinfo", "iiprop": "url|size|mime", "iiurlwidth": 900,
    }
    url = "https://commons.wikimedia.org/w/api.php?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    try:
        with urllib.request.urlopen(req, timeout=15) as r:
            d = json.load(r)
    except Exception as e:
        print(f"  search err: {e}")
        return []
    pages = d.get("query", {}).get("pages", {})
    items = sorted(pages.values(), key=lambda p: p.get("index", 999))
    out = []
    for p in items:
        title = p.get("title", "")
        ii = p.get("imageinfo", [])
        if not ii:
            continue
        mime = ii[0].get("mime", "")
        if not mime.startswith("image/"):
            continue
        if BAD_EXT.search(title):
            continue
        w, h = ii[0].get("width", 0), ii[0].get("height", 0)
        if w and h and min(w, h) < 300:
            continue
        url_ = ii[0].get("thumburl") or ii[0].get("url")
        if not url_:
            continue
        out.append((title, url_, w, h))
    return out


def ok(title):
    tl = title.lower()
    if any(b.lower() in tl for b in MUST_NOT):
        return False
    return any(a.lower() in tl for a in MUST_ANY)


def download(url, path):
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=25) as r:
        data = r.read()
    with open(path, "wb") as f:
        f.write(data)
    return len(data)


picked = None
for q in QUERIES:
    print(f"try <{q}>")
    hits = search(q)
    for title, url_, w, h in hits:
        if ok(title):
            picked = (q, title, url_, w, h)
            print(f"  MATCH: {title[:70]} ({w}x{h})")
            break
    if picked:
        break
    time.sleep(0.3)

if not picked:
    print("NO MATCH")
    raise SystemExit(1)

q, title, url_, w, h = picked
dst = os.path.join(OUT, f"{IDX}_{CN}.jpg")
sz = download(url_, dst)
print(f"saved {dst} ({sz} bytes)")
