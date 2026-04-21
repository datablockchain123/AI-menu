"""Fetch the cover image for 干豆腐拌黄瓜丝 from xiangha.com recipe page."""
import urllib.request, urllib.parse, re, os

URL = "https://www.xiangha.com/caipu/83563031.html"
OUT = "/home/admin/caipu_work/images/03_干豆腐拌黄瓜丝.jpg"
UA = ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0 Safari/537.36")

req = urllib.request.Request(URL, headers={"User-Agent": UA,
    "Accept": "text/html,application/xhtml+xml",
    "Accept-Language": "zh-CN,zh;q=0.9"})
with urllib.request.urlopen(req, timeout=20) as r:
    html = r.read()
# detect charset
m = re.search(rb'charset=["\']?([a-zA-Z0-9\-]+)', html[:2000])
enc = (m.group(1).decode("ascii") if m else "utf-8").lower()
if enc in ("gbk", "gb2312", "gb18030"):
    text = html.decode("gb18030", "ignore")
else:
    text = html.decode("utf-8", "ignore")

# candidates in priority order
candidates = []
m = re.search(r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\']([^"\']+)', text)
if m: candidates.append(("og:image", m.group(1)))
m = re.search(r'<meta[^>]+name=["\']twitter:image["\'][^>]+content=["\']([^"\']+)', text)
if m: candidates.append(("twitter:image", m.group(1)))
# fallback: first <img> inside recipe body
for m in re.finditer(r'<img[^>]+src=["\']([^"\']+\.(?:jpg|jpeg|png))["\']', text, re.I):
    candidates.append(("img-src", m.group(1)))
    if len(candidates) >= 8: break

if not candidates:
    raise SystemExit("no image URL found")

for tag, url in candidates:
    if url.startswith("//"): url = "https:" + url
    elif url.startswith("/"): url = "https://www.xiangha.com" + url
    print(f"try [{tag}] {url}")
    try:
        req2 = urllib.request.Request(url, headers={"User-Agent": UA,
            "Referer": URL})
        with urllib.request.urlopen(req2, timeout=20) as r:
            data = r.read()
        if len(data) < 3000:
            print(f"  too small ({len(data)} bytes), skip")
            continue
        with open(OUT, "wb") as f: f.write(data)
        print(f"saved {OUT} ({len(data)} bytes)")
        break
    except Exception as e:
        print(f"  err: {e}")
else:
    raise SystemExit("all candidates failed")
