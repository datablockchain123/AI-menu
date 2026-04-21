"""
Search Wikimedia Commons for each dish with Chinese + English queries,
download the best-looking image. Reject non-image files (pdf/djvu) and
obviously-unrelated results.
"""
import urllib.parse, urllib.request, json, os, sys, re, time

UA = "Mozilla/5.0 (caipu-bot; contact: bu@x2d.cc)"
OUT = "/home/admin/caipu_work/images"
os.makedirs(OUT, exist_ok=True)

DISHES = [
    # (idx, category, name_cn, english_queries, extra_cn_hint)
    ("01","凉菜","拍黄瓜",               ["smashed cucumber","Pai huang gua","smacked cucumber"]),
    ("02","凉菜","凉拌豆腐",             ["cold tofu","liangban tofu","chilled tofu salad"]),
    ("03","凉菜","干豆腐拌黄瓜丝",       ["dried tofu cucumber salad","doufu pi"]),

    ("04","热菜","炖鱼",                 ["braised fish Chinese","stewed fish Chinese","红烧鱼"]),
    ("05","热菜","炖排骨",               ["braised pork ribs","stewed pork ribs Chinese","冬瓜炖排骨"]),
    ("06","热菜","红烧大虾",             ["braised prawns","red-cooked shrimp","Chinese braised shrimp"]),
    ("07","热菜","西红柿炒鸡蛋",         ["stir-fried tomato egg","tomato scrambled eggs Chinese"]),
    ("08","热菜","鸡蛋炒西葫芦",         ["stir-fried zucchini egg","Chinese zucchini egg"]),
    ("09","热菜","大葱炒鸡蛋",           ["scallion scrambled eggs","Chinese green onion egg"]),
    ("10","热菜","炒西葫芦",             ["stir-fried zucchini Chinese","Chinese zucchini dish"]),
    ("11","热菜","鸡蛋洋葱",             ["onion scrambled egg","Chinese onion egg"]),
    ("12","热菜","肉末土豆胡萝卜",       ["minced pork potato carrot","Chinese minced pork stew"]),
    ("13","热菜","炒油麦菜",             ["stir-fried indian lettuce","youmai cai"]),
    ("14","热菜","炒豆芽",               ["stir-fried bean sprouts","Chinese bean sprouts"]),
    ("15","热菜","豆腐大头菜",           ["tofu cabbage","Chinese cabbage tofu"]),
    ("16","热菜","蒜香西兰花",           ["garlic broccoli","Chinese broccoli garlic"]),
    ("17","热菜","蒜泥白肉",             ["Suan ni bai rou","garlic pork slices","pork with garlic sauce"]),
    ("18","热菜","青菜豆腐",             ["bok choy tofu","Chinese greens tofu"]),
    ("19","热菜","肉末豆腐",             ["minced pork tofu","mapo style tofu minced"]),
    ("20","热菜","西兰花牛肉蘑菇",       ["broccoli beef","beef broccoli mushroom"]),
    ("21","热菜","炖鸡翅",               ["braised chicken wings Chinese","red-cooked chicken wings"]),
    ("22","热菜","炖鸡腿土豆",           ["Chinese chicken potato stew","braised chicken leg potato"]),
    ("23","热菜","牛肉土豆胡萝卜",       ["beef potato carrot stew","Chinese beef stew"]),
    ("24","热菜","排骨炖豆角",           ["pork ribs green beans","ribs with string beans"]),

    ("25","汤品","萝卜汤",               ["radish soup Chinese","Chinese daikon soup"]),
    ("26","汤品","菠菜汤",               ["spinach soup Chinese","Chinese spinach soup"]),
    ("27","汤品","西红柿汤",             ["tomato egg soup Chinese","tomato soup Chinese"]),
    ("28","汤品","冬瓜虾皮汤",           ["winter melon soup","dongguatang"]),
    ("29","汤品","黄瓜蛋花汤",           ["cucumber egg drop soup","egg drop soup"]),
    ("30","汤品","排骨汤",               ["pork ribs soup","paigu tang"]),

    ("31","主食","米饭",                 ["cooked white rice bowl","steamed rice bowl"]),
    ("32","主食","馒头",                 ["Mantou bun","Chinese steamed bun"]),
    ("33","主食","蛋炒饭",               ["egg fried rice","Chinese egg fried rice"]),
    ("34","主食","意大利面",             ["spaghetti pasta","spaghetti bolognese"]),
    ("35","主食","炒米粉",               ["stir-fried rice noodles","fried rice vermicelli","台式炒米粉"]),
    ("36","主食","炒面",                 ["chow mein","Chinese fried noodles"]),
    ("37","主食","炸酱面",               ["zha jiang mian","Chinese noodles bean sauce"]),
    ("38","主食","牛肉面",               ["Taiwanese beef noodle","Lanzhou beef noodle","牛肉面"]),
]

BAD_EXT = re.compile(r"\.(pdf|djvu|svg|ogv|webm|gif)$", re.I)
# very loose keywords that reject results like "Calappa japonica" (a crab) for 馒头
REJECT_HINTS = ["Calappa","Senegalese","Ceebu","book","教科書","植物名","古籍","pdf","monument"]

def search(q, limit=8):
    params = {
        "action":"query","format":"json","generator":"search",
        "gsrsearch": q, "gsrnamespace":6, "gsrlimit":limit,
        "prop":"imageinfo","iiprop":"url|size|mime","iiurlwidth":900
    }
    url = "https://commons.wikimedia.org/w/api.php?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers={"User-Agent":UA})
    try:
        with urllib.request.urlopen(req, timeout=15) as r:
            d = json.load(r)
    except Exception as e:
        return [], str(e)
    pages = d.get("query",{}).get("pages",{})
    out = []
    # preserve search rank via 'index'
    items = sorted(pages.values(), key=lambda p: p.get("index",999))
    for p in items:
        title = p.get("title","")
        ii = p.get("imageinfo",[])
        if not ii: continue
        mime = ii[0].get("mime","")
        if not mime.startswith("image/"): continue
        if BAD_EXT.search(title): continue
        if any(h.lower() in title.lower() for h in REJECT_HINTS): continue
        w = ii[0].get("width",0); h = ii[0].get("height",0)
        if w and h and min(w,h) < 200: continue  # tiny
        url = ii[0].get("thumburl") or ii[0].get("url")
        if not url: continue
        out.append((title, url, w, h))
    return out, None

def download(url, path):
    req = urllib.request.Request(url, headers={"User-Agent":UA})
    with urllib.request.urlopen(req, timeout=20) as r:
        data = r.read()
    with open(path,"wb") as f: f.write(data)
    return len(data)

report = []
for idx, cat, cn, en_qs in DISHES:
    queries = [cn] + en_qs
    picked = None
    all_tried = []
    for q in queries:
        hits, err = search(q, limit=6)
        all_tried.append((q, len(hits), err))
        if hits:
            picked = (q, hits[0])
            break
        time.sleep(0.2)
    if picked:
        q, (title, url, w, h) = picked
        dst = os.path.join(OUT, f"{idx}_{cn}.jpg")
        try:
            size = download(url, dst)
            report.append((idx, cn, "OK", q, title, f"{w}x{h}", size, url))
            print(f"[{idx}] {cn:8s} OK via <{q}> {title[:40]}  {w}x{h} {size}B")
        except Exception as e:
            report.append((idx, cn, f"DL_FAIL:{e}", q, title, f"{w}x{h}", 0, url))
            print(f"[{idx}] {cn:8s} DOWNLOAD FAIL: {e}")
    else:
        report.append((idx, cn, "NO_MATCH", "", "", "", 0, ""))
        print(f"[{idx}] {cn:8s} NO MATCH  tried: {[q for q,_,_ in all_tried]}")
    time.sleep(0.3)

with open("/home/admin/caipu_work/report_wikimedia.tsv","w") as f:
    f.write("idx\tdish\tstatus\tmatched_query\ttitle\tsize\tbytes\turl\n")
    for r in report:
        f.write("\t".join(str(x) for x in r) + "\n")

ok = sum(1 for r in report if r[2]=="OK")
print(f"\n==== {ok}/{len(DISHES)} succeeded ====")
