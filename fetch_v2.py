"""
Second pass: for dishes with clearly wrong matches, re-search with
stricter title validation. Requires at least one 'must-match' keyword
in the file title, and rejects known-bad cuisines/terms.
"""
import urllib.parse, urllib.request, json, os, re, time

UA = "Mozilla/5.0 (caipu-bot; contact: bu@x2d.cc)"
OUT = "/home/admin/caipu_work/images"

# dishes that need re-search with strict validators
# (idx, name_cn, queries_to_try, must_any, must_not_any)
STRICT = [
    ("02","凉拌豆腐",
     ["cold tofu salad","silken tofu cold dish","liangban","pidan tofu","皮蛋豆腐"],
     ["tofu","豆腐","doufu"],
     ["soup","汤","dimsum","dumpling","护国寺","sweet"]),
    ("03","干豆腐拌黄瓜丝",
     ["dried tofu salad cucumber","doufugan cucumber","五香豆腐干","tofu skin salad"],
     ["tofu","doufu","豆腐","bean curd"],
     ["Rujak","Indonesian","soup","dimsum"]),
    ("04","炖鱼",
     ["braised fish Chinese","hongshao yu","red-cooked fish","红烧鱼","酱焖鱼","fish stew Chinese"],
     ["fish","鱼","yu"],
     ["Senegalese","Thieboudienne","Ceebu","sushi","sashimi","raw","fry"]),
    ("08","鸡蛋炒西葫芦",
     ["zucchini egg stir-fry","zucchini scrambled egg","西葫芦鸡蛋","stir-fried zucchini egg"],
     ["zucchini","egg","西葫芦","蛋"],
     ["assortment","rice cake","soup","dumpling"]),
    ("10","炒西葫芦",
     ["stir-fried zucchini","zucchini Chinese dish","清炒西葫芦"],
     ["zucchini","西葫芦"],
     ["rice cake","assortment","lasagna"]),
    ("12","肉末土豆胡萝卜",
     ["minced pork potato","ground pork stew vegetables","肉末土豆","土豆胡萝卜炒肉"],
     ["pork","potato","土豆","肉","beef","ground","minced"],
     ["dumpling","lamb","roast","bbq"]),
    ("15","豆腐大头菜",
     ["tofu cabbage stir-fry","napa cabbage tofu","大白菜炖豆腐","白菜豆腐"],
     ["cabbage","tofu","豆腐","白菜","napa"],
     []),  # soup is okay as fallback visually
    ("16","蒜香西兰花",
     ["garlic broccoli stir-fry","broccoli garlic","清炒西兰花","蒜蓉西兰花"],
     ["broccoli","西兰花"],
     ["beef","meat","rice","sticky"]),
    ("18","青菜豆腐",
     ["green vegetables tofu","bok choy tofu","青菜豆腐汤","小白菜豆腐"],
     ["tofu","豆腐","cabbage","green","bok choy","qing cai"],
     ["dimsum","noodle","米線","麻辣","饺"]),
    ("19","肉末豆腐",
     ["minced pork tofu","mapo tofu","麻婆豆腐","ground pork tofu","肉末豆腐"],
     ["tofu","豆腐","mapo"],
     ["deep fried","skin roll","dimsum","soup only"]),
    ("21","炖鸡翅",
     ["chicken wings Chinese braised","red-cooked chicken wings","可乐鸡翅","红烧鸡翅"],
     ["wing","翅","wings"],
     ["whole chicken","Dezhou","roast chicken"]),
    ("22","炖鸡腿土豆",
     ["chicken potato stew Chinese","chicken drumstick potato","鸡腿炖土豆","土豆炖鸡"],
     ["chicken","鸡","potato","土豆"],
     ["shop","store","KTD","Crocodile","buffet","salad"]),
    ("24","排骨炖豆角",
     ["pork ribs green beans","ribs with string beans Chinese","排骨炖豆角","猪肉炖豆角"],
     ["ribs","排骨","bean","豆角","string bean"],
     ["BBQ","brisket","pulled pork","American"]),
    ("27","西红柿汤",
     ["tomato egg soup","Chinese tomato soup","番茄蛋汤","西红柿蛋花汤"],
     ["tomato","番茄","西红柿","soup"],
     ["护国寺","assortment","pasta","bread"]),
    ("29","黄瓜蛋花汤",
     ["cucumber egg drop soup","egg drop soup Chinese","蛋花汤","紫菜蛋花汤"],
     ["egg drop","cucumber","黄瓜","蛋花","egg flower"],
     ["Einlauf","Austrian","European","matzo"]),
    ("30","排骨汤",
     ["pork ribs soup Chinese","paigutang","莲藕排骨汤","冬瓜排骨汤","spare rib soup"],
     ["ribs","排骨","soup","汤","bone broth","pork bone"],
     ["Changsha","snack","noodle","rice"]),
    ("35","炒米粉",
     ["stir-fried rice vermicelli","fried rice noodles thin","新加坡炒米粉","台式炒米粉","mee hoon goreng"],
     ["vermicelli","mi fen","米粉","rice noodle"],
     ["wide","宽粉","dimsum"]),
    # these were borderline, try to improve
    ("14","炒豆芽",
     ["stir-fried mung bean sprouts","清炒豆芽","黄豆芽","bean sprout dish"],
     ["bean sprout","豆芽","sprout"],
     ["turnip cake","dimsum","noodle"]),
    ("31","米饭",
     ["bowl white rice","cooked rice bowl Chinese","steamed rice bowl"],
     ["rice","米饭","cooked rice","steamed rice"],
     ["Meshi","Japanese rice bowl","sushi","donburi"]),
    ("37","炸酱面",
     ["zhajiangmian Chinese","Beijing noodles bean sauce","老北京炸酱面"],
     ["zhajiang","炸酱","Beijing","bean sauce noodles"],
     ["Jajangmyeon","Korean"]),
]

BAD_EXT = re.compile(r"\.(pdf|djvu|svg|ogv|webm|gif)$", re.I)

def search(q, limit=15):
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
        return []
    pages = d.get("query",{}).get("pages",{})
    items = sorted(pages.values(), key=lambda p: p.get("index",999))
    out=[]
    for p in items:
        title = p.get("title","")
        ii = p.get("imageinfo",[])
        if not ii: continue
        mime = ii[0].get("mime","")
        if not mime.startswith("image/"): continue
        if BAD_EXT.search(title): continue
        w = ii[0].get("width",0); h = ii[0].get("height",0)
        if w and h and min(w,h) < 200: continue
        url_ = ii[0].get("thumburl") or ii[0].get("url")
        if not url_: continue
        out.append((title, url_, w, h))
    return out

def title_ok(title, must_any, must_not_any):
    tl = title.lower()
    if must_not_any and any(b.lower() in tl for b in must_not_any):
        return False
    if must_any and not any(a.lower() in tl for a in must_any):
        return False
    return True

def download(url, path):
    req = urllib.request.Request(url, headers={"User-Agent":UA})
    with urllib.request.urlopen(req, timeout=25) as r:
        data = r.read()
    with open(path,"wb") as f: f.write(data)
    return len(data)

updated=[]
still_bad=[]
for idx, cn, queries, must_any, must_not in STRICT:
    picked=None
    tried=[]
    for q in queries:
        hits = search(q, limit=15)
        for title,url_,w,h in hits:
            if title_ok(title, must_any, must_not):
                picked = (q, title, url_, w, h); break
        tried.append((q, len(hits), "OK" if picked else "skip"))
        if picked: break
        time.sleep(0.2)
    if picked:
        q,title,url_,w,h = picked
        dst = os.path.join(OUT, f"{idx}_{cn}.jpg")
        try:
            sz = download(url_, dst)
            updated.append((idx, cn, q, title, sz))
            print(f"[{idx}] {cn:10s} UPDATED via <{q}> → {title[:60]} ({w}x{h})")
        except Exception as e:
            still_bad.append((idx, cn, f"DL_FAIL:{e}"))
            print(f"[{idx}] {cn:10s} DL FAIL {e}")
    else:
        still_bad.append((idx, cn, f"no strict match tried={[t[0] for t in tried]}"))
        print(f"[{idx}] {cn:10s} STILL BAD, tried: {[t[0] for t in tried]}")
    time.sleep(0.3)

print(f"\nUpdated {len(updated)}, still bad {len(still_bad)}")
for r in still_bad: print("  -", r)
