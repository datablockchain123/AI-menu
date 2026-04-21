"""
Build Chinese restaurant-style menu docx with red-gold theme.
Layout:
  - Cover page
  - Section cover (凉菜/热菜/汤品/主食) each on new page
  - Dish grid: 2 columns x 3 rows = 6 per page, image + name
  - Weekly plan table
"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

IMG_DIR = "/home/admin/caipu_work/images"
OUT = "/home/admin/caipu_work/家常菜谱-v1.0.docx"

RED  = RGBColor(0x8B, 0x1A, 0x1A)  # 中国红
GOLD = RGBColor(0xC9, 0xA9, 0x61)  # 暗金
BLACK= RGBColor(0x2B, 0x1B, 0x17)
CREAM= "FDF6E3"

SECTIONS = [
    ("凉 菜","Cold Dishes",[
        ("01","拍黄瓜"),("02","凉拌豆腐"),("03","干豆腐拌黄瓜丝"),("04","凉拌菠菜"),
    ]),
    ("热 菜","Hot Dishes",[
        ("01","炖鱼"),("02","炖排骨"),("03","红烧大虾"),("04","西红柿炒鸡蛋"),
        ("05","鸡蛋炒西葫芦"),("06","大葱炒鸡蛋"),("07","炒西葫芦"),("08","鸡蛋洋葱"),
        ("09","肉末土豆胡萝卜"),("10","炒油麦菜"),("11","炒豆芽"),("12","胡萝卜大头菜"),
        ("13","蒜香西兰花"),("14","蒜泥白肉"),("15","青菜豆腐"),("16","肉末豆腐"),
        ("17","西兰花牛肉蘑菇"),("18","炖鸡翅"),("19","炖鸡腿土豆"),("20","牛肉土豆胡萝卜"),
        ("21","排骨炖豆角"),("22","猪肚青椒"),("23","三文鱼"),
    ]),
    ("汤 品","Soups",[
        ("01","白萝卜虾皮汤"),("02","菠菜汤"),("03","西红柿汤"),("04","冬瓜虾皮汤"),
        ("05","黄瓜蛋花汤"),("06","排骨冬瓜汤"),
    ]),
    ("主 食","Staples",[
        ("01","米饭"),("02","馒头"),("03","蛋炒饭"),("04","意大利面"),("05","炒米粉"),
        ("06","炒面"),("07","炸酱面"),("08","牛肉面"),
    ]),
]

WEEK_PLAN = [
    # day, lunch_quick, dinner_cold, dinner_hot, dinner_soup, dinner_staple
    ("周一","西红柿炒鸡蛋 + 米饭",      "拍黄瓜",        "炖排骨 / 炒油麦菜",       "白萝卜虾皮汤", "米饭"),
    ("周二","蛋炒饭",                  "凉拌豆腐",      "三文鱼 / 蒜香西兰花",     "菠菜汤",       "馒头"),
    ("周三","炒面",                    "干豆腐拌黄瓜丝","红烧大虾 / 炒豆芽",        "西红柿汤",     "米饭"),
    ("周四","肉末豆腐 + 米饭",          "拍黄瓜",        "炖鸡翅 / 炒西葫芦",       "黄瓜蛋花汤",   "米饭"),
    ("周五","炒米粉",                  "凉拌豆腐",      "肉末土豆胡萝卜 / 炒油麦菜","冬瓜虾皮汤",   "馒头"),
    ("周六","牛肉面",                  "干豆腐拌黄瓜丝","蒜泥白肉 / 青菜豆腐",     "排骨冬瓜汤",   "米饭"),
    ("周日","意大利面",                "拍黄瓜",        "西兰花牛肉蘑菇 / 鸡蛋洋葱","菠菜汤",       "米饭"),
]

# ---------- Burmese (for the maid) ----------
MM_FONT = "Pyidaungsu"  # Myanmar Unicode. Windows 10+ has "Myanmar Text" as fallback.

MM_DISH = {
    # 凉 菜 — အသုပ်
    "拍黄瓜":         "သခွားသီးသုပ်",
    "凉拌豆腐":       "တိုဟူးသုပ်",
    "干豆腐拌黄瓜丝": "တိုဟူးခြောက် သခွားသီးသုပ်",
    "凉拌菠菜":       "ဟင်းနုနွယ်ရွက် သုပ်",
    # 热 菜 — ဟင်းပွဲ
    "炖鱼":           "ငါး ဟင်းချက်",
    "炖排骨":         "ဝက်နံရိုး ဟင်းချက်",
    "红烧大虾":       "ပုဇွန်ကြီး ဆီပြန်",
    "西红柿炒鸡蛋":   "ခရမ်းချဉ်သီး ကြက်ဥ ကြော်",
    "鸡蛋炒西葫芦":   "ဇူခီနီ ကြက်ဥ ကြော်",
    "大葱炒鸡蛋":     "ကြက်သွန်မြိတ် ကြက်ဥ ကြော်",
    "炒西葫芦":       "ဇူခီနီ ကြော်",
    "鸡蛋洋葱":       "ကြက်သွန်နီ ကြက်ဥ ကြော်",
    "肉末土豆胡萝卜": "ဝက်သားညက် အာလူး မုန်လာဥနီ ကြော်",
    "炒油麦菜":       "ဆလပ်ရိုင်းရွက် ကြော်",
    "炒豆芽":         "ပဲပင်ပေါက် ကြော်",
    "胡萝卜大头菜":   "မုန်လာဥနီ ဂေါ်ဖီထုပ် ကြော်",
    "蒜香西兰花":     "ဘရိုကိုလီ ကြက်သွန်ဖြူ ကြော်",
    "蒜泥白肉":       "ဝက်သားပြုတ် ကြက်သွန်ဖြူဆော့စ်",
    "青菜豆腐":       "ဟင်းရွက်စိမ်း တိုဟူး ကြော်",
    "肉末豆腐":       "ဝက်သားညက် တိုဟူး ကြော်",
    "西兰花牛肉蘑菇": "အမဲသား ဘရိုကိုလီ မှို ကြော်",
    "炖鸡翅":         "ကြက်တောင်ပံ ဟင်းချက်",
    "炖鸡腿土豆":     "ကြက်ပေါင် အာလူး ဟင်းချက်",
    "牛肉土豆胡萝卜": "အမဲသား အာလူး မုန်လာဥနီ ဟင်းချက်",
    "排骨炖豆角":     "ဝက်နံရိုး ပဲသီးရှည် ဟင်းချက်",
    "猪肚青椒":       "ဝက်ဝမ်းဗိုက် ငရုတ်သီးစိမ်း ကြော်",
    "三文鱼":         "ဆော်လမွန် ငါး",
    # 汤 品 — ဟင်းချို
    "白萝卜虾皮汤":   "မုန်လာဥဖြူ ပုဇွန်ခြောက် ဟင်းချို",
    "菠菜汤":         "ဟင်းနုနွယ်ရွက် ဟင်းချို",
    "西红柿汤":       "ခရမ်းချဉ်သီး ဟင်းချို",
    "冬瓜虾皮汤":     "ဘူးသီးဖြူ ပုဇွန်ခြောက် ဟင်းချို",
    "黄瓜蛋花汤":     "သခွားသီး ကြက်ဥ ဟင်းချို",
    "排骨冬瓜汤":     "ဝက်နံရိုးနှင့် ဆောင်းဖရဲသီးဟင်းချို",
    # 主 食 — ထမင်း / ခေါက်ဆွဲ
    "米饭":           "ထမင်းဖြူ",
    "馒头":           "တရုတ်ပေါင်မုန့်",
    "蛋炒饭":         "ကြက်ဥ ထမင်းကြော်",
    "意大利面":       "စပါဂတ္တီ ခေါက်ဆွဲ",
    "炒米粉":         "ဆန်ခေါက်ဆွဲ ကြော်",
    "炒面":           "ခေါက်ဆွဲကြော်",
    "炸酱面":         "ပဲငံပြာရည် ခေါက်ဆွဲ",
    "牛肉面":         "အမဲသား ခေါက်ဆွဲ",
}

MM_SECTION = {
    "凉 菜": "အသုပ်",
    "热 菜": "ဟင်းပွဲ",
    "汤 品": "ဟင်းချို",
    "主 食": "ထမင်း · ခေါက်ဆွဲ",
}

MM_DAY = {
    "周一": "တနင်္လာ",
    "周二": "အင်္ဂါ",
    "周三": "ဗုဒ္ဓဟူး",
    "周四": "ကြာသပတေး",
    "周五": "သောကြာ",
    "周六": "စနေ",
    "周日": "တနင်္ဂနွေ",
}

MM_HEADER = {
    "日期":          "နေ့ရက်",
    "午餐（快手）":  "နေ့လယ်စာ (မြန်ဆန်)",
    "晚餐 · 凉菜":   "ညစာ · အသုပ်",
    "晚餐 · 热菜":   "ညစာ · ဟင်းပွဲ",
    "晚餐 · 汤品":   "ညစာ · ဟင်းချို",
    "晚餐 · 主食":   "ညစာ · ထမင်း / ခေါက်ဆွဲ",
}

def mm_cell(text):
    """Translate a weekly-plan cell like '炖排骨 / 炒油麦菜' or '西红柿炒鸡蛋 + 米饭'."""
    parts = [p.strip() for p in text.split("/")]
    out = []
    for p in parts:
        if "+" in p:
            subs = [s.strip() for s in p.split("+")]
            out.append(" + ".join(MM_DISH.get(s, s) for s in subs))
        else:
            out.append(MM_DISH.get(p, p))
    return " / ".join(out)


# ---------- low-level helpers ----------

def set_font(run, name="宋体", size=12, color=None, bold=False, eastasia=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None: run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts"); rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), eastasia or name)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)

def shade_cell(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)

def set_cell_border(cell, color="C9A961", sz="8"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top","left","bottom","right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), sz)
        b.set(qn("w:color"), color)
        tcBorders.append(b)
    tcPr.append(tcBorders)

def set_cell_margin(cell, top=60, right=60, bottom=60, left=60):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for edge, val in (("top",top),("left",left),("bottom",bottom),("right",right)):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:w"), str(val))
        e.set(qn("w:type"), "dxa")
        tcMar.append(e)
    tcPr.append(tcMar)

def add_page_border(doc, color="C9A961", sz="18"):
    sectPr = doc.sections[0]._sectPr
    pgBorders = OxmlElement("w:pgBorders")
    pgBorders.set(qn("w:offsetFrom"), "page")
    for edge in ("top","left","bottom","right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), sz)
        b.set(qn("w:space"), "24")
        b.set(qn("w:color"), color)
        pgBorders.append(b)
    sectPr.append(pgBorders)

_BOOKMARK_ID = 0

def add_bookmark(paragraph, name):
    """Anchor bookmark around the paragraph so PAGEREF returns its page."""
    global _BOOKMARK_ID
    _BOOKMARK_ID += 1
    bid = str(_BOOKMARK_ID)
    p_el = paragraph._p
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bid)
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bid)
    pPr = p_el.find(qn("w:pPr"))
    if pPr is not None:
        pPr.addnext(start)
    else:
        p_el.insert(0, start)
    p_el.append(end)

def add_pageref(paragraph, bookmark_name, font_kwargs):
    """Append a PAGEREF field to paragraph; Word fills in the page on open/F9."""
    p_el = paragraph._p
    def _r(child):
        r = OxmlElement("w:r"); r.append(child); return r
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    p_el.append(_r(fld_begin))
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" PAGEREF {bookmark_name} \\h "
    p_el.append(_r(instr))
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    p_el.append(_r(fld_sep))
    placeholder = paragraph.add_run("1")
    set_font(placeholder, **font_kwargs)
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    p_el.append(_r(fld_end))

def add_page_number_footer(doc, font_name="Times New Roman", size=10, color=None):
    """Footer: "X / Y" centered, using PAGE and NUMPAGES fields."""
    sec = doc.sections[0]
    footer = sec.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def _append_field(instr):
        p_el = p._p
        def _r(child):
            r = OxmlElement("w:r"); r.append(child); return r
        fb = OxmlElement("w:fldChar"); fb.set(qn("w:fldCharType"), "begin")
        p_el.append(_r(fb))
        it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve")
        it.text = instr
        p_el.append(_r(it))
        fs = OxmlElement("w:fldChar"); fs.set(qn("w:fldCharType"), "separate")
        p_el.append(_r(fs))
        ph = p.add_run("1")
        set_font(ph, name=font_name, size=size, color=color)
        fe = OxmlElement("w:fldChar"); fe.set(qn("w:fldCharType"), "end")
        p_el.append(_r(fe))

    _append_field(" PAGE ")
    set_font(p.add_run(" / "), name=font_name, size=size, color=color)
    _append_field(" NUMPAGES ")


def set_page_break_before(paragraph):
    """Force paragraph to start on a new page via w:pageBreakBefore (avoids the
    Word-only blank-page bug caused by standalone <w:br type='page'/> paragraphs)."""
    pPr = paragraph._p.get_or_add_pPr()
    for e in pPr.findall(qn("w:pageBreakBefore")):
        pPr.remove(e)
    pbb = OxmlElement("w:pageBreakBefore")
    pPr.insert(0, pbb)


def add_hr(para, color="C9A961"):
    p_pr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    p_pr.append(pBdr)


# ---------- build ----------

doc = Document()

# Page setup A4
sec = doc.sections[0]
sec.page_height = Cm(29.7)
sec.page_width  = Cm(21.0)
sec.top_margin = Cm(2.0)
sec.bottom_margin = Cm(2.0)
sec.left_margin = Cm(1.8)
sec.right_margin = Cm(1.8)
add_page_border(doc)
add_page_number_footer(doc, font_name="Times New Roman", size=10, color=GOLD)

# ---- Cover ----
for _ in range(3):
    doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("家 宴 菜 谱"), name="华文行楷", eastasia="华文行楷", size=72, color=RED, bold=True)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("Family Kitchen Menu"), name="Times New Roman", eastasia="宋体", size=18, color=GOLD, bold=False)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("မိသားစု ဟင်းရွေး စာအုပ်"), name=MM_FONT, eastasia=MM_FONT, size=18, color=GOLD)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_hr(p, color="8B1A1A")

for _ in range(2): doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("◆ 凉菜 · 热菜 · 汤品 · 主食 ◆"), name="楷体", eastasia="楷体", size=20, color=BLACK)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("◆ အေးသော · ပူသော · ဟင်းချို · ထမင်း ◆"),
         name=MM_FONT, eastasia=MM_FONT, size=14, color=BLACK)

for _ in range(3): doc.add_paragraph()
_COUNTS = {t: len(ds) for t, _e, ds in SECTIONS}
_N_COLD  = _COUNTS.get("凉 菜", 0)
_N_HOT   = _COUNTS.get("热 菜", 0)
_N_SOUP  = _COUNTS.get("汤 品", 0)
_N_STAPL = _COUNTS.get("主 食", 0)

def _mm_num(n):
    return str(n).translate(str.maketrans("0123456789", "၀၁၂၃၄၅၆၇၈၉"))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run(f"凉菜 {_N_COLD} 款  ·  热菜 {_N_HOT} 款  ·  汤品 {_N_SOUP} 款  ·  主食 {_N_STAPL} 款"),
         name="楷体", eastasia="楷体", size=14, color=GOLD)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run(f"အသုပ် {_mm_num(_N_COLD)} · ဟင်းပွဲ {_mm_num(_N_HOT)} · ဟင်းချို {_mm_num(_N_SOUP)} · ထမင်း {_mm_num(_N_STAPL)}"),
         name=MM_FONT, eastasia=MM_FONT, size=12, color=GOLD)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("含一周参考菜单"), name="楷体", eastasia="楷体", size=14, color=GOLD)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("တစ်ပတ်စာ အညွှန်း အပါအဝင်"),
         name=MM_FONT, eastasia=MM_FONT, size=12, color=GOLD)

# Version marker at bottom of cover
for _ in range(2): doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
set_font(p.add_run("版本 1.0  ·  Version 1.0"),
         name="Times New Roman", eastasia="楷体", size=11, color=GOLD)

# ---- Index page ----
p = doc.add_paragraph()
set_page_break_before(p)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("目 录"), name="华文行楷", eastasia="华文行楷", size=48, color=RED, bold=True)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("Index  ·  မာတိကာ"), name=MM_FONT, eastasia=MM_FONT, size=16, color=GOLD)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_hr(p, color="C9A961")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("（在 Word 中按 Ctrl+A 后 F9 可刷新页码）"),
         name="楷体", eastasia="楷体", size=10, color=GOLD)

for _ci, (title_cn, title_en, dishes) in enumerate(SECTIONS, start=1):
    # section sub-header
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_font(p.add_run(f"  ◆ {title_cn}  ·  {title_en}  ·  "),
             name="华文行楷", eastasia="华文行楷", size=14, color=RED, bold=True)
    set_font(p.add_run(MM_SECTION.get(title_cn, "")),
             name=MM_FONT, eastasia=MM_FONT, size=11, color=RED, bold=True)
    # 3 cols for long sections (>6 dishes), 2 cols otherwise
    n = len(dishes)
    cols_n = 3 if n > 6 else 2
    col_w_cm = 5.8 if cols_n == 3 else 8.5
    tab_pos_cm = 5.3 if cols_n == 3 else 7.8
    cn_size = 10 if cols_n == 3 else 11
    mm_size = 7 if cols_n == 3 else 8
    rows = (n + cols_n - 1) // cols_n
    tbl = doc.add_table(rows=rows, cols=cols_n)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for col in tbl.columns:
        col.width = Cm(col_w_cm)
    for i, (idx, name) in enumerate(dishes):
        r = i % rows
        c = i // rows
        cell = tbl.cell(r, c)
        cell.width = Cm(col_w_cm)
        set_cell_margin(cell, 10, 40, 10, 40)
        cp = cell.paragraphs[0]
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(0)
        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cp.paragraph_format.tab_stops.add_tab_stop(
            Cm(tab_pos_cm), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        set_font(cp.add_run(f"{idx} · {name} "),
                 name="楷体", eastasia="楷体", size=cn_size, color=BLACK)
        mm_name = MM_DISH.get(name, "")
        if mm_name:
            set_font(cp.add_run(mm_name),
                     name=MM_FONT, eastasia=MM_FONT, size=mm_size, color=GOLD)
        set_font(cp.add_run("\t"),
                 name="楷体", eastasia="楷体", size=cn_size, color=BLACK)
        add_pageref(cp, f"dish_{_ci}_{idx}",
                    {"name": "楷体", "eastasia": "楷体",
                     "size": cn_size, "color": RED, "bold": True})

# ---- Category pages ----
def section_title(title_cn, title_en, chapter_roman, dish_count):
    # Full-page category title — uses pageBreakBefore on first paragraph to
    # start a new page (avoids Word's phantom blank-page bug).
    p = doc.add_paragraph()
    set_page_break_before(p)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(36)
    set_font(p.add_run(f"— Chapter {chapter_roman} —"),
             name="Times New Roman", eastasia="宋体", size=16, color=GOLD, bold=False)
    # CN title
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run(title_cn), name="华文行楷", eastasia="华文行楷",
             size=60, color=RED, bold=True)
    # EN title
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run(title_en), name="Times New Roman", eastasia="宋体",
             size=20, color=GOLD, bold=False)
    # Burmese title
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run(MM_SECTION.get(title_cn, "")),
             name=MM_FONT, eastasia=MM_FONT, size=22, color=GOLD)
    # divider
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_hr(p, color="C9A961")
    # dish count
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(8)
    set_font(p.add_run(f"本 章 共 {dish_count} 道"),
             name="楷体", eastasia="楷体", size=14, color=BLACK)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    set_font(p.add_run(f"စုစုပေါင်း {dish_count} မျိုး"),
             name=MM_FONT, eastasia=MM_FONT, size=11, color=BLACK)
    # NOTE: no trailing add_page_break — dish_grid's first batch carries its own
    # pageBreakBefore to start a new page cleanly.

def dish_grid(dishes, cat_num, cols=2, rows_per_page=3):
    """cat_num: 1=凉菜 2=热菜 3=汤品 4=主食. Image filename is `{cat_num}_{idx}_{name}.jpg`."""
    per_page = cols * rows_per_page
    for pi in range(0, len(dishes), per_page):
        batch = dishes[pi:pi+per_page]
        rows = (len(batch) + cols - 1) // cols
        tbl = doc.add_table(rows=rows*2, cols=cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        # Every batch starts on a new page — via pageBreakBefore on (0,0) cell's
        # first paragraph (avoids Word's phantom blank-page bug).
        set_page_break_before(tbl.cell(0, 0).paragraphs[0])
        # set column widths
        col_w = Cm(8.4)
        for col in tbl.columns:
            col.width = col_w
        for i, (idx, name) in enumerate(batch):
            r = (i // cols) * 2
            c = i % cols
            img_cell = tbl.cell(r, c)
            name_cell = tbl.cell(r+1, c)
            # image
            img_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margin(img_cell, 60, 120, 10, 120)
            p = img_cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            img_path = os.path.join(IMG_DIR, f"{cat_num}_{idx}_{name}.jpg")
            if os.path.exists(img_path):
                p.add_run().add_picture(img_path, width=Cm(6.8), height=Cm(5.1))
            # name cell (No. badge + Chinese + Burmese)
            name_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margin(name_cell, 30, 60, 40, 60)
            # Line 1: No. badge
            pb = name_cell.paragraphs[0]
            pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pb.paragraph_format.space_before = Pt(0)
            pb.paragraph_format.space_after = Pt(0)
            set_font(pb.add_run(f"No. {idx}"),
                     name="Times New Roman", eastasia="楷体",
                     size=10, color=GOLD, bold=True)
            # Line 2: Chinese name (large red)
            pn = name_cell.add_paragraph()
            pn.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pn.paragraph_format.space_before = Pt(0)
            pn.paragraph_format.space_after = Pt(0)
            set_font(pn.add_run(name), name="华文行楷", eastasia="华文行楷",
                     size=22, color=RED, bold=True)
            add_bookmark(pn, f"dish_{cat_num}_{idx}")
            # Line 3: Burmese name (gold)
            mm_name = MM_DISH.get(name, "")
            if mm_name:
                pm = name_cell.add_paragraph()
                pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pm.paragraph_format.space_before = Pt(0)
                pm.paragraph_format.space_after = Pt(0)
                set_font(pm.add_run(mm_name),
                         name=MM_FONT, eastasia=MM_FONT, size=11, color=GOLD)
            # gold border around name cell only
            set_cell_border(name_cell, color="C9A961", sz="6")
            # row heights (approx)
            from docx.enum.table import WD_ROW_HEIGHT_RULE
            tbl.rows[r].height = Cm(5.4)
            tbl.rows[r].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            tbl.rows[r+1].height = Cm(2.4)
            tbl.rows[r+1].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        # fill empty cells if last batch short
        empty_start = len(batch)
        for i in range(empty_start, rows*cols):
            r = (i // cols)*2; c = i % cols
            # leave cells empty
        # (no explicit add_page_break between batches — each batch's first cell
        #  has pageBreakBefore set above)

_ROMANS = ["I", "II", "III", "IV", "V", "VI"]
for _i, (title_cn, title_en, dishes) in enumerate(SECTIONS):
    section_title(title_cn, title_en, _ROMANS[_i], len(dishes))
    dish_grid(dishes, cat_num=_i + 1)

# ---- Weekly plan page ----
p = doc.add_paragraph()
set_page_break_before(p)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
set_font(p.add_run("一 周 参 考 菜 单"), name="华文行楷", eastasia="华文行楷", size=24, color=RED, bold=True)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
set_font(p.add_run("Weekly Plan (Reference Only)  ·  တစ်ပတ်စာ ဟင်းစီစဉ်"),
         name=MM_FONT, eastasia=MM_FONT, size=11, color=GOLD)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
add_hr(p, color="C9A961")

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(0)
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_font(p.add_run(" 说明：午餐面向小学生，选择简单快手；晚餐为 凉菜×1 + 热菜×1-2 + 汤×1 + 主食 的搭配，可按当周食材灵活替换。"),
         name="楷体", eastasia="楷体", size=9, color=BLACK)
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2)
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_font(p.add_run(" မှတ်ချက် — နေ့လယ်စာ: ကလေးအတွက် မြန်ဆန်လွယ်ကူသော ဟင်း။ ညစာ: အသုပ်×၁ + ဟင်းပွဲ×၁–၂ + ဟင်းချို×၁ + ထမင်း/ခေါက်ဆွဲ။"),
         name=MM_FONT, eastasia=MM_FONT, size=7, color=BLACK)

headers = ["日期","午餐（快手）","晚餐 · 凉菜","晚餐 · 热菜","晚餐 · 汤品","晚餐 · 主食"]
tbl = doc.add_table(rows=1+len(WEEK_PLAN), cols=len(headers))
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
col_widths = [Cm(1.4), Cm(3.2), Cm(2.6), Cm(5.2), Cm(2.6), Cm(2.4)]
for i, w in enumerate(col_widths):
    for cell in tbl.columns[i].cells:
        cell.width = w
CREAM_WHITE = RGBColor(0xFF, 0xF8, 0xDC)
# header (CN + MM)
from docx.enum.table import WD_ROW_HEIGHT_RULE
for i, h in enumerate(headers):
    cell = tbl.cell(0, i)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    shade_cell(cell, "8B1A1A")
    set_cell_border(cell, color="C9A961", sz="10")
    set_cell_margin(cell, 20, 40, 20, 40)
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    set_font(p.add_run(h), name="华文行楷", eastasia="华文行楷", size=11, color=CREAM_WHITE, bold=True)
    mm_h = MM_HEADER.get(h, "")
    if mm_h:
        pm = cell.add_paragraph(); pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pm.paragraph_format.space_before = Pt(0)
        pm.paragraph_format.space_after = Pt(0)
        pm.paragraph_format.line_spacing = 1.0
        set_font(pm.add_run(mm_h),
                 name=MM_FONT, eastasia=MM_FONT, size=7, color=CREAM_WHITE)
# header row height
tbl.rows[0].height = Cm(1.0)
tbl.rows[0].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
# rows (CN + MM)
for ri, row in enumerate(WEEK_PLAN, start=1):
    for ci, val in enumerate(row):
        cell = tbl.cell(ri, ci)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        # Day column: solid gold background; otherwise alternating cream
        if ci == 0:
            shade_cell(cell, "F5E6B8")
        else:
            shade_cell(cell, "FDF6E3" if ri % 2 == 1 else "F7ECD0")
        set_cell_border(cell, color="C9A961", sz="6")
        set_cell_margin(cell, 10, 30, 10, 30)
        p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        color = RED if ci == 0 else BLACK
        bold = (ci == 0)
        cn_size = 10 if ci == 0 else 8
        set_font(p.add_run(val), name="楷体", eastasia="楷体", size=cn_size, color=color, bold=bold)
        # Burmese line
        if ci == 0:
            mm_val = MM_DAY.get(val, "")
        else:
            mm_val = mm_cell(val)
        if mm_val:
            pm = cell.add_paragraph(); pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pm.paragraph_format.space_before = Pt(0)
            pm.paragraph_format.space_after = Pt(0)
            pm.paragraph_format.line_spacing = 1.0
            mm_size = 7 if ci == 0 else 6
            set_font(pm.add_run(mm_val),
                     name=MM_FONT, eastasia=MM_FONT, size=mm_size, color=color)
    # row height — compact yet readable
    tbl.rows[ri].height = Cm(1.1)
    tbl.rows[ri].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST

# final note
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(0)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("—— 祝您享用每一餐 ——"), name="华文行楷", eastasia="华文行楷", size=12, color=GOLD)
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("—— ပျော်ရွှင်စွာ သုံးဆောင်ပါရစေ ——"),
         name=MM_FONT, eastasia=MM_FONT, size=10, color=GOLD)

doc.save(OUT)
print(f"Saved: {OUT}")
print(f"Size: {os.path.getsize(OUT)} bytes")
