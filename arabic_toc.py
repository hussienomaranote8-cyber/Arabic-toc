#!/usr/bin/env python3
"""arabic-toc: فهرس تلقائي لملفات Word/PDF العربية. لا يعدّل الملف الأصلي."""
import argparse, os, re, subprocess, sys, tempfile, shutil, unicodedata
import docx
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm
import pymupdf

try:
    from docx_format import format_docx as format_docx_file
except ImportError:  # الملف في نفس المجلد
    format_docx_file = None

AR_DIGITS = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")
CHAPTER = re.compile(r"^\s*(الفصل|الباب)\s+\S+")
SECTION = re.compile(r"^\s*(المبحث)\s+\S+")
SUBSEC = re.compile(r"^\s*(المطلب)\s+\S+")
NUMBERED = re.compile(r"^\s*(\d+(?:\.\d+){0,3})[\.\)\-–]?\s+\S+")
MAX_HEADING_LEN = 120


def norm(s):
    """تطبيع للمقارنة: إزالة التشكيل والتطويل وتوحيد الأرقام والأشكال."""
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"[\u064B-\u065F\u0670\u0640\u200e\u200f\u202a-\u202e]", "", s)
    s = s.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي").replace("ة", "ه")
    s = re.sub(r"[^\w]|_", "", s).lower()
    # PDF يستخرج ربطة لام-ألف (لا) بترتيب مقلوب (ال)، وده بيلخبط المقارنة.
    # الحل: نحذف الألف واللام من الطرفين ونقارن باقي الحروف بترتيبها.
    return s.replace("ا", "").replace("ل", "")


def tidy(text):
    """يشيل التطويل (ـــ) والرموز الاتجاهية ويضغط المسافات من نص العنوان."""
    text = re.sub(r"[\u0640\u200e\u200f\u202a-\u202e]", "", text)
    return re.sub(r"\s+", " ", text).strip()


def pattern_level(text):
    t = tidy(text)
    if not t or len(t) > MAX_HEADING_LEN:
        return None
    if CHAPTER.match(t): return 1
    if SECTION.match(t): return 2
    if SUBSEC.match(t): return 3
    m = NUMBERED.match(t.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")))
    if m and not t.rstrip().endswith(("؟", "،", ":")) and len(t) < 90:
        return m.group(1).count(".") + 1
    return None


def style_level(p):
    """مستوى العنوان من نمط Word (Heading N / عنوان N) أو من outlineLvl."""
    name = (p.style.name or "") if p.style is not None else ""
    m = re.match(r"^(?:heading|عنوان)\s*(\d)$", name.strip(), re.I)
    if m: return int(m.group(1))
    if name.strip().lower() == "title": return None
    ppr = p._p.pPr
    if ppr is not None:
        ol = ppr.find(qn("w:outlineLvl"))
        if ol is not None:
            v = int(ol.get(qn("w:val")))
            if v < 9: return v + 1
    # الأنماط الموروثة
    st = p.style
    while st is not None and st.base_style is not None:
        st = st.base_style
        m = re.match(r"^(?:heading|عنوان)\s*(\d)$", (st.name or "").strip(), re.I)
        if m: return int(m.group(1))
    return None


def headings_from_docx(path):
    d = docx.Document(path)
    paras = [p for p in d.paragraphs if p.text.strip()]
    styled = [(style_level(p), tidy(p.text)) for p in paras]
    if any(l for l, _ in styled):
        return [(l, t) for l, t in styled if l], "styles"
    pats = [(pattern_level(p.text), tidy(p.text)) for p in paras]
    return [(l, t) for l, t in pats if l], "patterns"


def to_pdf(path, outdir):
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", outdir, path],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
    return os.path.join(outdir, os.path.splitext(os.path.basename(path))[0] + ".pdf")


def headings_from_pdf(path):
    doc = pymupdf.open(path)
    out = []
    for page in doc:
        for line in page.get_text().splitlines():
            l = pattern_level(line)
            if l: out.append((l, tidy(line)))
    return out, "patterns"


TOC_TITLE = re.compile(r"^\s*(قائمة المحتويات|المحتويات|الفهرس|فهرس المحتويات|جدول المحتويات)\s*$")
CHAPTER_ONLY = re.compile(r"^\s*(الفصل|الباب)\s+\S+\s*$")


def clean_headings(headings):
    """يشيل عنوان الفهرس القديم، ويدمج (الفصل الأول) مع العنوان التالي إذا كُتبا في فقرتين."""
    out, i = [], 0
    while i < len(headings):
        l, t = headings[i]
        if TOC_TITLE.match(t):
            i += 1; continue
        if (l == 1 and CHAPTER_ONLY.match(t) and i + 1 < len(headings)
                and headings[i + 1][0] == 1 and not pattern_level(headings[i + 1][1])):
            out.append((1, f"{t.strip()}: {headings[i + 1][1].strip()}")); i += 2; continue
        out.append((l, t)); i += 1
    return out


def _hit(key, page):
    if not key: return False
    if key in page: return True
    rk = key[::-1]  # بعض ملفات PDF تُستخرج معكوسة
    return rk in page


def find_pages(headings, pdf_path):
    """لكل عنوان: الصفحات اللي يظهر فيها. الصفحات اللي شكلها فهرس قديم (عناوين كثيرة + أرقام صفحات على الأسطر) وتُتخطى.
    بعدها نختار بالترتيب أول صفحة >= صفحة العنوان السابق."""
    doc = pymupdf.open(pdf_path)
    pages = [norm(p.get_text()) for p in doc]
    keys = [norm(t) for _, t in headings]
    hits = [[i for i, pg in enumerate(pages) if _hit(k, pg)] for k in keys]
    density = {}
    for h in hits:
        for i in h: density[i] = density.get(i, 0) + 1
    tocline = re.compile(r"^\s*\d{1,3}(?=\D)|\.{3,}\s*\d+\s*$|\D\d{1,3}\s*$")
    def looks_toc(i):
        lines = [l for l in doc[i].get_text().splitlines() if l.strip()]
        return sum(1 for l in lines if len(l) < 90 and tocline.search(l)) >= 8
    toc_pages = {i for i, c in density.items() if c >= 8 and (c >= 20 or looks_toc(i))}
    for n, ((_, t), k) in enumerate(zip(headings, keys)):
        if [i for i in hits[n] if i not in toc_pages]:
            continue
        # عنوان طويل اتكسر ترتيبه في الـ PDF (اختلاط عربي/إنجليزي أو شرطة): نجرب أوله فقط
        for fk in (norm(t.split(":")[0]) if ":" in t else "", k[: max(6, int(len(k) * 0.5))]):
            if len(fk) >= 4:
                h = [i for i, pg in enumerate(pages) if _hit(fk, pg) and i not in toc_pages]
                if h:
                    hits[n] = h; break
    res, cur, missing = [], 0, 0
    for h in hits:
        cand = [i for i in h if i not in toc_pages and i >= cur]
        if cand:
            cur = cand[0]; res.append(cur + 1)
        else:
            missing += 1; res.append(None)
    return res, missing


def number(headings):
    """ترقيم 1 / 1.1 / 1.2 حسب العمق الفعلي، مع تصحيح القفزات في المستويات."""
    counters, out, prev = [], [], 0
    for lvl, text in headings:
        lvl = min(lvl, prev + 1) if prev else 1
        counters = counters[:lvl]
        while len(counters) < lvl: counters.append(0)
        counters[lvl - 1] += 1
        prev = lvl
        out.append((lvl, ".".join(map(str, counters)), text))
    return out


ORD = re.compile(r"^(أولا|ثانيا|ثالثا|رابعا|خامسا|سادسا|سابعا|ثامنا|تاسعا|عاشرا)\s*[:\-–.]\s*")


STRIP_ORDINALS = False


def clean_title(text, strip_ordinals=None):
    if strip_ordinals is None: strip_ordinals = STRIP_ORDINALS
    """يشيل الترقيم اليدوي من بداية العنوان إذا كان رقمًا فقط (1.2 عنوان)."""
    text = re.sub(r"^\s*[\d٠-٩]+(?:\.[\d٠-٩]+)*[\.\)\-–]?\s+", "", text)
    return ORD.sub("", text) if strip_ordinals else text


def build_toc_docx(rows, out_path, title="الفهرس", font="Noto Naskh Arabic", arabic_digits=False):
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, m, Cm(2.5))
    width = Cm(21 - 5)
    st = d.styles["Normal"]
    st.font.name = font; st.font.size = Pt(13)
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs"): rf.set(qn(a), font)
    cs = OxmlElement("w:szCs"); cs.set(qn("w:val"), "26"); rpr.append(cs)

    def rtl(p):
        ppr = p._p.get_or_add_pPr()
        ppr.append(OxmlElement("w:bidi"))
    def rtl_run(r):
        r._r.get_or_add_rPr().append(OxmlElement("w:rtl"))

    t = d.add_paragraph(); rtl(t)
    t.alignment = 0  # بداية السطر في الفقرات RTL = اليمين
    r = t.add_run(title); r.bold = True; r.font.size = Pt(20); rtl_run(r)
    rp = r._r.get_or_add_rPr()
    for tag, val in (("w:bCs", None), ("w:szCs", "40")):
        e = OxmlElement(tag)
        if val: e.set(qn("w:val"), val)
        rp.append(e)
    t.paragraph_format.space_after = Pt(14)
    for lvl, num, text, page in rows:
        p = d.add_paragraph(); rtl(p)
        pf = p.paragraph_format
        pf.left_indent = Cm(0.9 * (lvl - 1))  # في فقرات RTL معنى left هو بداية السطر (اليمين)
        pf.space_after = Pt(4 if lvl > 1 else 6)
        pf.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        label = f"{num}  {clean_title(text)}"
        pg = "" if page is None else str(page)
        if arabic_digits:
            label = label.translate(AR_DIGITS); pg = pg.translate(AR_DIGITS)
        r1 = p.add_run(label); rtl_run(r1); r1.bold = (lvl == 1)
        r2 = p.add_run("\t" + (pg if pg else "؟")); rtl_run(r2)
    d.save(out_path)


def build_markdown(rows, title="الفهرس"):
    lines = [f"# {title}", ""]
    for lvl, num, text, page in rows:
        pg = page if page is not None else "؟"
        lines.append(f"{'  ' * (lvl - 1)}- {num} {clean_title(text)} ... {pg}")
    return "\n".join(lines) + "\n"


def main():
    ap = argparse.ArgumentParser(description="فهرس تلقائي من ملف Word أو PDF عربي")
    ap.add_argument("input", help="ملف .docx أو .pdf")
    ap.add_argument("-o", "--outdir", default=".", help="مجلد المخرجات")
    ap.add_argument("--max-level", type=int, default=3, help="أقصى عمق للعناوين (الافتراضي 3)")
    ap.add_argument("--arabic-digits", action="store_true", help="أرقام هندية ١٢٣ بدل 123")
    ap.add_argument("--strip-ordinals", action="store_true", help="يشيل (أولا: / ثانيا:) من بداية العناوين لأن الترقيم الآلي يغني عنها")
    ap.add_argument("--font", default="Noto Naskh Arabic")
    ap.add_argument("--format", action="store_true",
                    help="يكتب كمان نسخة منسّقة من الملف: Arial 14 للنص، Arial 16 للعناوين، تباعد 1.25")
    ap.add_argument("--format-only", action="store_true",
                    help="تنسيق الملف بس من غير ما يطلّع فهرس")
    ap.add_argument("--format-font", default="Arial", help="خط النسخة المنسّقة (افتراضي Arial)")
    ap.add_argument("--body-pt", type=float, default=14, help="مقاس نص النسخة المنسّقة (افتراضي 14)")
    ap.add_argument("--heading-pt", type=float, default=16, help="مقاس عناوين النسخة المنسّقة (افتراضي 16)")
    ap.add_argument("--line-spacing", type=float, default=1.25, help="تباعد الأسطر (افتراضي 1.25)")
    ap.add_argument("--heading-color", default="1F3864", help="لون العناوين hex (افتراضي 1F3864 كحلي غامق)")
    a = ap.parse_args()
    global STRIP_ORDINALS
    STRIP_ORDINALS = a.strip_ordinals
    src = os.path.abspath(a.input)
    ext = os.path.splitext(src)[1].lower()
    os.makedirs(a.outdir, exist_ok=True)
    base = os.path.splitext(os.path.basename(src))[0]

    # التنسيق أول حاجة: ملف جديد جنب الأصل، والملف الأصلي ما يتفتحش للكتابة
    if a.format or a.format_only:
        if ext != ".docx":
            sys.exit("التنسيق بيشتغل على .docx بس")
        if format_docx_file is None:
            sys.exit("مفيش docx_format.py جنب arabic_toc.py")
        out_formatted = os.path.join(a.outdir, base + "_formatted.docx")
        st = format_docx_file(src, out_formatted, a.format_font, a.body_pt, a.heading_pt,
                              a.line_spacing, a.heading_color)
        print(f"نسخة منسّقة: {out_formatted}")
        print(f"  خطوط اتشالت من الـ runs: {st['font_cleared']} | مقاسات ورثت من النمط: {st['size_cleared']} "
              f"| فقرات اتظبط تباعدها: {st['spacing_cleared']} | معادلات/رموز محمية: {st['protected']}")
        if a.format_only:
            return

    tmp = tempfile.mkdtemp()
    try:
        if ext == ".docx":
            heads, how = headings_from_docx(src)
            pdf = to_pdf(src, tmp)
        elif ext == ".pdf":
            pdf = src
            heads, how = headings_from_pdf(src)
        else:
            sys.exit("الصيغة غير مدعومة: استخدم .docx أو .pdf")
        heads = clean_headings([(l, t) for l, t in heads if l <= a.max_level])
        if not heads:
            sys.exit("ما لقيتش عناوين. استخدم أنماط Heading في Word أو عناوين تبدأ بـ (الفصل/المبحث/المطلب) أو ترقيم 1.1")
        pages, missing = find_pages(heads, pdf)
        rows = [(l, n, t, p) for (l, n, t), p in zip(number(heads), pages)]
        out_docx = os.path.join(a.outdir, base + "_toc.docx")
        out_md = os.path.join(a.outdir, base + "_toc.md")
        build_toc_docx(rows, out_docx, font=a.font, arabic_digits=a.arabic_digits)
        open(out_md, "w", encoding="utf-8").write(build_markdown(rows))
        print(f"طريقة الاكتشاف: {how} | عناوين: {len(rows)} | بدون رقم صفحة: {missing}")
        print(out_docx); print(out_md)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
