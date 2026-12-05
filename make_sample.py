"""يولّد ملفين تجريبيين: sample_styles.docx (بأنماط Heading) و sample_plain.docx (بدون أنماط)."""
import docx
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

FILLER = ("يتناول هذا القسم الإطار النظري للدراسة ويستعرض أهم الأدبيات السابقة ذات الصلة بالموضوع، "
          "ثم يناقش الفروق المنهجية بينها ويحدد الفجوة البحثية التي تسعى الدراسة إلى سدّها. "
          "وقد اعتمد الباحث على المنهج الوصفي التحليلي مع الاستعانة بأدوات إحصائية مناسبة لطبيعة البيانات. ")
CH = [("الفصل الأول: مقدمة الدراسة", [("مشكلة الدراسة", []), ("أهداف الدراسة", []), ("حدود الدراسة", [])]),
      ("الفصل الثاني: الإطار النظري", [("المبحث الأول: مفهوم التحول الرقمي", [("المطلب الأول: النشأة", []), ("المطلب الثاني: الأبعاد", [])]),
                                       ("المبحث الثاني: الدراسات السابقة", [])]),
      ("الفصل الثالث: منهجية البحث", [("مجتمع الدراسة وعينتها", []), ("أدوات جمع البيانات", [])]),
      ("الفصل الرابع: النتائج والتوصيات", [("عرض النتائج", []), ("التوصيات", [])])]

def para(d, text, style=None, bold=False, size=None):
    p = d.add_paragraph(style=style)
    p._p.get_or_add_pPr().append(OxmlElement("w:bidi"))
    r = p.add_run(text); r.bold = bold
    r._r.get_or_add_rPr().append(OxmlElement("w:rtl"))
    if size: r.font.size = Pt(size)
    return p

def build(path, styled):
    d = docx.Document()
    st = d.styles["Normal"]; st.font.name = "Noto Naskh Arabic"; st.font.size = Pt(13)
    rf = st.element.get_or_add_rPr().find(qn("w:rFonts"))
    rf.set(qn("w:cs"), "Noto Naskh Arabic")
    for n in ("Heading 1", "Heading 2", "Heading 3"):
        h = d.styles[n]; h.font.name = "Noto Naskh Arabic"
        e = h.element.get_or_add_rPr().find(qn("w:rFonts"))
        for a in ("w:ascii", "w:hAnsi", "w:cs"): e.set(qn(a), "Noto Naskh Arabic")
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if e.get(qn(a)) is not None: del e.attrib[qn(a)]
    para(d, "دراسة تجريبية عن التحول الرقمي", bold=True, size=26)
    para(d, "رسالة ماجستير - نموذج لاختبار أداة الفهرس")
    d.add_page_break()
    def h(text, lvl):
        if styled: para(d, text, style=f"Heading {lvl}")
        else: para(d, text, bold=True, size=16 - 2 * lvl)
    for i, (c, subs) in enumerate(CH):
        h(c, 1)
        for _ in range(3): para(d, FILLER * 3)
        for s, subsubs in subs:
            h(s, 2)
            for _ in range(3): para(d, FILLER * 3)
            for ss, _x in subsubs:
                h(ss, 3)
                for _ in range(2): para(d, FILLER * 3)
        # الفصل الثاني يبدأ بصفحة جديدة
        if i < len(CH) - 1: d.add_page_break()
    d.save(path)

build("samples/sample_styles.docx", True)
build("samples/sample_plain.docx", False)
