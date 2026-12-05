#!/usr/bin/env python3
"""أدوات تنظيف وتنسيق لملف Word عربي. الأصل لا يتغير، بيتكتب ملف جديد.

    python docx_polish.py thesis.docx -o thesis_out.docx --tables --strip-tashkeel

--tables          تنسيق موحد لكل الجداول (انظر table_format.py)
--strip-tashkeel  يشيل التشكيل (فتحة، ضمة، كسرة، تنوين، شدة، سكون، ألف خنجرية) من كل النص
                  (المتن، الجداول، الهوامش السفلية، الرؤوس والتذييلات). التطويل (ـ) والحروف ما بيتغيروا.
                  تنبيه: لو فيه آيات قرآنية مشكّلة هتفقد تشكيلها.
"""
import argparse, os, re, shutil, tempfile, zipfile

# فتحتان/ضمتان/كسرتان (064B-064D)، فتحة، ضمة، كسرة، شدة، سكون (064E-0652)، ألف خنجرية (0670)
TASHKEEL = re.compile("[\u064B-\u0652\u0670]")
WT = re.compile(r"(<w:t(?:\s[^>]*)?>)([^<]*)(</w:t>)")
XML_PARTS = re.compile(r"^word/(document|footnotes|endnotes|header\d*|footer\d*|comments)\.xml$")


def strip_tashkeel_docx(src, dst):
    """يكتب نسخة من src في dst بدون تشكيل. يرجّع عدد علامات التشكيل اللي اتشالت."""
    removed = 0
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if XML_PARTS.match(item.filename):
                text = data.decode("utf-8")
                def sub(m):
                    nonlocal removed
                    new, n = TASHKEEL.subn("", m.group(2)); removed += n
                    return m.group(1) + new + m.group(3)
                data = WT.sub(sub, text).encode("utf-8")
            zout.writestr(item, data)
    return removed


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input"); ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--tables", action="store_true")
    ap.add_argument("--strip-tashkeel", action="store_true")
    ap.add_argument("--table-font", default="Arial"); ap.add_argument("--table-pt", type=float, default=12)
    a = ap.parse_args()
    cur = os.path.abspath(a.input); tmp = tempfile.mkdtemp()
    try:
        if a.tables:
            import docx
            from table_format import format_tables
            d = docx.Document(cur)
            n = format_tables(d, font=a.table_font, pt=a.table_pt)
            cur = os.path.join(tmp, "t.docx"); d.save(cur)
            print(f"جداول اتنسقت: {n}")
        if a.strip_tashkeel:
            out2 = os.path.join(tmp, "s.docx")
            print(f"علامات تشكيل اتشالت: {strip_tashkeel_docx(cur, out2)}"); cur = out2
        shutil.copy(cur, a.output)
        print(a.output)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
