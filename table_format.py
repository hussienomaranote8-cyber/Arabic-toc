#!/usr/bin/env python3
"""تنسيق موحد لكل الجداول في ملف Word. يكتب نسخة جديدة ولا يلمس الأصل.

الاستخدام:
    python table_format.py thesis.docx -o thesis_tables.docx
أو من الكود:
    from table_format import format_tables; format_tables(doc)
النص جوه الخلايا لا يتغير: بس الخط والمقاس والحدود والتظليل والاتجاه.
"""
import argparse, copy
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
               "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]
TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
              "textDirection", "tcFitText", "vAlign", "hideMark"]
PPR_BEFORE_BIDI = ["adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
                   "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap",
                   "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]
RPR_AFTER_RTL = ["cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]
TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight",
              "tblHeader", "tblCellSpacing", "jc", "hidden"]


def _w(tag, **attrs):
    e = OxmlElement("w:" + tag)
    for k, v in attrs.items(): e.set(qn("w:" + k), str(v))
    return e


def _put(parent, child, order):
    """يحط child في مكانه الصحيح حسب ترتيب مخطط OOXML، ويشيل النسخة القديمة."""
    name = child.tag.split("}")[1]
    for old in parent.findall(child.tag): parent.remove(old)
    later = set(order[order.index(name) + 1:])
    for i, el in enumerate(list(parent)):
        if el.tag.split("}")[1] in later:
            parent.insert(i, child); return
    parent.append(child)


def _fmt_run(r, font, pt, bold, color):
    rpr = r._r.get_or_add_rPr()
    for t in ("highlight", "shd", "color", "rFonts", "sz", "szCs", "b", "bCs", "rtl", "i", "iCs", "u"):
        for e in rpr.findall(qn("w:" + t)): rpr.remove(e)
    r.font.name = font
    rf = rpr.find(qn("w:rFonts"))
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"): rf.set(qn(a), font)
    r.font.size = Pt(pt)
    szcs = _w("szCs", val=int(pt * 2))
    sz = rpr.find(qn("w:sz")); sz.addnext(szcs)
    if bold:
        r.font.bold = True
        b = rpr.find(qn("w:b")); b.addnext(_w("bCs"))
    if color: r.font.color.rgb = RGBColor.from_string(color)
    # rtl: قبل العناصر اللي ترتيبها بعده
    rtl = _w("rtl")
    later = set(RPR_AFTER_RTL)
    for i, el in enumerate(list(rpr)):
        if el.tag.split("}")[1] in later:
            rpr.insert(i, rtl); break
    else:
        rpr.append(rtl)


def _fmt_par(p, align):
    ppr = p._p.get_or_add_pPr()
    for e in ppr.findall(qn("w:bidi")): ppr.remove(e)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.first_line_indent = None
    p.paragraph_format.left_indent = None
    p.paragraph_format.right_indent = None
    p.alignment = align  # في فقرة bidi: LEFT = بداية السطر (اليمين)
    bidi = _w("bidi")
    later = set(PPR_BEFORE_BIDI)
    for i, el in enumerate(list(ppr)):
        if el.tag.split("}")[1] in later:
            ppr.insert(i, bidi); break
    else:
        ppr.append(bidi)


def format_table(tbl, font="Arial", pt=12, header_fill="1F3864", header_color="FFFFFF",
                 border_color="595959", header_rows=1):
    t = tbl._tbl
    pr = t.tblPr
    _put(pr, _w("bidiVisual"), TBLPR_ORDER)
    _put(pr, _w("tblW", w=5000, type="pct"), TBLPR_ORDER)
    _put(pr, _w("tblInd", w=0, type="dxa"), TBLPR_ORDER)
    bd = _w("tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        bd.append(_w(side, val="single", sz=6, space=0, color=border_color))
    _put(pr, bd, TBLPR_ORDER)
    _put(pr, _w("tblLayout", type="autofit"), TBLPR_ORDER)
    mar = _w("tblCellMar")
    for side, v in (("top", 60), ("left", 100), ("bottom", 60), ("right", 100)):
        mar.append(_w(side, w=v, type="dxa"))
    _put(pr, mar, TBLPR_ORDER)
    for ri, row in enumerate(tbl.rows):
        is_head = ri < header_rows
        trpr = row._tr.get_or_add_trPr()
        _put(trpr, _w("cantSplit"), TRPR_ORDER)
        if is_head: _put(trpr, _w("tblHeader"), TRPR_ORDER)
        for tc in row._tr.findall(qn("w:tc")):
            tcpr = tc.get_or_add_tcPr()
            for e in tcpr.findall(qn("w:tcBorders")): tcpr.remove(e)
            _put(tcpr, _w("shd", val="clear", color="auto", fill=header_fill if is_head else "FFFFFF"), TCPR_ORDER)
            _put(tcpr, _w("vAlign", val="center"), TCPR_ORDER)
        for cell in row.cells:
            for p in cell.paragraphs:
                _fmt_par(p, WD_ALIGN_PARAGRAPH.CENTER if is_head else WD_ALIGN_PARAGRAPH.LEFT)
                for r in p.runs:
                    _fmt_run(r, font, pt, is_head, header_color if is_head else None)


def format_tables(document, **kw):
    n = 0
    for t in document.tables:
        format_table(t, **kw); n += 1
    return n


def main():
    ap = argparse.ArgumentParser(description="تنسيق موحد لجداول ملف Word عربي")
    ap.add_argument("input"); ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--font", default="Arial"); ap.add_argument("--pt", type=float, default=12)
    ap.add_argument("--header-fill", default="1F3864"); ap.add_argument("--header-rows", type=int, default=1)
    a = ap.parse_args()
    d = docx.Document(a.input)
    n = format_tables(d, font=a.font, pt=a.pt, header_fill=a.header_fill, header_rows=a.header_rows)
    d.save(a.output)
    print(f"اتنسق {n} جدول -> {a.output}")


if __name__ == "__main__":
    main()
