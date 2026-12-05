#!/usr/bin/env python3
"""docx_format — توحيد الخط والتباعد في ملف Word من غير تغيير النص أو البنية.

الافتراضي: النص Arial 14، العناوين Arial 16، تباعد الأسطر 1.25.
بيشتغل على نسخة جديدة دايمًا؛ الملف الأصلي ما يتفتحش للكتابة أبدًا.

الطريقة: بنعدّل styles.xml (Normal + أنماط العناوين + docDefaults) وبنشيل
التنسيق المباشر اللي بيمنع الوراثة (خط/مقاس متحدد على الـ run نفسه، وتباعد
الأسطر المتحدد على الفقرة). كل حاجة تانية في الـ docx بتتنقل بايت-بايت زي ما هي.
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
import tempfile
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def w(tag):
    return "{%s}%s" % (W, tag)


def m(tag):
    return "{%s}%s" % (M, tag)


CONTENT_PART = re.compile(r"^word/(document|footnotes|endnotes|header\d*|footer\d*|comments)\.xml$")
HEAD_STYLE_ID = re.compile(r"^Heading[1-9]$", re.I)
HEAD_STYLE_NAME = re.compile(r"^(?:heading|عنوان)\s*([1-9])$", re.I)
NOTE_STYLES = {"FootnoteText", "EndnoteText"}
# خطوط رموز/معادلات: مش بنلمسها عشان المعادلات والرموز ما تبوظش
SYMBOL_FONTS = {
    "cambria math", "symbol", "wingdings", "wingdings 2", "wingdings 3",
    "webdings", "ms gothic", "ms mincho", "segoe ui symbol", "segoe ui emoji",
    "arial unicode ms",
}

# ترتيب عناصر rPr و pPr حسب مخطط OOXML — أي إدخال لازم يحترمه عشان Word ما يشتكيش
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
    "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
    "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath",
]
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap",
    "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId",
    "cnfStyle", "rPr", "sectPr", "pPrChange",
]
STYLE_ORDER = [
    "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority",
    "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose",
    "personalReply", "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr",
]

# مقاسات "النص العادي" اللي بنشيلها من الـ runs عشان تورث 14 من Normal.
# المقاسات التانية (كابشن 9pt، هوامش 8pt، عنوان صفحة 36pt...) مقصودة وبتتساب.
BODY_SIZES_TO_CLEAR = {"24"}  # 24 نصف-نقطة = 12pt (كانت متكررة على كل run في الملف ده)


def _insert_ordered(parent, child, order):
    """يحط child في مكانه الصح جوه parent حسب ترتيب المخطط."""
    tag = etree.QName(child).localname
    idx = order.index(tag) if tag in order else len(order)
    for existing in parent:
        etag = etree.QName(existing).localname
        eidx = order.index(etag) if etag in order else len(order)
        if eidx > idx:
            existing.addprevious(child)
            return child
    parent.append(child)
    return child


def _set_child(parent, tag, attrs, order):
    """يضبط عنصر واحد بأتريبيوتس معيّنة (مع حذف القديم) في مكانه الصح."""
    for old in parent.findall(w(tag)):
        parent.remove(old)
    el = etree.SubElement(parent, w(tag)) if False else etree.Element(w(tag))
    for k, v in attrs.items():
        el.set(w(k) if not k.startswith("{") else k, str(v))
    return _insert_ordered(parent, el, order)


def set_rpr_font(rpr, font):
    for old in rpr.findall(w("rFonts")):
        rpr.remove(old)
    el = etree.Element(w("rFonts"))
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        el.set(w(attr), font)
    _insert_ordered(rpr, el, RPR_ORDER)


def set_rpr_rtl(rpr):
    """اتجاه الـ run: RTL صريح في النمط، مش موروث."""
    if rpr.find(w("rtl")) is None:
        _insert_ordered(rpr, etree.Element(w("rtl")), RPR_ORDER)


def set_ppr_rtl(ppr):
    """اتجاه الفقرة RTL صريح في النمط (والفقرة الـ bidi بتتحاذى يمين افتراضيًا).

    مش بنحط jc صريح: في الفقرات اللي عندها ind سالب (زي عناوين الفصول)
    بعض المحرّكات بتقلب معنى right في فقرة bidi وتطلع النص على الشمال.
    """
    if ppr.find(w("bidi")) is None:
        _insert_ordered(ppr, etree.Element(w("bidi")), PPR_ORDER)


def set_rpr_heading_look(rpr, color):
    """العناوين: لون كحلي غامق + تسطير مفرد."""
    _set_child(rpr, "color", {"val": color}, RPR_ORDER)
    _set_child(rpr, "u", {"val": "single"}, RPR_ORDER)


def set_rpr_size(rpr, half_points):
    _set_child(rpr, "sz", {"val": half_points}, RPR_ORDER)
    _set_child(rpr, "szCs", {"val": half_points}, RPR_ORDER)


def get_or_add(parent, tag, order):
    el = parent.find(w(tag))
    if el is None:
        el = etree.Element(w(tag))
        _insert_ordered(parent, el, order)
    return el


def style_map(styles_root):
    info = {}
    for st in styles_root.findall(w("style")):
        sid = st.get(w("styleId"))
        name_el = st.find(w("name"))
        based_el = st.find(w("basedOn"))
        ol = st.find(w("pPr") + "/" + w("outlineLvl"))
        info[sid] = {
            "name": (name_el.get(w("val")) if name_el is not None else "") or "",
            "based": (based_el.get(w("val")) if based_el is not None else None),
            "outline": int(ol.get(w("val"))) if ol is not None else None,
        }
    return info


def resolve_outline(sid, info, depth=0):
    if sid not in info or depth > 10:
        return None
    if info[sid]["outline"] is not None:
        return info[sid]["outline"]
    base = info[sid]["based"]
    return resolve_outline(base, info, depth + 1) if base else None


def is_heading_style(sid, info):
    if not sid:
        return False
    if HEAD_STYLE_ID.match(sid) or HEAD_STYLE_NAME.match(info.get(sid, {}).get("name", "")):
        return True
    ol = resolve_outline(sid, info)
    return ol is not None and ol < 9


def para_kind(p, info):
    ps = p.find(w("pPr") + "/" + w("pStyle"))
    sid = ps.get(w("val")) if ps is not None else None
    if sid in NOTE_STYLES:
        return "note"
    if is_heading_style(sid, info):
        return "heading"
    ol = p.find(w("pPr") + "/" + w("outlineLvl"))
    if ol is not None and int(ol.get(w("val"))) < 9:
        return "heading"
    return "body"


def run_is_protected(r, rpr):
    """runs المعادلات/الرموز/الرسومات: ما نلمسش خطها."""
    if r.find(m("oMath")) is not None or r.find(m("oMathPara")) is not None:
        return True
    if r.find(w("sym")) is not None:
        return True
    for anc in r.iterancestors():
        if anc.tag in (w("drawing"), w("pict"), w("object"), m("oMath"), m("oMathPara")):
            return True
    if rpr is not None:
        rf = rpr.find(w("rFonts"))
        if rf is not None:
            names = {(rf.get(w(a)) or "").strip().lower() for a in ("ascii", "hAnsi", "cs", "eastAsia")}
            if names & SYMBOL_FONTS:
                return True
    return False


def clear_line_spacing(p):
    ppr = p.find(w("pPr"))
    if ppr is None:
        return
    sp = ppr.find(w("spacing"))
    if sp is None:
        return
    for attr in ("line", "lineRule"):
        if sp.get(w(attr)) is not None:
            del sp.attrib[w(attr)]
    if not sp.attrib:
        ppr.remove(sp)


def _serialize(root):
    """نفس شكل إعلان الـ XML اللي Word بيكتبه، عشان الملف يفضل شبه الأصلي."""
    return (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            + etree.tostring(root, encoding="UTF-8"))


def _body(xml_bytes):
    """يشيل إعلان الـ XML عشان نقارن المحتوى بس."""
    i = xml_bytes.find(b"?>")
    return xml_bytes[i + 2:] if xml_bytes.startswith(b"<?xml") else xml_bytes


def format_part(xml_bytes, info, opts, stats):
    root = etree.fromstring(xml_bytes)
    for p in root.iter(w("p")):
        kind = para_kind(p, info)
        # فقرة فيها صورة عايمة (anchor): الكابشن بيلتف حوالين الصورة، فأي تغيير في
        # مقاس الخط أو تباعد السطر بيقطّع الكابشن. بنغيّر الخط بس ونسيب المقاس.
        if p.find(".//" + w("drawing")) is not None or p.find(".//" + w("pict")) is not None:
            kind = "figure"
        for r in p.iter(w("r")):
            rpr = r.find(w("rPr"))
            if rpr is None:
                continue
            if run_is_protected(r, rpr):
                stats["protected"] += 1
                continue
            rf = rpr.find(w("rFonts"))
            if rf is not None:
                rpr.remove(rf)
                stats["font_cleared"] += 1
            if kind in ("note", "figure"):
                continue
            sz = rpr.find(w("sz"))
            szcs = rpr.find(w("szCs"))
            if kind == "heading":
                for el in (sz, szcs):
                    if el is not None:
                        rpr.remove(el)
                        stats["size_cleared"] += 1
                for tag in ("color", "u"):
                    el = rpr.find(w(tag))
                    if el is not None:
                        rpr.remove(el)
                        stats["look_cleared"] += 1
            else:
                if sz is not None and sz.get(w("val")) in BODY_SIZES_TO_CLEAR:
                    rpr.remove(sz)
                    stats["size_cleared"] += 1
                if szcs is not None and szcs.get(w("val")) in BODY_SIZES_TO_CLEAR:
                    rpr.remove(szcs)
                    stats["size_cleared"] += 1
        if kind == "body" and not any(a.tag == w("tbl") for a in p.iterancestors()):
            jc = p.find(w("pPr") + "/" + w("jc"))
            if jc is not None and jc.get(w("val")) == "left":
                jc.set(w("val"), "right")
                stats["align_fixed"] += 1
        if kind not in ("heading", "figure"):
            before = len(etree.tostring(p))
            clear_line_spacing(p)
            if len(etree.tostring(p)) != before:
                stats["spacing_cleared"] += 1
    return _serialize(root)


def format_styles(xml_bytes, opts, stats):
    root = etree.fromstring(xml_bytes)
    body_half = int(round(opts.body_pt * 2))
    head_half = int(round(opts.heading_pt * 2))
    line = int(round(opts.line_spacing * 240))

    # 1) docDefaults: دي اللي بتحدد الخط لأي run مالوش خط صريح
    defaults = root.find(w("docDefaults"))
    if defaults is not None:
        rpr_default = defaults.find(w("rPrDefault"))
        if rpr_default is None:
            rpr_default = etree.SubElement(defaults, w("rPrDefault"))
        rpr = get_or_add(rpr_default, "rPr", ["rPr"])
        set_rpr_font(rpr, opts.font)
        set_rpr_size(rpr, body_half)
        stats["styles_defaults"] += 1

    # 2) الأنماط: Normal + العناوين + أي نمط فيه خط صريح
    for st in root.findall(w("style")):
        sid = st.get(w("styleId"))
        name_el = st.find(w("name"))
        name = (name_el.get(w("val")) if name_el is not None else "") or ""
        is_heading = HEAD_STYLE_ID.match(sid or "") or HEAD_STYLE_NAME.match(name)
        if sid == "Normal" or is_heading or sid in ("NoSpacing", "NormalWeb"):
            rpr = get_or_add(st, "rPr", STYLE_ORDER)
            set_rpr_font(rpr, opts.font)
            set_rpr_rtl(rpr)
            if sid == "Normal":
                set_rpr_size(rpr, body_half)
                ppr = get_or_add(st, "pPr", STYLE_ORDER)
                _set_child(ppr, "spacing", {"line": line, "lineRule": "auto"}, PPR_ORDER)
                set_ppr_rtl(ppr)
                stats["style_normal"] += 1
            elif is_heading:
                set_rpr_size(rpr, head_half)
                set_rpr_heading_look(rpr, opts.heading_color)
                ppr = get_or_add(st, "pPr", STYLE_ORDER)
                set_ppr_rtl(ppr)
                ppr = st.find(w("pPr"))
                if ppr is not None:
                    sp = ppr.find(w("spacing"))
                    if sp is not None:
                        sp.set(w("line"), str(line))
                        sp.set(w("lineRule"), "auto")
                stats["style_heading"] += 1
    return _serialize(root)


def format_docx(src, dst, font="Arial", body_pt=14, heading_pt=16, line_spacing=1.25,
                heading_color="1F3864"):
    """يكتب نسخة منسّقة جديدة في dst. الملف الأصلي ما بيتعدلش."""
    src = os.path.abspath(src)
    dst = os.path.abspath(dst)
    if src == dst:
        raise SystemExit("ممنوع نكتب فوق الملف الأصلي. اختار اسم ملف تاني.")
    opts = argparse.Namespace(font=font, body_pt=body_pt, heading_pt=heading_pt,
                              line_spacing=line_spacing, heading_color=heading_color)
    stats = {k: 0 for k in ("styles_defaults", "style_normal", "style_heading", "font_cleared",
                            "size_cleared", "spacing_cleared", "look_cleared", "align_fixed", "protected")}
    os.makedirs(os.path.dirname(dst) or ".", exist_ok=True)
    tmpdir = tempfile.mkdtemp()
    tmp_dst = os.path.join(tmpdir, os.path.basename(dst))
    try:
        with zipfile.ZipFile(src) as zin:
            names = zin.namelist()
            data = {n: zin.read(n) for n in names}
        if "word/styles.xml" not in data:
            raise SystemExit("الملف مش docx سليم: مفيش word/styles.xml")
        info = style_map(etree.fromstring(data["word/styles.xml"]))
        out = dict(data)
        out["word/styles.xml"] = format_styles(data["word/styles.xml"], opts, stats)
        for name in names:
            if name == "word/styles.xml":
                continue
            if CONTENT_PART.match(name):
                new = format_part(data[name], info, opts, stats)
                # لو الجزء ما اتغيرش فعلاً (زي الهيدر اللي مفيهوش runs) نسيبه بايت-بايت زي ما هو
                if _body(new) != _body(data[name]):
                    out[name] = new
        with zipfile.ZipFile(tmp_dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for name in names:  # نفس الترتيب والأسماء بالظبط
                zout.writestr(name, out[name])
        shutil.move(tmp_dst, dst)
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    return stats


def main():
    ap = argparse.ArgumentParser(description="توحيد خط وتباعد ملف Word (Arial 14 / عناوين 16 / تباعد 1.25)")
    ap.add_argument("input", help="ملف .docx")
    ap.add_argument("-o", "--output", help="مسار الملف الجديد (الافتراضي: <الاسم>_formatted.docx جنب الأصل)")
    ap.add_argument("--font", default="Arial", help="الخط (الافتراضي Arial)")
    ap.add_argument("--body-pt", type=float, default=14, help="مقاس النص (الافتراضي 14)")
    ap.add_argument("--heading-pt", type=float, default=16, help="مقاس العناوين (الافتراضي 16)")
    ap.add_argument("--line-spacing", type=float, default=1.25, help="تباعد الأسطر (الافتراضي 1.25)")
    a = ap.parse_args()
    src = os.path.abspath(a.input)
    if not src.lower().endswith(".docx"):
        sys.exit("الملف لازم يكون .docx")
    dst = a.output or os.path.join(os.path.dirname(src),
                                   os.path.splitext(os.path.basename(src))[0] + "_formatted.docx")
    st = format_docx(src, dst, a.font, a.body_pt, a.heading_pt, a.line_spacing, a.heading_color)
    print(f"خطوط اتشالت من الـ runs: {st['font_cleared']} | مقاسات اتحولت للوراثة: {st['size_cleared']} "
          f"| فقرات اتشال منها تباعد صريح: {st['spacing_cleared']} | ألوان/تسطير اتشال من عناوين: {st['look_cleared']} "
          f"| runs محمية (معادلات/رموز): {st['protected']}")
    print(dst)


if __name__ == "__main__":
    main()
