/* arabic-toc (browser): توحيد شكل الجداول وشيل التشكيل. نفس منطق table_format.py وdocx_polish.py.
   بيشتغل جوه المتصفح بالكامل، والملف الأصلي ما بيتغيّرش. النص جوه الخلايا ما بيتغيّرش
   (غير التشكيل لو اخترت شيله). */
(function (root) {
  "use strict";
  var U = root.DOCXFMT.util;
  var W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  var TBLPR = ["tblStyle","tblpPr","tblOverlap","bidiVisual","tblStyleRowBandSize","tblStyleColBandSize","tblW","jc",
    "tblCellSpacing","tblInd","tblBorders","shd","tblLayout","tblCellMar","tblLook"];
  var TCPR = ["cnfStyle","tcW","gridSpan","hMerge","vMerge","tcBorders","shd","noWrap","tcMar","textDirection",
    "tcFitText","vAlign","hideMark"];
  var TRPR = ["cnfStyle","divId","gridBefore","gridAfter","wBefore","wAfter","cantSplit","trHeight","tblHeader",
    "tblCellSpacing","jc","hidden"];
  var TASHKEEL = /[\u064B-\u0652\u0670]/g;

  function kids(node, name) {
    var out = [];
    for (var c = node.firstChild; c; c = c.nextSibling)
      if (c.nodeType === 1 && c.namespaceURI === W && c.localName === name) out.push(c);
    return out;
  }
  function firstChildEl(node) { for (var c = node.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) return c; return null; }
  function ensure(doc, parent, name, order, first) {
    var el = U.wget(parent, name);
    if (el) return el;
    el = U.makeEl(doc, name);
    if (first) parent.insertBefore(el, parent.firstChild); else parent.appendChild(el);
    return el;
  }
  function removeAll(parent, names) {
    names.forEach(function (n) { kids(parent, n).forEach(function (e) { parent.removeChild(e); }); });
  }

  function fmtRun(doc, r, o, head) {
    if (U.runProtected(r)) return;
    var rpr = U.wget(r, "rPr");
    if (!rpr) { rpr = U.makeEl(doc, "rPr"); r.insertBefore(rpr, r.firstChild); }
    removeAll(rpr, ["highlight", "shd", "color", "rFonts", "sz", "szCs", "b", "bCs", "rtl", "i", "iCs", "u"]);
    var rf = U.makeEl(doc, "rFonts");
    ["ascii", "hAnsi", "cs", "eastAsia"].forEach(function (a) { U.wset(rf, a, o.font); });
    U.insertOrdered(rpr, rf, U.RPR_ORDER);
    if (head) {
      U.setChild(doc, rpr, "b", {}, U.RPR_ORDER);
      U.setChild(doc, rpr, "bCs", {}, U.RPR_ORDER);
      U.setChild(doc, rpr, "color", { val: o.headerColor }, U.RPR_ORDER);
    }
    var half = Math.round(o.pt * 2);
    U.setChild(doc, rpr, "sz", { val: half }, U.RPR_ORDER);
    U.setChild(doc, rpr, "szCs", { val: half }, U.RPR_ORDER);
    U.setChild(doc, rpr, "rtl", {}, U.RPR_ORDER);
  }

  function fmtPara(doc, p, o, head) {
    var ppr = U.wget(p, "pPr");
    if (!ppr) { ppr = U.makeEl(doc, "pPr"); p.insertBefore(ppr, p.firstChild); }
    removeAll(ppr, ["bidi", "ind"]);
    U.setChild(doc, ppr, "bidi", {}, U.PPR_ORDER);
    U.setChild(doc, ppr, "spacing", { before: 0, after: 0, line: 240, lineRule: "auto" }, U.PPR_ORDER);
    /* في فقرة bidi: left = بداية السطر (اليمين) */
    U.setChild(doc, ppr, "jc", { val: head ? "center" : "left" }, U.PPR_ORDER);
    var runs = p.getElementsByTagNameNS(W, "r");
    for (var i = 0; i < runs.length; i++) fmtRun(doc, runs[i], o, head);
  }

  function fmtTable(doc, tbl, o) {
    var pr = U.wget(tbl, "tblPr");
    if (!pr) { pr = U.makeEl(doc, "tblPr"); tbl.insertBefore(pr, tbl.firstChild); }
    U.setChild(doc, pr, "bidiVisual", {}, TBLPR);
    U.setChild(doc, pr, "tblW", { w: 5000, type: "pct" }, TBLPR);
    U.setChild(doc, pr, "tblInd", { w: 0, type: "dxa" }, TBLPR);
    var old = U.wget(pr, "tblBorders"); if (old) pr.removeChild(old);
    var bd = U.makeEl(doc, "tblBorders");
    ["top", "left", "bottom", "right", "insideH", "insideV"].forEach(function (s) {
      var e = U.makeEl(doc, s);
      U.wset(e, "val", "single"); U.wset(e, "sz", 6); U.wset(e, "space", 0); U.wset(e, "color", o.borderColor);
      bd.appendChild(e);
    });
    U.insertOrdered(pr, bd, TBLPR);
    U.setChild(doc, pr, "tblLayout", { type: "autofit" }, TBLPR);
    var oldm = U.wget(pr, "tblCellMar"); if (oldm) pr.removeChild(oldm);
    var mar = U.makeEl(doc, "tblCellMar");
    [["top", 60], ["left", 100], ["bottom", 60], ["right", 100]].forEach(function (a) {
      var e = U.makeEl(doc, a[0]); U.wset(e, "w", a[1]); U.wset(e, "type", "dxa"); mar.appendChild(e);
    });
    U.insertOrdered(pr, mar, TBLPR);

    kids(tbl, "tr").forEach(function (tr, ri) {
      var head = ri < 1;
      var trpr = U.wget(tr, "trPr");
      if (!trpr) {
        trpr = U.makeEl(doc, "trPr");
        var ex = U.wget(tr, "tblPrEx");
        if (ex) tr.insertBefore(trpr, ex.nextSibling); else tr.insertBefore(trpr, tr.firstChild);
      }
      U.setChild(doc, trpr, "cantSplit", {}, TRPR);
      if (head) U.setChild(doc, trpr, "tblHeader", {}, TRPR);
      kids(tr, "tc").forEach(function (tc) {
        var tcpr = U.wget(tc, "tcPr");
        if (!tcpr) { tcpr = U.makeEl(doc, "tcPr"); tc.insertBefore(tcpr, tc.firstChild); }
        removeAll(tcpr, ["tcBorders"]);
        U.setChild(doc, tcpr, "shd", { val: "clear", color: "auto", fill: head ? o.headerFill : "FFFFFF" }, TCPR);
        U.setChild(doc, tcpr, "vAlign", { val: "center" }, TCPR);
        kids(tc, "p").forEach(function (p) { fmtPara(doc, p, o, head); });
      });
    });
  }

  async function polishDocxBytes(bytes, opts) {
    var o = {
      tables: !!opts.tables, tashkeel: !!opts.tashkeel,
      font: opts.font || "Arial", pt: opts.pt || 12,
      headerFill: opts.headerFill || "1F3864", headerColor: opts.headerColor || "FFFFFF",
      borderColor: opts.borderColor || "595959"
    };
    var zip = await JSZip.loadAsync(bytes);
    if (!zip.file("word/document.xml")) throw new Error("الملف مش .docx سليم");
    var stats = { tables: 0, tashkeel: 0 };
    var out = new JSZip();
    var names = Object.keys(zip.files);
    for (var i = 0; i < names.length; i++) {
      var name = names[i], entry = zip.files[name];
      if (entry.dir) { out.folder(name); continue; }
      if (U.CONTENT_PART.test(name)) {
        var text = await entry.async("string");
        var changed = false;
        if (o.tables && name === "word/document.xml") {
          var doc = U.parseXml(text);
          var tbls = doc.getElementsByTagNameNS(W, "tbl");
          for (var t = 0; t < tbls.length; t++) { fmtTable(doc, tbls[t], o); stats.tables++; }
          if (tbls.length) { text = U.serialize(doc, text); changed = true; }
        }
        if (o.tashkeel) {
          text = text.replace(/(<w:t(?:\s[^>]*)?>)([^<]*)(<\/w:t>)/g, function (m, a, b, c) {
            var n = b.replace(TASHKEEL, "");
            if (n.length !== b.length) { stats.tashkeel += b.length - n.length; changed = true; }
            return a + n + c;
          });
        }
        out.file(name, text);
      } else {
        out.file(name, await entry.async("uint8array"));
      }
    }
    var packed = await out.generateAsync({
      type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 },
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    });
    return { bytes: packed, stats: stats };
  }

  root.DOCXPOLISH = { polishDocxBytes: polishDocxBytes, stripTashkeel: function (s) { return s.replace(TASHKEEL, ""); } };
})(window);
