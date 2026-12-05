/* arabic-toc (browser): تنسيق ملف Word — Arial 14 للنص، Arial 16 للعناوين (كحلي غامق ومسطّر)، تباعد 1.25، واتجاه RTL صريح.
   بيشتغل جوه المتصفح بالكامل. الملف الأصلي ما بيتغيّرش؛ بيتكتب ملف جديد.
   نفس قواعد docx_format.py: بنظبط الأنماط (Normal + العناوين) وبنشيل التنسيق
   المباشر اللي بيمنع الوراثة، من غير ما نلمس النص أو البنية. */
(function (root) {
  "use strict";

  var W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  var M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

  var RPR_ORDER = ["rStyle","rFonts","b","bCs","i","iCs","caps","smallCaps","strike","dstrike",
    "outline","shadow","emboss","imprint","noProof","snapToGrid","vanish","webHidden","color",
    "spacing","w","kern","position","sz","szCs","highlight","u","effect","bdr","shd","fitText",
    "vertAlign","rtl","cs","em","lang","eastAsianLayout","specVanish","oMath"];
  var PPR_ORDER = ["pStyle","keepNext","keepLines","pageBreakBefore","framePr","widowControl","numPr",
    "suppressLineNumbers","pBdr","shd","tabs","suppressAutoHyphens","kinsoku","wordWrap","overflowPunct",
    "topLinePunct","autoSpaceDE","autoSpaceDN","bidi","adjustRightInd","snapToGrid","spacing","ind",
    "contextualSpacing","mirrorIndents","suppressOverlap","jc","textDirection","textAlignment",
    "textboxTightWrap","outlineLvl","divId","cnfStyle","rPr","sectPr","pPrChange"];
  var STYLE_ORDER = ["name","aliases","basedOn","next","link","autoRedefine","hidden","uiPriority",
    "semiHidden","unhideWhenUsed","qFormat","locked","personal","personalCompose","personalReply",
    "rsid","pPr","rPr","tblPr","trPr","tcPr","tblStylePr"];

  var HEAD_ID = /^Heading[1-9]$/i;
  var HEAD_NAME = /^(?:heading|\u0639\u0646\u0648\u0627\u0646)\s*[1-9]$/i;
  var NOTE_STYLES = { FootnoteText: 1, EndnoteText: 1 };
  var SYMBOL_FONTS = { "cambria math":1, "symbol":1, "wingdings":1, "wingdings 2":1, "wingdings 3":1,
    "webdings":1, "ms gothic":1, "ms mincho":1, "segoe ui symbol":1, "segoe ui emoji":1,
    "arial unicode ms":1 };
  var BODY_SIZES = { "24": 1 };  /* 12pt = التنسيق المباشر اللي بيتكرر على النص العادي */
  var CONTENT_PART = /^word\/(document|footnotes|endnotes|header\d*|footer\d*|comments)\.xml$/;

  function wget(parent, name) {
    for (var c = parent.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1 && c.namespaceURI === W && c.localName === name) return c;
    }
    return null;
  }
  function wpath(parent, path) {
    var el = parent;
    var parts = path.split("/");
    for (var i = 0; i < parts.length && el; i++) el = wget(el, parts[i]);
    return el;
  }
  function wattr(el, name) {
    if (!el) return null;
    var v = el.getAttributeNS(W, name);
    return v !== null ? v : el.getAttribute("w:" + name);
  }
  function wset(el, name, value) { el.setAttributeNS(W, "w:" + name, String(value)); }
  function makeEl(doc, name) { return doc.createElementNS(W, "w:" + name); }

  function insertOrdered(parent, child, order) {
    var idx = order.indexOf(child.localName);
    if (idx < 0) idx = order.length;
    for (var c = parent.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      var ei = order.indexOf(c.localName);
      if (ei < 0) ei = order.length;
      if (ei > idx) { parent.insertBefore(child, c); return child; }
    }
    parent.appendChild(child);
    return child;
  }
  function setChild(doc, parent, name, attrs, order) {
    var old = wget(parent, name);
    if (old) parent.removeChild(old);
    var el = makeEl(doc, name);
    for (var k in attrs) if (Object.prototype.hasOwnProperty.call(attrs, k)) wset(el, k, attrs[k]);
    return insertOrdered(parent, el, order);
  }
  function setFont(doc, rpr, font) {
    var old = wget(rpr, "rFonts");
    if (old) rpr.removeChild(old);
    var el = makeEl(doc, "rFonts");
    ["ascii", "hAnsi", "cs", "eastAsia"].forEach(function (a) { wset(el, a, font); });
    insertOrdered(rpr, el, RPR_ORDER);
  }
  function setRtl(doc, rpr, ppr) {
    if (rpr && !wget(rpr, "rtl")) insertOrdered(rpr, makeEl(doc, "rtl"), RPR_ORDER);
    if (ppr && !wget(ppr, "bidi")) insertOrdered(ppr, makeEl(doc, "bidi"), PPR_ORDER);
  }
  function setHeadingLook(doc, rpr, color) {
    setChild(doc, rpr, "color", { val: color }, RPR_ORDER);
    setChild(doc, rpr, "u", { val: "single" }, RPR_ORDER);
  }
  function setSize(doc, rpr, half) {
    setChild(doc, rpr, "sz", { val: half }, RPR_ORDER);
    setChild(doc, rpr, "szCs", { val: half }, RPR_ORDER);
  }

  function parseXml(text) {
    var doc = new DOMParser().parseFromString(text, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw new Error("الملف فيه XML مش سليم");
    return doc;
  }

  function rootTag(xml) {
    var i = xml.indexOf("?>");
    var start = xml.indexOf("<", i >= 0 ? i + 2 : 0);
    var end = xml.indexOf(">", start);
    return { start: start, end: end, text: xml.slice(start, end + 1) };
  }
  /* المتصفح ساعات بيشيل تعريفات xmlns اللي مش مستخدمة، وmc:Ignorable بيعتمد عليها.
     بنرجّع تعريفات الجذر الأصلية زي ما هي عشان Word ما يشتكيش. */
  function mergeRootNs(original, out) {
    var oTag = rootTag(original).text;
    var n = rootTag(out);
    var decls = oTag.match(/xmlns(?::[\w.-]+)?="[^"]*"/g) || [];
    var tag = n.text;
    for (var i = 0; i < decls.length; i++) {
      var name = decls[i].split("=")[0];
      if (tag.indexOf(name + "=") === -1) {
        var close = tag.slice(-2) === "/>" ? "/>" : ">";
        tag = tag.slice(0, tag.length - close.length) + " " + decls[i] + close;
      }
    }
    return out.slice(0, n.start) + tag + out.slice(n.end + 1);
  }
  function serialize(doc, original) {
    var xml = new XMLSerializer().serializeToString(doc);
    /* Chrome بيحط تعريف <?xml ?> بنفسه؛ لو سيبناه هيتكرر مع اللي بنضيفه تحت وWord يرفض الملف */
    xml = xml.replace(/^\s*<\?xml[^>]*\?>\s*/, "");
    xml = mergeRootNs(original, xml);
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + xml;
  }

  function styleMap(doc) {
    var map = {};
    var styles = doc.getElementsByTagNameNS(W, "style");
    for (var i = 0; i < styles.length; i++) {
      var st = styles[i];
      var sid = wattr(st, "styleId");
      var nameEl = wget(st, "name");
      var basedEl = wget(st, "basedOn");
      var ol = wpath(st, "pPr/outlineLvl");
      map[sid] = {
        name: nameEl ? (wattr(nameEl, "val") || "") : "",
        based: basedEl ? wattr(basedEl, "val") : null,
        outline: ol ? parseInt(wattr(ol, "val"), 10) : null
      };
    }
    return map;
  }
  function resolveOutline(sid, map, depth) {
    depth = depth || 0;
    if (!sid || !map[sid] || depth > 10) return null;
    if (map[sid].outline !== null && !isNaN(map[sid].outline)) return map[sid].outline;
    return map[sid].based ? resolveOutline(map[sid].based, map, depth + 1) : null;
  }
  function isHeadingStyle(sid, map) {
    if (!sid) return false;
    if (HEAD_ID.test(sid)) return true;
    if (map[sid] && HEAD_NAME.test(map[sid].name)) return true;
    var ol = resolveOutline(sid, map);
    return ol !== null && ol < 9;
  }
  function paraKind(p, map) {
    var ps = wpath(p, "pPr/pStyle");
    var sid = ps ? wattr(ps, "val") : null;
    if (sid && NOTE_STYLES[sid]) return "note";
    if (isHeadingStyle(sid, map)) return "heading";
    var ol = wpath(p, "pPr/outlineLvl");
    if (ol && parseInt(wattr(ol, "val"), 10) < 9) return "heading";
    return "body";
  }

  function hasDescendant(node, ns, name) {
    for (var c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      if (c.namespaceURI === ns && c.localName === name) return true;
      if (hasDescendant(c, ns, name)) return true;
    }
    return false;
  }

  function runProtected(r) {
    if (hasDescendant(r, M, "oMath") || hasDescendant(r, M, "oMathPara")) return true;
    if (hasDescendant(r, W, "sym")) return true;
    for (var a = r.parentNode; a && a.nodeType === 1; a = a.parentNode) {
      if (a.namespaceURI === W && (a.localName === "drawing" || a.localName === "pict" || a.localName === "object")) return true;
      if (a.namespaceURI === M && (a.localName === "oMath" || a.localName === "oMathPara")) return true;
    }
    var rpr = wget(r, "rPr");
    var rf = rpr ? wget(rpr, "rFonts") : null;
    if (rf) {
      var names = ["ascii", "hAnsi", "cs", "eastAsia"].map(function (a) {
        return (wattr(rf, a) || "").trim().toLowerCase();
      });
      for (var i = 0; i < names.length; i++) if (SYMBOL_FONTS[names[i]]) return true;
    }
    return false;
  }

  function clearLineSpacing(p) {
    var ppr = wget(p, "pPr");
    if (!ppr) return false;
    var sp = wget(ppr, "spacing");
    if (!sp) return false;
    var touched = false;
    ["line", "lineRule"].forEach(function (a) {
      if (wattr(sp, a) !== null) { sp.removeAttributeNS(W, a); sp.removeAttribute("w:" + a); touched = true; }
    });
    if (touched && !sp.attributes.length) ppr.removeChild(sp);
    return touched;
  }

  function formatPart(doc, map, opts, stats) {
    function processRun(r, kind) {
      var rpr = wget(r, "rPr");
      if (!rpr) return;
      if (runProtected(r)) { stats.protected++; return; }
      var rf = wget(rpr, "rFonts");
      if (rf) { rpr.removeChild(rf); stats.font++; }
      if (kind === "note" || kind === "figure") return;
      var sz = wget(rpr, "sz"), szcs = wget(rpr, "szCs");
      if (kind === "heading") {
        if (sz) { rpr.removeChild(sz); stats.size++; }
        if (szcs) { rpr.removeChild(szcs); stats.size++; }
        ["color", "u"].forEach(function (tag) {
          var el = wget(rpr, tag);
          if (el) { rpr.removeChild(el); stats.look = (stats.look || 0) + 1; }
        });
      } else {
        if (sz && BODY_SIZES[wattr(sz, "val")]) { rpr.removeChild(sz); stats.size++; }
        if (szcs && BODY_SIZES[wattr(szcs, "val")]) { rpr.removeChild(szcs); stats.size++; }
      }
    }

    function walkRuns(node, kind) {
      for (var c = node.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1) continue;
        if (c.namespaceURI === W && c.localName === "r") { processRun(c, kind); continue; }
        if (c.namespaceURI === W && c.localName === "p") { walkP(c); continue; }
        walkRuns(c, kind);
      }
    }

    function walkP(p) {
      var kind = paraKind(p, map);
      if (hasDescendant(p, W, "drawing") || hasDescendant(p, W, "pict")) {
        kind = "figure";  /* فقرة فيها صورة: الكابشن بيلتف حوالينها، فنسيب المقاس والتباعد */
      }
      walkRuns(p, kind);
      if (kind === "body") {
        var inTbl = false;
        for (var a = p.parentNode; a && a.nodeType === 1; a = a.parentNode) {
          if (a.namespaceURI === W && a.localName === "tbl") { inTbl = true; break; }
        }
        if (!inTbl) {
          var jc = wpath(p, "pPr/jc");
          if (jc && wattr(jc, "val") === "left") { wset(jc, "val", "right"); stats.align = (stats.align || 0) + 1; }
        }
      }
      if (kind !== "heading" && kind !== "figure" && clearLineSpacing(p)) stats.spacing++;
    }

    (function walk(node) {
      for (var c = node.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1) continue;
        if (c.namespaceURI === W && c.localName === "p") { walkP(c); continue; }
        walk(c);
      }
    })(doc.documentElement);
  }

  function formatStyles(doc, opts, stats) {
    var bodyHalf = Math.round(opts.bodyPt * 2);
    var headHalf = Math.round(opts.headingPt * 2);
    var line = Math.round(opts.line * 240);

    var defaults = wget(doc.documentElement, "docDefaults");
    if (defaults) {
      var rprDefault = wget(defaults, "rPrDefault");
      if (!rprDefault) { rprDefault = makeEl(doc, "rPrDefault"); defaults.insertBefore(rprDefault, defaults.firstChild); }
      var rpr0 = wget(rprDefault, "rPr");
      if (!rpr0) { rpr0 = makeEl(doc, "rPr"); rprDefault.appendChild(rpr0); }
      setFont(doc, rpr0, opts.font);
      setSize(doc, rpr0, bodyHalf);
    }

    var styles = doc.getElementsByTagNameNS(W, "style");
    for (var i = 0; i < styles.length; i++) {
      var st = styles[i];
      var sid = wattr(st, "styleId") || "";
      var nameEl = wget(st, "name");
      var name = nameEl ? (wattr(nameEl, "val") || "") : "";
      var isHead = HEAD_ID.test(sid) || HEAD_NAME.test(name);
      if (!(sid === "Normal" || isHead || sid === "NoSpacing" || sid === "NormalWeb")) continue;
      var rpr = wget(st, "rPr");
      if (!rpr) { rpr = makeEl(doc, "rPr"); insertOrdered(st, rpr, STYLE_ORDER); }
      setFont(doc, rpr, opts.font);
      if (sid === "Normal") {
        setSize(doc, rpr, bodyHalf);
        var ppr = wget(st, "pPr");
        if (!ppr) { ppr = makeEl(doc, "pPr"); insertOrdered(st, ppr, STYLE_ORDER); }
        setChild(doc, ppr, "spacing", { line: line, lineRule: "auto" }, PPR_ORDER);
        setRtl(doc, rpr, ppr);
        stats.normalStyle++;
      } else if (isHead) {
        setSize(doc, rpr, headHalf);
        setHeadingLook(doc, rpr, opts.headingColor);
        var pprH0 = wget(st, "pPr");
        if (!pprH0) { pprH0 = makeEl(doc, "pPr"); insertOrdered(st, pprH0, STYLE_ORDER); }
        setRtl(doc, rpr, pprH0);
        var pprH = wget(st, "pPr");
        var spH = pprH ? wget(pprH, "spacing") : null;
        if (spH) { wset(spH, "line", line); wset(spH, "lineRule", "auto"); }
        stats.headingStyle++;
      }
    }
  }

  async function formatDocxBytes(bytes, opts) {
    var zip = await JSZip.loadAsync(bytes);
    if (!zip.file("word/styles.xml")) throw new Error("الملف مش .docx سليم: مفيش word/styles.xml");
    var stats = { font: 0, size: 0, spacing: 0, look: 0, align: 0, protected: 0, normalStyle: 0, headingStyle: 0 };

    var stylesText = await zip.file("word/styles.xml").async("string");
    var stylesDoc = parseXml(stylesText);
    var map = styleMap(stylesDoc);
    formatStyles(stylesDoc, opts, stats);

    var out = new JSZip();
    var names = Object.keys(zip.files);
    for (var i = 0; i < names.length; i++) {
      var name = names[i];
      var entry = zip.files[name];
      if (entry.dir) { out.folder(name); continue; }
      if (name === "word/styles.xml") {
        out.file(name, serialize(stylesDoc, stylesText));
      } else if (CONTENT_PART.test(name)) {
        var text = await entry.async("string");
        var doc = parseXml(text);
        formatPart(doc, map, opts, stats);
        var newText = serialize(doc, text);
        out.file(name, newText === text ? text : newText);
      } else {
        out.file(name, await entry.async("uint8array"));
      }
    }
    var packed = await out.generateAsync({
      type: "uint8array",
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    });
    return { bytes: packed, stats: stats };
  }


  root.DOCXFMT = { formatDocxBytes: formatDocxBytes,
    util: { wget: wget, wattr: wattr, wset: wset, makeEl: makeEl, insertOrdered: insertOrdered, setChild: setChild,
            parseXml: parseXml, serialize: serialize, runProtected: runProtected, RPR_ORDER: RPR_ORDER,
            PPR_ORDER: PPR_ORDER, CONTENT_PART: CONTENT_PART } };
})(window);
