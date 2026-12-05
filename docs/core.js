/* arabic-toc (browser): port of arabic_toc.py logic. Runs fully client-side. */
(function (root) {
  const AR_DIG = "٠١٢٣٤٥٦٧٨٩";
  const toLatinDigits = s => s.replace(/[٠-٩]/g, d => String(AR_DIG.indexOf(d)));
  const toArDigits = s => s.replace(/[0-9]/g, d => AR_DIG[+d]);
  const CHAPTER = /^\s*(الفصل|الباب)\s+\S+/;
  const SECTION = /^\s*(المبحث)\s+\S+/;
  const SUBSEC = /^\s*(المطلب)\s+\S+/;
  const NUMBERED = /^\s*(\d+(?:\.\d+){0,3})[.)\-–]?\s+\S+/;
  const MAX_HEADING_LEN = 120;

  function norm(s) {
    s = s.normalize("NFKC");
    s = s.replace(/[\u064B-\u065F\u0670\u0640\u200e\u200f\u202a-\u202e]/g, "");
    s = toLatinDigits(s);
    s = s.replace(/[أإآ]/g, "ا").replace(/ى/g, "ي").replace(/ة/g, "ه");
    s = s.replace(/[^\p{L}\p{N}]/gu, "").toLowerCase();
    return s.replace(/ا/g, "").replace(/ل/g, "");
  }
  function tidy(t) {
    t = t.replace(/[\u0640\u200e\u200f\u202a-\u202e]/g, "");
    return t.replace(/\s+/g, " ").trim();
  }
  function patternLevel(text) {
    const t = tidy(text);
    if (!t || t.length > MAX_HEADING_LEN) return null;
    if (CHAPTER.test(t)) return 1;
    if (SECTION.test(t)) return 2;
    if (SUBSEC.test(t)) return 3;
    const m = toLatinDigits(t).match(NUMBERED);
    if (m && !/[؟،:]$/.test(t.trimEnd()) && t.length < 90) return (m[1].match(/\./g) || []).length + 1;
    return null;
  }

  const TOC_TITLE = /^\s*(قائمة المحتويات|المحتويات|الفهرس|فهرس المحتويات|جدول المحتويات)\s*$/;
  const CHAPTER_ONLY = /^\s*(الفصل|الباب)\s+\S+\s*$/;
  function cleanHeadings(hs) {
    const out = [];
    let i = 0;
    while (i < hs.length) {
      const [l, t] = hs[i];
      if (TOC_TITLE.test(t)) { i++; continue; }
      if (l === 1 && CHAPTER_ONLY.test(t) && i + 1 < hs.length && hs[i + 1][0] === 1 && !patternLevel(hs[i + 1][1])) {
        out.push([1, t.trim() + ": " + hs[i + 1][1].trim()]); i += 2; continue;
      }
      out.push([l, t]); i++;
    }
    return out;
  }

  function number(hs) {
    let counters = [], prev = 0;
    const out = [];
    for (let [lvl, text] of hs) {
      lvl = prev ? Math.min(lvl, prev + 1) : 1;
      counters = counters.slice(0, lvl);
      while (counters.length < lvl) counters.push(0);
      counters[lvl - 1]++;
      prev = lvl;
      out.push([lvl, counters.join("."), text]);
    }
    return out;
  }

  const ORD = /^(أولا|ثانيا|ثالثا|رابعا|خامسا|سادسا|سابعا|ثامنا|تاسعا|عاشرا)\s*[:\-–.]\s*/;
  function cleanTitle(text, strip) {
    text = text.replace(/^\s*[\d٠-٩]+(?:\.[\d٠-٩]+)*[.)\-–]?\s+/, "");
    return strip ? text.replace(ORD, "") : text;
  }

  /* ---------- PDF page lookup (port of find_pages) ---------- */
  function hit(key, page) {
    if (!key) return false;
    if (page.includes(key)) return true;
    return page.includes(Array.from(key).reverse().join(""));
  }
  // pagesLines: array (per page) of arrays of line strings
  function findPages(headings, pagesLines) {
    const pages = pagesLines.map(ls => norm(ls.join("\n")));
    const keys = headings.map(([, t]) => norm(t));
    const hits = keys.map(k => pages.reduce((a, pg, i) => (hit(k, pg) && a.push(i), a), []));
    const density = {};
    hits.forEach(h => h.forEach(i => { density[i] = (density[i] || 0) + 1; }));
    const tocline = /^\s*\d{1,3}(?=\D)|\.{3,}\s*\d+\s*$|\D\d{1,3}\s*$/;
    const looksToc = i => pagesLines[i].filter(l => l.trim()).filter(l => l.length < 90 && tocline.test(l)).length >= 8;
    const tocPages = new Set();
    Object.keys(density).forEach(k => { const c = density[k]; if (c >= 8 && (c >= 20 || looksToc(+k))) tocPages.add(+k); });
    headings.forEach(([, t], n) => {
      if (hits[n].some(i => !tocPages.has(i))) return;
      const k = keys[n];
      const cands = [t.includes(":") ? norm(t.split(":")[0]) : "", k.slice(0, Math.max(6, Math.floor(Array.from(k).length * 0.5)))];
      for (const fk of cands) {
        if (fk.length >= 4) {
          const h = pages.reduce((a, pg, i) => (hit(fk, pg) && !tocPages.has(i) && a.push(i), a), []);
          if (h.length) { hits[n] = h; break; }
        }
      }
    });
    const res = []; let cur = 0, missing = 0;
    for (const h of hits) {
      const cand = h.filter(i => !tocPages.has(i) && i >= cur);
      if (cand.length) { cur = cand[0]; res.push(cur + 1); } else { missing++; res.push(null); }
    }
    return { pages: res, missing };
  }

  /* ---------- DOCX headings (port of headings_from_docx) ---------- */
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const wAttr = (el, n) => el && (el.getAttributeNS(W, n) ?? el.getAttribute("w:" + n));
  const kids = (el, n) => Array.from(el.childNodes).filter(c => c.nodeType === 1 && c.localName === n);
  const kid = (el, n) => kids(el, n)[0] || null;
  const HEAD_NAME = /^(?:heading|عنوان)\s*(\d)$/i;

  function paraText(p) {
    let s = "";
    (function walk(n) {
      for (const c of n.childNodes) {
        if (c.nodeType !== 1) continue;
        if (c.localName === "t") s += c.textContent;
        else if (c.localName === "tab") s += "\t";
        else if (c.localName === "br" || c.localName === "cr") s += "\n";
        else if (c.localName === "pPr" || c.localName === "rPr") continue;
        else walk(c);
      }
    })(p);
    return s;
  }
  function parseStyles(xml) {
    const map = {};
    let defPara = null;
    if (xml) {
      for (const st of xml.getElementsByTagNameNS(W, "style")) {
        if (wAttr(st, "type") !== "paragraph") continue;
        const id = wAttr(st, "styleId");
        map[id] = { name: wAttr(kid(st, "name"), "val") || "", base: wAttr(kid(st, "basedOn"), "val") || null };
        if (wAttr(st, "default") === "1") defPara = id;
      }
    }
    return { map, defPara };
  }
  function styleLevel(p, styles) {
    const ppr = kid(p, "pPr");
    const sid = (ppr && wAttr(kid(ppr, "pStyle"), "val")) || styles.defPara;
    let st = sid ? styles.map[sid] : null;
    const name = (st && st.name || "").trim();
    let m = name.match(HEAD_NAME);
    if (m) return +m[1];
    if (name.toLowerCase() === "title") return null;
    if (ppr) {
      const ol = kid(ppr, "outlineLvl");
      if (ol) { const v = parseInt(wAttr(ol, "val"), 10); if (v < 9) return v + 1; }
    }
    let guard = 0;
    while (st && st.base && guard++ < 20) {
      st = styles.map[st.base];
      m = ((st && st.name) || "").trim().match(HEAD_NAME);
      if (m) return +m[1];
    }
    return null;
  }
  function headingsFromDocx(docXml, stylesXml) {
    const styles = parseStyles(stylesXml);
    const body = docXml.getElementsByTagNameNS(W, "body")[0];
    const paras = kids(body, "p").map(p => ({ p, text: paraText(p) })).filter(o => o.text.trim());
    const styled = paras.map(o => [styleLevel(o.p, styles), tidy(o.text)]);
    if (styled.some(([l]) => l)) return { heads: styled.filter(([l]) => l), how: "styles" };
    const pats = paras.map(o => [patternLevel(o.text), tidy(o.text)]);
    return { heads: pats.filter(([l]) => l), how: "patterns" };
  }

  /* ---------- outputs ---------- */
  function buildMarkdown(rows, opts) {
    const lines = ["# " + (opts.title || "الفهرس"), ""];
    for (const r of rows) {
      let label = r.num + " " + cleanTitle(r.text, opts.strip);
      let pg = r.page == null ? "؟" : String(r.page);
      if (opts.arDigits) { label = toArDigits(label); pg = toArDigits(pg); }
      lines.push("  ".repeat(r.lvl - 1) + "- " + label + (opts.noPages ? "" : " ... " + pg));
    }
    return lines.join("\n") + "\n";
  }
  function buildText(rows, opts) {
    const width = 60;
    const lines = [opts.title || "الفهرس", ""];
    for (const r of rows) {
      let label = "  ".repeat(r.lvl - 1) + r.num + "  " + cleanTitle(r.text, opts.strip);
      let pg = r.page == null ? "؟" : String(r.page);
      if (opts.arDigits) { label = toArDigits(label); pg = toArDigits(pg); }
      if (opts.noPages) { lines.push(label); continue; }
      const dots = Math.max(3, width - Array.from(label).length - pg.length);
      lines.push(label + " " + ".".repeat(dots) + " " + pg);
    }
    return lines.join("\n") + "\n";
  }
  const esc = s => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  async function buildDocx(rows, opts) {
    const font = esc(opts.font || "Noto Naskh Arabic");
    const rf = `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>`;
    const run = (text, o = {}) => {
      const parts = text.split("\t");
      let inner = parts.map((p, i) => (i ? "<w:tab/>" : "") + (p ? `<w:t xml:space="preserve">${esc(p)}</w:t>` : "")).join("");
      const sz = o.sz || 26;
      return `<w:r><w:rPr>${rf}${o.b ? "<w:b/><w:bCs/>" : ""}<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/><w:rtl/></w:rPr>${inner}</w:r>`;
    };
    let body = `<w:p><w:pPr><w:bidi/><w:spacing w:after="280"/></w:pPr>${run(opts.title || "الفهرس", { b: true, sz: 40 })}</w:p>`;
    for (const r of rows) {
      let label = r.num + "  " + cleanTitle(r.text, opts.strip);
      let pg = r.page == null ? "؟" : String(r.page);
      if (opts.arDigits) { label = toArDigits(label); pg = toArDigits(pg); }
      const ind = Math.round(0.9 * (r.lvl - 1) * 567);
      const tabs = opts.noPages ? "" : '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9071"/></w:tabs>';
      body += `<w:p><w:pPr><w:bidi/>${tabs}<w:spacing w:after="${r.lvl > 1 ? 80 : 120}"/><w:ind w:left="${ind}"/></w:pPr>` +
        run(label, { b: r.lvl === 1 }) + (opts.noPages ? "" : run("\t" + pg)) + `</w:p>`;
    }
    const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}"><w:body>${body}` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`;
    const zip = new JSZip();
    zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
    zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
    zip.file("word/document.xml", doc);
    return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  }

  root.TOC = { norm, tidy, patternLevel, cleanHeadings, number, cleanTitle, findPages, headingsFromDocx,
    buildMarkdown, buildText, buildDocx, toArDigits };
})(typeof window !== "undefined" ? window : globalThis);
