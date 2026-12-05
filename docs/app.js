(function () {
  const $ = id => document.getElementById(id);
  pdfjsLib.GlobalWorkerOptions.workerSrc = "lib/pdf.worker.min.js";
  const state = { rows: null, base: "toc", opts: null, fmt: null };

  function setStatus(msg) { $("status").textContent = msg; }
  function fail(msg) { $("result").classList.add("hidden"); setStatus(msg); }

  async function pdfLines(buf) {
    const doc = await pdfjsLib.getDocument({ data: buf, isEvalSupported: false }).promise;
    const all = [];
    for (let n = 1; n <= doc.numPages; n++) {
      const tc = await (await doc.getPage(n)).getTextContent();
      const items = tc.items.filter(i => typeof i.str === "string" && i.str !== "");
      items.sort((a, b) => b.transform[5] - a.transform[5]);
      const lines = [];
      for (const it of items) {
        const y = it.transform[5];
        const last = lines[lines.length - 1];
        if (last && Math.abs(last.y - y) < 3) last.items.push(it); else lines.push({ y, items: [it] });
      }
      all.push(lines.map(l => {
        const txt = l.items.map(i => i.str).join("");
        const rtl = (txt.match(/[\u0600-\u06FF]/g) || []).length > txt.length / 3;
        l.items.sort((a, b) => rtl ? b.transform[4] - a.transform[4] : a.transform[4] - b.transform[4]);
        return l.items.map(i => i.str).join("");
      }));
    }
    return all;
  }

  async function handle(file) {
    $("result").classList.add("hidden");
    state.fmt = null;
    $("dlFormatted").classList.add("hidden");
    const ext = (file.name.split(".").pop() || "").toLowerCase();
    const opts = {
      strip: $("stripOrd").checked, arDigits: $("arDigits").checked,
      font: $("font").value.trim() || "Noto Naskh Arabic", maxLevel: Math.max(1, Math.min(4, +$("maxLevel").value || 3)),
    };
    setStatus("جاري القراءة داخل المتصفح...");
    try {
      const buf = await file.arrayBuffer();
      let heads, how, pages = null, missing = 0, noPages = false;
      let fmt = null, fmtErr = null;
      const wantFmt = $("doFormat").checked, wantTbl = $("doTables").checked, wantTash = $("doTashkeel").checked;
      if (ext === "docx" && (wantFmt || wantTbl || wantTash) && window.DOCXFMT) {
        setStatus("جاري تعديل نسخة من الملف...");
        try {
          let bytes = new Uint8Array(buf.slice(0));
          if (wantFmt) {
            const res = await DOCXFMT.formatDocxBytes(bytes, { font: "Arial", bodyPt: 14, headingPt: 16, line: 1.25, headingColor: "1F3864" });
            bytes = res.bytes; state.fmtStats = res.stats;
          }
          if (wantTbl || wantTash) {
            const res2 = await DOCXPOLISH.polishDocxBytes(bytes, { tables: wantTbl, tashkeel: wantTash });
            bytes = res2.bytes; state.polishStats = res2.stats;
          } else state.polishStats = null;
          fmt = bytes;
        } catch (e) { console.error(e); fmtErr = e; }
      }
      if (ext === "docx") {
        const zip = await JSZip.loadAsync(buf);
        const dx = zip.file("word/document.xml");
        if (!dx) return fail("الملف مش ملف Word صالح.");
        const parse = s => new DOMParser().parseFromString(s, "application/xml");
        const sx = zip.file("word/styles.xml");
        ({ heads, how } = TOC.headingsFromDocx(parse(await dx.async("string")), sx ? parse(await sx.async("string")) : null));
        noPages = true;
      } else if (ext === "pdf") {
        const lines = await pdfLines(buf.slice(0));
        if (!lines.some(p => p.length)) return fail("الـ PDF ده مفيهوش نص قابل للقراءة (يمكن صور ممسوحة). الأداة ما بتعملش OCR.");
        heads = []; how = "patterns";
        lines.forEach(pg => pg.forEach(l => { const lv = TOC.patternLevel(l); if (lv) heads.push([lv, TOC.tidy(l)]); }));
        heads = TOC.cleanHeadings(heads.filter(([l]) => l <= opts.maxLevel));
        if (heads.length) ({ pages, missing } = TOC.findPages(heads, lines));
      } else return fail("الصيغة غير مدعومة: استخدم .docx أو .pdf");
      if (ext === "docx") heads = TOC.cleanHeadings(heads.filter(([l]) => l <= opts.maxLevel));
      if (!heads.length) return fail("ما لقيتش عناوين. استخدم أنماط Heading في Word أو عناوين تبدأ بـ (الفصل/المبحث/المطلب) أو ترقيم 1.1");
      const numbered = TOC.number(heads);
      const tash = $("doTashkeel").checked ? DOCXPOLISH.stripTashkeel : (s => s);
      state.rows = numbered.map(([lvl, num, text], i) => ({ lvl, num, text: tash(text), page: pages ? pages[i] : null }));
      state.opts = Object.assign(opts, { noPages });
      state.fmt = fmt;
      if (fmt) $("dlFormatted").classList.remove("hidden");
      state.base = file.name.replace(/\.[^.]+$/, "");
      render(how, missing, noPages);
      if (state.polishStats && fmt) {
        const ps = state.polishStats, parts = [];
        if ($("doTables").checked) parts.push("جداول اتنسقت: " + ps.tables);
        if ($("doTashkeel").checked) parts.push("علامات تشكيل اتشالت: " + ps.tashkeel);
        const n = document.createElement("div"); n.className = "note"; n.textContent = parts.join(" | "); $("notes").appendChild(n);
      }
      if (fmtErr) { const n = document.createElement("div"); n.className = "note warn"; n.textContent = "التعديل ما نجحش: " + (fmtErr.message || fmtErr) + ". الفهرس طلع عادي."; $("notes").appendChild(n); }
      setStatus("");
    } catch (e) {
      console.error(e);
      fail("حصل خطأ وانا بقرأ الملف. تأكد إنه سليم وغير محمي بكلمة سر.");
    }
  }

  function render(how, missing, noPages) {
    const { rows, opts } = state;
    const toc = $("toc"); toc.innerHTML = "";
    const t = document.createElement("div"); t.className = "title"; t.textContent = "الفهرس"; toc.appendChild(t);
    const d = s => opts.arDigits ? TOC.toArDigits(s) : s;
    for (const r of rows) {
      const row = document.createElement("div");
      row.className = "row l" + r.lvl + (noPages ? " nopg" : "");
      row.style.paddingInlineStart = (1.2 * (r.lvl - 1)) + "em";
      const lbl = document.createElement("span"); lbl.className = "lbl"; lbl.textContent = d(r.num + "  " + TOC.cleanTitle(r.text, opts.strip));
      const dots = document.createElement("span"); dots.className = "dots";
      const pg = document.createElement("span"); pg.className = "pg"; pg.textContent = d(r.page == null ? "؟" : String(r.page));
      row.append(lbl, dots, pg); toc.appendChild(row);
    }
    const notes = $("notes"); notes.innerHTML = "";
    const add = (txt, warn) => { const n = document.createElement("div"); n.className = "note" + (warn ? " warn" : ""); n.textContent = txt; notes.appendChild(n); };
    add("طريقة الاكتشاف: " + (how === "styles" ? "أنماط Word" : "الأنماط النصية") + " | عناوين: " + rows.length + (noPages ? "" : " | بدون رقم صفحة: " + missing));
    if (noPages) add("الفهرس ده بدون أرقام صفحات عن قصد. أرقام صفحات Word ما تتحسبش في المتصفح، ومش هنخمّنها. لو عايز أرقام صفحات حقيقية، احفظ الملف PDF من Word وارفعه هنا.", true);
    else if (missing) add("في " + missing + " عنوان ما اتلقاش في الـ PDF، وظاهر قدامه ؟ بدل رقم الصفحة. راجعه يدويًا.", true);
    $("result").classList.remove("hidden");
  }

  function save(blob, name) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }
  $("dlDocx").onclick = async () => save(await TOC.buildDocx(state.rows, state.opts), state.base + "_toc.docx");
  $("dlMd").onclick = () => save(new Blob([TOC.buildMarkdown(state.rows, state.opts)], { type: "text/markdown;charset=utf-8" }), state.base + "_toc.md");
  $("dlFormatted").onclick = () => {
    if (!state.fmt) return;
    save(new Blob([state.fmt], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }), state.base + "_formatted.docx");
  };
  $("dlTxt").onclick = () => save(new Blob([TOC.buildText(state.rows, state.opts)], { type: "text/plain;charset=utf-8" }), state.base + "_toc.txt");

  $("file").addEventListener("change", e => { if (e.target.files[0]) handle(e.target.files[0]); });
  const drop = $("drop");
  ["dragenter", "dragover"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", e => { const f = e.dataTransfer.files[0]; if (f) handle(f); });
})();
