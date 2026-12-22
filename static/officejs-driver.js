(function () {
  "use strict";

  const state = {
    connected: false,
    host: null,
    platform: null,
    ws: null,
    reconnectTimer: null,
    onStateChange: null,
  };

  // office.js is injected by index.html and loads after this file has already run.
  async function officeReady() {
    await window.officeJsLoaded;
    return typeof window.Office?.onReady === "function" ? Office.onReady() : null;
  }

  function emitState() {
    if (typeof state.onStateChange === "function") {
      state.onStateChange({
        connected: state.connected,
        host: state.host,
        platform: state.platform,
      });
    }
  }

  function detectHostName(officeHost) {
    const map = {
      Word: "word",
      PowerPoint: "powerpoint",
      Excel: "excel",
    };
    if (officeHost && map[officeHost]) return map[officeHost];
    const params = new URLSearchParams(window.location.search);
    const q = (params.get("host") || "").toLowerCase();
    return ["word", "powerpoint", "excel"].includes(q) ? q : null;
  }

  function collectSupportedSets() {
    const req = window.Office?.context?.requirements;
    if (!req?.isSetSupported) return {};
    const checks = [
      ["WordApi", "1.3"], ["WordApi", "1.5"], ["WordApi", "1.8"],
      ["WordApiDesktop", "1.1"], ["WordApiDesktop", "1.3"], ["WordApiDesktop", "1.4"],
      ["PowerPointApi", "1.2"], ["PowerPointApi", "1.4"], ["PowerPointApi", "1.5"], ["PowerPointApi", "1.8"], ["PowerPointApi", "1.10"],
      ["ExcelApi", "1.1"], ["ExcelApi", "1.5"], ["ExcelApi", "1.9"], ["ExcelApi", "1.12"], ["ExcelApi", "1.16"],
    ];
    const out = {};
    for (const [name, ver] of checks) {
      try {
        out[`${name} ${ver}`] = !!req.isSetSupported(name, ver);
      } catch {
        out[`${name} ${ver}`] = false;
      }
    }
    return out;
  }

  function arrayBufferToBase64(buf) {
    const bytes = new Uint8Array(buf);
    const chunk = 0x8000;
    let binary = "";
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  async function fetchFileAsBase64(path) {
    const res = await fetch(`/api/files/download?path=${encodeURIComponent(path)}`);
    if (!res.ok) throw new Error(`Failed to fetch file '${path}': ${res.status}`);
    const buf = await res.arrayBuffer();
    return arrayBufferToBase64(buf);
  }

  function getDocPdfBase64() {
    return new Promise((resolve, reject) => {
      Office.context.document.getFileAsync(
        Office.FileType.Pdf,
        { sliceSize: 4194304 },
        (result) => {
          if (result.status === Office.AsyncResultStatus.Failed) {
            return reject(new Error(result.error.message));
          }
          const file = result.value;
          const total = file.sliceCount;
          if (total <= 0) {
            file.closeAsync();
            return reject(new Error("Document returned 0 PDF slices"));
          }
          const slices = new Array(total);
          let done = 0;
          const readSlice = (idx) => {
            file.getSliceAsync(idx, (sr) => {
              if (sr.status === Office.AsyncResultStatus.Failed) {
                file.closeAsync();
                return reject(new Error(sr.error.message));
              }
              slices[idx] = new Uint8Array(sr.value.data);
              done++;
              if (done === total) {
                file.closeAsync();
                const size = slices.reduce((a, b) => a + b.length, 0);
                const merged = new Uint8Array(size);
                let off = 0;
                for (const s of slices) {
                  merged.set(s, off);
                  off += s.length;
                }
                resolve(arrayBufferToBase64(merged.buffer));
              } else {
                readSlice(idx + 1);
              }
            });
          };
          readSlice(0);
        }
      );
    });
  }

  function normalizeAlignWord(a) {
    const k = String(a || "").toLowerCase();
    return { left: "Left", center: "Centered", centered: "Centered", right: "Right", justify: "Justified", justified: "Justified" }[k] || "Left";
  }

  function normalizeAlignPpt(a) {
    const k = String(a || "").toLowerCase();
    return { left: "Left", center: "Centered", centered: "Centered", right: "Right", justify: "Justified", justified: "Justified" }[k] || "Left";
  }

  function normalizeAlignExcel(a) {
    const k = String(a || "").toLowerCase();
    return { left: "Left", center: "Center", centered: "Center", right: "Right", justify: "Justify" }[k] || "General";
  }

  function applyWordFont(fontObj, spec) {
    if (!spec) return;
    const hasFarEast = !!Office?.context?.requirements?.isSetSupported?.("WordApiDesktop", "1.3");
    if (hasFarEast) {
      if (spec.font_zh) fontObj.nameFarEast = spec.font_zh;
      if (spec.font_en) fontObj.nameAscii = spec.font_en;
    } else if (spec.font_zh || spec.font_en) {
      fontObj.name = spec.font_zh || spec.font_en;
    }
    if (spec.font_size != null) fontObj.size = Number(spec.font_size);
    if (spec.bold != null) fontObj.bold = !!spec.bold;
    if (spec.italic != null) fontObj.italic = !!spec.italic;
    if (spec.color) fontObj.color = spec.color;
    if (spec.underline != null) fontObj.underline = spec.underline ? "Single" : "None";
  }

  function buildWordFontOoxml(text, spec) {
    const esc = String(text || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const zh = spec.font_zh || "";
    const en = spec.font_en || zh || "";
    const rFonts = en || zh
      ? `<w:rFonts w:ascii="${en}" w:hAnsi="${en}" w:eastAsia="${zh || en}" w:cs="${en}"/>`
      : "";
    const sz = spec.font_size != null ? `<w:sz w:val="${Math.round(Number(spec.font_size) * 2)}"/><w:szCs w:val="${Math.round(Number(spec.font_size) * 2)}"/>` : "";
    const b = spec.bold ? "<w:b/>" : "";
    const it = spec.italic ? "<w:i/>" : "";
    const col = spec.color ? `<w:color w:val="${String(spec.color).replace("#", "")}"/>` : "";
    const alignMap = { left: "left", center: "center", centered: "center", right: "right", justify: "both", justified: "both" };
    const jc = spec.alignment ? `<w:jc w:val="${alignMap[String(spec.alignment).toLowerCase()] || "left"}"/>` : `<w:jc w:val="left"/>`;
    return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">`
      + `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>`
      + `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr>${jc}</w:pPr><w:r><w:rPr>${rFonts}${b}${it}${sz}${col}</w:rPr><w:t xml:space="preserve">${esc}</w:t></w:r></w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
  }

  async function runWordTool(tool, args) {
    if (tool === "word_screenshot") {
      const pdf_base64 = await getDocPdfBase64();
      return { pdf_base64, pages: args.pages || "1", dpi: args.dpi || 150 };
    }
    return Word.run(async (ctx) => {
      const doc = ctx.document;
      const body = doc.body;

      if (tool === "__status__" || tool === "word_get_info") {
        body.load("text");
        const paras = body.paragraphs; paras.load("items");
        const tbls = body.tables; tbls.load("items");
        const secs = doc.sections; secs.load("items");
        const sel = doc.getSelection(); sel.load("text");
        let trackChanges = null;
        try { doc.load("changeTrackingMode"); } catch {}
        let pageCount = null;
        try {
          const pages = body.getRange().pages;
          pages.load("items");
          await ctx.sync();
          pageCount = pages.items.length;
        } catch {
          await ctx.sync();
        }
        try { trackChanges = doc.changeTrackingMode === "TrackAll"; } catch {}
        if (tool === "__status__") {
          return {
            active_document: "Active Word Document",
            paragraph_count: paras.items.length,
            table_count: tbls.items.length,
            page_count: pageCount,
            track_changes: trackChanges,
            selection: (sel.text || "").trim().slice(0, 200),
          };
        }
        return {
          name: "Active Word Document",
          paragraph_count: paras.items.length,
          table_count: tbls.items.length,
          section_count: secs.items.length,
          page_count: pageCount,
          track_changes: trackChanges,
          selection: { has_selection: !!(sel.text || "").trim(), text: (sel.text || "").trim().slice(0, 500) },
          platform: Office.context.platform,
        };
      }

      if (tool === "word_get_document_text") {
        const paras = body.paragraphs;
        paras.load("items/text,items/style,items/alignment,items/outlineLevel");
        await ctx.sync();
        const s = Math.max(0, args.start_paragraph || 0);
        const e = args.end_paragraph != null ? Math.min(paras.items.length - 1, args.end_paragraph) : paras.items.length - 1;
        const out = [];
        for (let i = s; i <= e; i++) {
          const p = paras.items[i];
          out.push({ index: i, text: p.text, style: p.style, alignment: p.alignment, outline_level: p.outlineLevel });
        }
        return { total_paragraphs: paras.items.length, range: [s, e], paragraphs: out };
      }

      if (tool === "word_get_document_structure") {
        const paras = body.paragraphs;
        const tbls = body.tables;
        const secs = doc.sections;
        paras.load("items/text,items/style,items/outlineLevel");
        tbls.load("items/rowCount");
        secs.load("items");
        await ctx.sync();
        const headings = [];
        paras.items.forEach((p, idx) => {
          if (p.outlineLevel >= 1 && p.outlineLevel <= 9) {
            headings.push({ index: idx, level: p.outlineLevel, style: p.style, text: p.text.slice(0, 160) });
          }
        });
        return {
          paragraph_count: paras.items.length,
          headings,
          tables: tbls.items.map((t, i) => ({ index: i, rows: t.rowCount })),
          section_count: secs.items.length,
        };
      }

      if (tool === "word_manage_styles") {
        const styles = doc.getStyles();
        if (args.action === "list") {
          styles.load("items/nameLocal,items/builtIn,items/inUse");
          await ctx.sync();
          return { count: styles.items.length, styles: styles.items.slice(0, 120).map((s) => ({ name: s.nameLocal, built_in: s.builtIn, in_use: s.inUse })) };
        }
        const s = styles.getByNameOrNullObject(args.style_name);
        s.load("nameLocal,isNullObject");
        await ctx.sync();
        if (args.action === "get") {
          if (s.isNullObject) throw new Error(`Style not found: ${args.style_name}`);
          return { name: s.nameLocal };
        }
        const target = s.isNullObject && args.action === "create" ? doc.addStyle(args.style_name, "Paragraph") : s;
        applyWordFont(target.font, args);
        if (args.alignment) target.paragraphFormat.alignment = normalizeAlignWord(args.alignment);
        if (args.space_before != null) target.paragraphFormat.spaceBefore = Number(args.space_before);
        if (args.space_after != null) target.paragraphFormat.spaceAfter = Number(args.space_after);
        await ctx.sync();
        return { action: args.action, style: { name: args.style_name } };
      }

      if (tool === "word_write_paragraphs") {
        const ops = args.operations || [];
        const hasFarEast = !!Office?.context?.requirements?.isSetSupported?.("WordApiDesktop", "1.3");
        const paras = body.paragraphs;
        paras.load("items");
        await ctx.sync();
        for (const op of ops) {
          const kind = String(op.op || op.action || "append").toLowerCase();
          if (kind === "append") {
            if (!hasFarEast && op.font_zh && op.font_en && op.font_zh !== op.font_en) {
              body.insertOoxml(buildWordFontOoxml(op.text || "", op), "End");
            } else {
              const p = body.insertParagraph(String(op.text || ""), "End");
              if (op.style) p.style = op.style;
              p.alignment = normalizeAlignWord(op.alignment || (op.style ? undefined : "left"));
              applyWordFont(p.font, op);
            }
          } else if (kind === "replace") {
            const p = paras.items[op.index];
            p.clear();
            p.insertText(String(op.text || ""), "Replace");
            if (op.alignment) p.alignment = normalizeAlignWord(op.alignment);
            applyWordFont(p.font, op);
          } else if (kind === "format") {
            const p = paras.items[op.index];
            if (op.style) p.style = op.style;
            if (op.alignment) p.alignment = normalizeAlignWord(op.alignment);
            applyWordFont(p.font, op);
          } else if (kind === "delete") {
            paras.items[op.index].delete();
          } else if (kind === "insert_before" || kind === "insert_after") {
            const p = paras.items[op.index].insertParagraph(String(op.text || ""), kind === "insert_before" ? "Before" : "After");
            if (op.style) p.style = op.style;
            p.alignment = normalizeAlignWord(op.alignment || "left");
            applyWordFont(p.font, op);
          }
        }
        await ctx.sync();
        return { applied: ops.length };
      }

      if (tool === "word_write_table") {
        const data = args.data || [];
        const rows = args.rows || data.length || 1;
        const cols = args.cols || (data[0] ? data[0].length : 1);
        if (args.action === "update_cells") {
          const tbls = body.tables; tbls.load("items"); await ctx.sync();
          const tbl = tbls.items[args.table_index || 0];
          for (let r = 0; r < data.length; r++) {
            for (let c = 0; c < data[r].length; c++) {
              tbl.getCell(r, c).value = String(data[r][c] ?? "");
            }
          }
          await ctx.sync();
          return { action: "update_cells", table_index: args.table_index || 0 };
        }
        const tbl = body.insertTable(rows, cols, "End", data.map((r) => r.map((v) => String(v ?? ""))));
        await ctx.sync();
        return { action: "insert", rows, cols };
      }

      if (tool === "word_search_replace") {
        const hits = body.search(args.find_text, { matchCase: !!args.match_case, matchWholeWord: !!args.match_whole_word });
        hits.load("items");
        await ctx.sync();
        const count = args.replace_all === false ? Math.min(1, hits.items.length) : hits.items.length;
        for (let i = 0; i < count; i++) hits.items[i].insertText(String(args.replace_text || ""), "Replace");
        await ctx.sync();
        return { found_and_replaced: count > 0, count };
      }

      if (tool === "word_insert_image") {
        const b64 = await fetchFileAsBase64(args.image_path);
        const pic = body.insertInlinePictureFromBase64(b64, "End");
        if (args.width_pt != null) pic.width = Number(args.width_pt);
        if (args.height_pt != null) pic.height = Number(args.height_pt);
        await ctx.sync();
        return { inserted: true, image: args.image_path };
      }

      if (tool === "word_header_footer") {
        const secs = doc.sections; secs.load("items"); await ctx.sync();
        const sec = secs.items[args.section_index || 0];
        const hdr = sec.getHeader("Primary");
        const ftr = sec.getFooter("Primary");
        if (args.action === "read") {
          hdr.load("text"); ftr.load("text"); await ctx.sync();
          return { header: hdr.text, footer: ftr.text };
        }
        if (args.header_text != null) hdr.clear(), hdr.insertParagraph(String(args.header_text), "Start");
        if (args.footer_text != null) ftr.clear(), ftr.insertParagraph(String(args.footer_text), "Start");
        await ctx.sync();
        return { updated: true };
      }

      if (tool === "word_table_merge") {
        const tbls = body.tables; tbls.load("items"); await ctx.sync();
        const tbl = tbls.items[args.table_index];
        const cell = tbl.getCell(args.start_row, args.start_col);
        const other = tbl.getCell(args.end_row, args.end_col);
        if (cell.merge) cell.merge(other);
        await ctx.sync();
        return { merged: true };
      }

      if (tool === "word_format_runs") {
        const paras = body.paragraphs; paras.load("items/text"); await ctx.sync();
        const p = paras.items[args.paragraph_index];
        let count = 0;
        for (const t of args.targets || []) {
          if (!t.substring) continue;
          const hits = p.search(String(t.substring), { matchCase: true });
          hits.load("items");
          await ctx.sync();
          for (const h of hits.items) {
            applyWordFont(h.font, t);
            count++;
          }
        }
        await ctx.sync();
        return { paragraph_index: args.paragraph_index, spans_formatted: count };
      }

      if (tool === "word_get_ooxml") {
        const res = body.getOoxml();
        await ctx.sync();
        return { length: res.value.length, xml: res.value.slice(0, 12000), truncated: res.value.length > 12000 };
      }

      if (tool === "word_insert_ooxml") {
        const modeMap = { replace: "Replace", before: "Start", after: "End" };
        body.insertOoxml(args.ooxml, modeMap[args.mode] || "Replace");
        await ctx.sync();
        return { inserted: true };
      }

      if (tool === "word_set_track_changes") {
        doc.changeTrackingMode = args.enabled ? "TrackAll" : "Off";
        await ctx.sync();
        return { track_changes: !!args.enabled };
      }

      if (tool === "word_add_comment") {
        const paras = body.paragraphs; paras.load("items"); await ctx.sync();
        paras.items[args.paragraph_index].insertComment(String(args.comment_text || ""));
        await ctx.sync();
        return { commented: true };
      }

      if (tool === "office_exec_com") {
        const fn = new Function("context", "Word", "Office", `return (async () => { ${args.code} })();`);
        const val = await fn(ctx, Word, Office);
        return { ok: true, result: val ?? null };
      }

      throw new Error(`Word tool '${tool}' is not supported by Office.js driver yet.`);
    });
  }

  async function runPowerPointTool(tool, args) {
    return PowerPoint.run(async (ctx) => {
      const pres = ctx.presentation;
      if (tool === "__status__" || tool === "ppt_get_info") {
        const slides = pres.slides; slides.load("items/id");
        let w = null, h = null;
        try { pres.pageSetup.load(["slideWidth", "slideHeight"]); } catch {}
        await ctx.sync();
        try { w = pres.pageSetup.slideWidth; h = pres.pageSetup.slideHeight; } catch {}
        if (tool === "__status__") {
          return { active_presentation: "Active Presentation", slide_count: slides.items.length };
        }
        return { name: "Active Presentation", slide_count: slides.items.length, slide_width: w, slide_height: h, platform: Office.context.platform };
      }

      if (tool === "ppt_list_slide_shapes") {
        const slide = pres.slides.getItemAt(args.slide_index);
        slide.shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
        await ctx.sync();
        return {
          slide_index: args.slide_index,
          count: slide.shapes.items.length,
          shapes: slide.shapes.items.map((s, i) => ({ index: i, shape_path: String(i), id: s.id, name: s.name, type: s.type, left: s.left, top: s.top, width: s.width, height: s.height })),
        };
      }

      if (tool === "ppt_read_slide") {
        const slide = pres.slides.getItemAt(args.slide_index);
        slide.shapes.load("items/id,items/name,items/left,items/top,items/width,items/height");
        await ctx.sync();
        const elements = [];
        for (let i = 0; i < slide.shapes.items.length; i++) {
          const sh = slide.shapes.items[i];
          const item = { index: i, shape_path: String(i), name: sh.name, left: sh.left, top: sh.top, width: sh.width, height: sh.height };
          try {
            const tf = sh.textFrame.textRange; tf.load("text"); await ctx.sync();
            item.text = tf.text;
          } catch {}
          elements.push(item);
        }
        return { slide_index: args.slide_index, elements };
      }

      if (tool === "ppt_edit_slide_text") {
        const slide = pres.slides.getItemAt(args.slide_index);
        slide.shapes.load("items/name");
        await ctx.sync();
        let applied = 0;
        for (const ed of args.edits || []) {
          const sh = ed.shape_index != null ? slide.shapes.items[ed.shape_index] : slide.shapes.items.find((s) => s.name === ed.shape_name);
          if (!sh) continue;
          const tr = sh.textFrame.textRange;
          if (Array.isArray(ed.paragraphs)) {
            tr.text = ed.paragraphs.map((p) => String(p.text || "")).join("\r");
          } else if (ed.text != null) {
            tr.text = String(ed.text);
          }
          if (ed.font_size != null) tr.font.size = Number(ed.font_size);
          if (ed.bold != null) tr.font.bold = !!ed.bold;
          if (ed.color) tr.font.color = ed.color;
          if (ed.font_zh || ed.font_en) tr.font.name = ed.font_zh || ed.font_en;
          if (ed.alignment) tr.paragraphFormat.horizontalAlignment = normalizeAlignPpt(ed.alignment);
          applied++;
        }
        await ctx.sync();
        return { slide_index: args.slide_index, applied };
      }

      if (tool === "ppt_add_element") {
        const slide = pres.slides.getItemAt(args.slide_index);
        const opts = { left: args.left ?? 50, top: args.top ?? 100, width: args.width ?? 400, height: args.height ?? 100 };
        if (args.element_type === "textbox") {
          const sh = slide.shapes.addTextBox(String(args.text || ""), opts);
          if (args.font_size != null) sh.textFrame.textRange.font.size = Number(args.font_size);
          if (args.color) sh.textFrame.textRange.font.color = args.color;
          await ctx.sync();
          return { added: true, element_type: "textbox" };
        }
        if (args.element_type === "shape") {
          const sh = slide.shapes.addGeometricShape("Rectangle", opts);
          if (args.fill_color) sh.fill.setSolidColor(args.fill_color);
          if (args.text) sh.textFrame.textRange.text = String(args.text);
          await ctx.sync();
          return { added: true, element_type: "shape" };
        }
        if (args.element_type === "table") {
          const data = args.data || [[]];
          slide.shapes.addTable(data.length, data[0].length || 1, { ...opts, values: data.map((r) => r.map((v) => String(v ?? ""))) });
          await ctx.sync();
          return { added: true, element_type: "table" };
        }
        throw new Error(`PowerPoint Office.js driver does not support element_type='${args.element_type}' yet.`);
      }

      if (tool === "ppt_delete_shape") {
        const slide = pres.slides.getItemAt(args.slide_index);
        slide.shapes.load("items/name");
        await ctx.sync();
        const sh = args.shape_index != null ? slide.shapes.items[args.shape_index] : slide.shapes.items.find((s) => s.name === args.shape_name);
        if (sh) sh.delete();
        await ctx.sync();
        return { deleted: !!sh };
      }

      if (tool === "ppt_manage_slides") {
        if (args.action === "add") {
          pres.slides.add();
          await ctx.sync();
          return { action: "add" };
        }
        if (args.action === "delete") {
          pres.slides.getItemAt(args.slide_index).delete();
          await ctx.sync();
          return { action: "delete" };
        }
        if (args.action === "set_background") {
          pres.slides.getItemAt(args.slide_index).background.fill.setSolidColor(args.bg_color);
          await ctx.sync();
          return { action: "set_background" };
        }
        throw new Error(`Action '${args.action}' not supported on Office.js driver.`);
      }

      if (tool === "ppt_verify_slides") {
        const slides = pres.slides; slides.load("items");
        pres.pageSetup.load(["slideWidth", "slideHeight"]);
        await ctx.sync();
        const sw = pres.pageSetup.slideWidth, shH = pres.pageSetup.slideHeight;
        const targets = args.slide_indices || slides.items.map((_, i) => i);
        const issues = [];
        for (const idx of targets) {
          const sl = slides.items[idx];
          sl.shapes.load("items/name,items/left,items/top,items/width,items/height");
          await ctx.sync();
          for (const s of sl.shapes.items) {
            if (s.left < -2 || s.top < -2 || s.left + s.width > sw + 2 || s.top + s.height > shH + 2) {
              issues.push({ slide_index: idx, type: "overflow", shape: s.name });
            }
          }
        }
        return { checked_slides: targets.length, issue_count: issues.length, issues };
      }

      if (tool === "ppt_screenshot") {
        const targets = args.slide_indices || [0];
        const images = [];
        for (const idx of targets) {
          const res = pres.slides.getItemAt(idx).getImageAsBase64({ width: args.width || 960 });
          await ctx.sync();
          images.push({ slide_index: idx, base64: res.value, mime_type: "image/png" });
        }
        return { images };
      }

      if (tool === "office_exec_com") {
        const fn = new Function("context", "PowerPoint", "Office", `return (async () => { ${args.code} })();`);
        const val = await fn(ctx, PowerPoint, Office);
        return { ok: true, result: val ?? null };
      }

      throw new Error(`PowerPoint tool '${tool}' is not supported by Office.js driver yet.`);
    });
  }

  async function runExcelTool(tool, args) {
    return Excel.run(async (ctx) => {
      const wb = ctx.workbook;
      const getWs = (sheet) => {
        if (sheet == null || sheet === "") return wb.worksheets.getActiveWorksheet();
        if (typeof sheet === "number" || /^\d+$/.test(String(sheet))) {
          return wb.worksheets.items[Number(sheet)];
        }
        return wb.worksheets.getItem(String(sheet));
      };

      if (tool === "__status__" || tool === "excel_get_info") {
        const ws = wb.worksheets;
        ws.load("items/name");
        const active = wb.worksheets.getActiveWorksheet();
        active.load("name");
        const sel = wb.getSelectedRange();
        sel.load("address");
        await ctx.sync();
        if (tool === "__status__") {
          return {
            active_workbook: "Active Workbook",
            active_sheet: active.name,
            sheet_count: ws.items.length,
            selection: sel.address.includes("!") ? sel.address.split("!")[1] : sel.address,
          };
        }
        return {
          name: "Active Workbook",
          active_sheet: active.name,
          sheets: ws.items.map((s, i) => ({ index: i, name: s.name })),
          selection: { address: sel.address },
          platform: Office.context.platform,
        };
      }

      wb.worksheets.load("items/name");
      await ctx.sync();

      if (tool === "excel_get_cell_ranges") {
        const ws = getWs(args.sheet);
        const out = {};
        for (const addr of args.ranges || []) {
          const r = ws.getRange(addr);
          r.load("address,values,formulas,rowCount,columnCount");
          await ctx.sync();
          out[addr] = { address: r.address, rows: r.rowCount, cols: r.columnCount, values: r.values, formulas: args.include_formulas !== false ? r.formulas : undefined };
        }
        return { sheet: args.sheet, ranges: out };
      }

      if (tool === "excel_get_range_as_csv") {
        const ws = getWs(args.sheet);
        const r = args.range_addr ? ws.getRange(args.range_addr) : ws.getUsedRange();
        r.load("address,values");
        await ctx.sync();
        const csv = r.values.map((row) => row.map((v) => JSON.stringify(v ?? "")).join(",")).join("\n");
        return { address: r.address, row_count: r.values.length, csv: csv.slice(0, 20000) };
      }

      if (tool === "excel_set_cell_range") {
        const ws = getWs(args.sheet);
        const grid = Array.isArray(args.cells)
          ? args.cells.map((row) => row.map((c) => (c && c.formula != null ? c.formula : (c ? c.value : ""))))
          : (args.values || []);
        if (!grid.length) throw new Error("Provide values or cells");
        const nrows = grid.length;
        const ncols = Math.max(...grid.map((r) => r.length));
        const r = ws.getRange(args.start_cell).getResizedRange(nrows - 1, ncols - 1);
        if (!args.allow_overwrite) {
          r.load("values,address");
          await ctx.sync();
          const hasData = r.values.some((row) => row.some((v) => v !== "" && v !== null && v !== undefined));
          if (hasData) return { blocked: true, reason: `Range ${r.address} already has data. Pass allow_overwrite=true to replace.` };
        }
        const padded = grid.map((row) => [...row, ...new Array(ncols - row.length).fill("")]);
        const hasFormula = padded.some((row) => row.some((v) => typeof v === "string" && v.startsWith("=")));
        if (hasFormula) r.formulas = padded; else r.values = padded;
        if (args.bold != null) r.format.font.bold = !!args.bold;
        if (args.color) r.format.font.color = args.color;
        if (args.fill_color) r.format.fill.color = args.fill_color;
        if (args.font_size != null) r.format.font.size = Number(args.font_size);
        if (args.font_name) r.format.font.name = args.font_name;
        if (args.alignment) r.format.horizontalAlignment = normalizeAlignExcel(args.alignment);
        if (args.number_format) r.numberFormat = [[args.number_format]];
        if (Array.isArray(args.cells)) {
          for (let ri = 0; ri < args.cells.length; ri++) {
            for (let ci = 0; ci < args.cells[ri].length; ci++) {
              const st = args.cells[ri][ci]?.style;
              if (!st) continue;
              const cell = r.getCell(ri, ci);
              if (st.bold != null) cell.format.font.bold = !!st.bold;
              if (st.color) cell.format.font.color = st.color;
              if (st.fill_color) cell.format.fill.color = st.fill_color;
              if (st.font_size != null) cell.format.font.size = Number(st.font_size);
              if (st.alignment) cell.format.horizontalAlignment = normalizeAlignExcel(st.alignment);
              if (st.number_format) cell.numberFormat = [[st.number_format]];
            }
          }
        }
        if (args.auto_fit !== false) r.format.autofitColumns();
        await ctx.sync();
        return { blocked: false, cells_written: nrows * ncols };
      }

      if (tool === "excel_clear_range") {
        const ws = getWs(args.sheet);
        const apply = { contents: "Contents", formats: "Formats", all: "All" }[args.mode || "contents"] || "Contents";
        ws.getRange(args.range_addr).clear(apply);
        await ctx.sync();
        return { cleared: args.range_addr, mode: args.mode || "contents" };
      }

      if (tool === "excel_copy_to") {
        const src = getWs(args.source_sheet).getRange(args.source_range);
        const dst = getWs(args.dest_sheet).getRange(args.dest_cell);
        const mode = { all: "All", values: "Values", formulas: "Formulas", formats: "Formats" }[args.paste_mode || "all"] || "All";
        dst.copyFrom(src, mode);
        await ctx.sync();
        return { copied: true };
      }

      if (tool === "excel_manage_cells") {
        const ws = getWs(args.sheet);
        const r = ws.getRange(args.range_addr);
        if (args.action === "merge") r.merge();
        else if (args.action === "unmerge") r.unmerge();
        else if (args.action === "clear_conditional_formats") r.conditionalFormats.clearAll();
        else if (args.action === "conditional_format") {
          const cf = r.conditionalFormats.add("CellValue");
          const opMap = { between: "Between", eq: "EqualTo", ne: "NotEqualTo", gt: "GreaterThan", lt: "LessThan", ge: "GreaterThanOrEqual", le: "LessThanOrEqual" };
          cf.cellValue.rule = { operator: opMap[args.operator || "gt"] || "GreaterThan", formula1: String(args.formula1), formula2: args.formula2 != null ? String(args.formula2) : undefined };
          if (args.fill_color) cf.cellValue.format.fill.color = args.fill_color;
          if (args.color) cf.cellValue.format.font.color = args.color;
        } else if (args.action === "data_validation") {
          if (Array.isArray(args.options)) {
            r.dataValidation.rule = { list: { inCellDropDown: true, source: args.options.join(",") } };
          }
        }
        await ctx.sync();
        return { action: args.action, address: args.range_addr };
      }

      if (tool === "excel_modify_workbook_structure") {
        const act = args.action;
        if (act === "add") wb.worksheets.add(args.new_name);
        else if (act === "rename") getWs(args.sheet_name).name = args.new_name;
        else if (act === "delete") getWs(args.sheet_name).delete();
        else if (act === "activate") getWs(args.sheet_name).activate();
        await ctx.sync();
        return { action: act };
      }

      if (tool === "excel_manage_objects") {
        const ws = getWs(args.sheet);
        if (args.action === "list") {
          ws.charts.load("items/name");
          ws.tables.load("items/name");
          ws.pivotTables.load("items/name");
          await ctx.sync();
          return {
            charts: ws.charts.items.map((c, i) => ({ index: i, name: c.name })),
            tables: ws.tables.items.map((t, i) => ({ index: i, name: t.name })),
            pivot_tables: ws.pivotTables.items.map((p, i) => ({ index: i, name: p.name })),
          };
        }
        if (args.action === "add_chart") {
          const chart = ws.charts.add("ColumnClustered", ws.getRange(args.data_range), "Auto");
          if (args.title) chart.title.text = args.title;
          await ctx.sync();
          return { action: "add_chart" };
        }
        if (args.action === "add_table") {
          ws.tables.add(args.data_range, true);
          await ctx.sync();
          return { action: "add_table" };
        }
        if (args.action === "add_pivot") {
          wb.pivotTables.add(args.name || "PivotTable1", ws.getRange(args.data_range), ws.getRange(args.dest_cell || "F1"));
          await ctx.sync();
          return { action: "add_pivot" };
        }
        throw new Error(`Action '${args.action}' not supported on Office.js driver.`);
      }

      if (tool === "excel_screenshot") {
        const ws = getWs(args.sheet);
        const r = args.range_addr ? ws.getRange(args.range_addr) : ws.getUsedRange();
        const img = r.getImage();
        await ctx.sync();
        return { images: [{ base64: img.value, mime_type: "image/png" }] };
      }

      if (tool === "office_exec_com") {
        const fn = new Function("context", "Excel", "Office", `return (async () => { ${args.code} })();`);
        const val = await fn(ctx, Excel, Office);
        return { ok: true, result: val ?? null };
      }

      throw new Error(`Excel tool '${tool}' is not supported by Office.js driver yet.`);
    });
  }

  async function dispatch(host, tool, args) {
    if (host === "word") return runWordTool(tool, args);
    if (host === "powerpoint") return runPowerPointTool(tool, args);
    if (host === "excel") return runExcelTool(tool, args);
    throw new Error(`Unsupported host: ${host}`);
  }

  function connectWs(host, platform) {
    if (state.ws && (state.ws.readyState === WebSocket.OPEN || state.ws.readyState === WebSocket.CONNECTING)) return;
    const proto = window.location.protocol === "https:" ? "wss:" : "ws:";
    const ws = new WebSocket(`${proto}//${window.location.host}/ws/officejs`);
    state.ws = ws;

    ws.onopen = () => {
      ws.send(JSON.stringify({
        type: "hello",
        host,
        platform: platform || "unknown",
        document: Office.context?.document?.url || "",
        supported_sets: collectSupportedSets(),
      }));
    };

    ws.onmessage = async (ev) => {
      let msg;
      try { msg = JSON.parse(ev.data); } catch { return; }
      if (msg.type === "hello_ack") {
        state.connected = true;
        emitState();
        return;
      }
      if (msg.type === "rpc_request") {
        try {
          const result = await dispatch(host, msg.tool, msg.args || {});
          ws.send(JSON.stringify({ type: "rpc_response", id: msg.id, ok: true, result }));
        } catch (err) {
          ws.send(JSON.stringify({ type: "rpc_response", id: msg.id, ok: false, error: err?.message || String(err) }));
        }
      }
    };

    ws.onclose = () => {
      state.connected = false;
      emitState();
      clearTimeout(state.reconnectTimer);
      state.reconnectTimer = setTimeout(() => connectWs(host, platform), 3000);
    };
  }

  window.OfficeJsDriver = {
    init(onStateChange) {
      state.onStateChange = onStateChange;
      officeReady().then((info) => {
        const host = detectHostName(info?.host);
        if (!info || !host) return;
        state.host = host;
        state.platform = info?.platform || "unknown";
        emitState();
        connectWs(host, state.platform);
      });
    },
    // URL of the file this sidebar was opened in; "" if it was never saved or Office.js is missing.
    async documentUrl() {
      const timeout = new Promise((resolve) => setTimeout(resolve, 8000));
      await Promise.race([officeReady(), timeout]);
      return window.Office?.context?.document?.url || "";
    },
    getStatus() {
      return { connected: state.connected, host: state.host, platform: state.platform };
    },
  };
})();
