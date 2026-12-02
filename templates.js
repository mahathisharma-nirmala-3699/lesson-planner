/* Template readers/writers for Lesson Planner.
   Each loader returns a handler:
     { kind, items: Map<id, {where, text}>, listing, guide, normalizeId(id), build(fills) -> Promise<Blob>, mime }
   A fill is { id, mode: 'set' | 'append', text }. */
'use strict';

(function () {
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const S_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const XML_NS = 'http://www.w3.org/XML/1998/namespace';
  const MIME = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    csv: 'text/csv',
  };

  const kids = (el, ns, name) => [...el.childNodes].filter((c) => c.nodeType === 1 && c.namespaceURI === ns && c.localName === name);
  const parseXml = (xml, label) => {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('could not read ' + label);
    return doc;
  };
  const clip = (s, n) => (s.length > n ? s.slice(0, n) + '…' : s);

  /* ================= Word (.docx) ================= */
  async function loadDocx(buffer) {
    const zip = await JSZip.loadAsync(buffer);
    const PART_RE = /^word\/(document|header\d*|footer\d*)\.xml$/;
    const names = Object.keys(zip.files).filter((n) => PART_RE.test(n))
      .sort((a, b) => (a === 'word/document.xml' ? -1 : b === 'word/document.xml' ? 1 : a.localeCompare(b)));
    if (!names.includes('word/document.xml')) throw new Error('this doesn\'t look like a Word document');

    const parts = {}, paras = [];
    for (const name of names) {
      const doc = parseXml(await zip.file(name).async('string'), name);
      parts[name] = doc;
      const area = name === 'word/document.xml' ? 'body' : name.replace('word/', '').replace('.xml', '');
      const tables = [...doc.getElementsByTagNameNS(W_NS, 'tbl')];
      for (const p of doc.getElementsByTagNameNS(W_NS, 'p')) {
        const ctx = { area };
        const tc = closestW(p, 'tc');
        if (tc) {
          const tr = closestW(tc, 'tr'), tbl = closestW(tr, 'tbl');
          const rows = kids(tbl, W_NS, 'tr'), cells = kids(tr, W_NS, 'tc');
          const r = rows.indexOf(tr), c = cells.indexOf(tc);
          Object.assign(ctx, { table: tables.indexOf(tbl) + 1, row: r + 1, col: c + 1 });
          if (c > 0) ctx.rowLabel = cells.slice(0, c).map((x) => wText(x).trim()).filter(Boolean).join(' / ').slice(0, 80);
          if (r > 0) { const hc = kids(rows[0], W_NS, 'tc')[c]; if (hc) ctx.colHeader = wText(hc).trim().slice(0, 80); }
        }
        paras.push({ id: 'p' + paras.length, el: p, text: wText(p), ctx });
      }
    }

    const items = new Map();
    const lines = [];
    let emptyRun = 0;
    for (const p of paras) {
      const t = p.text.replace(/\s+$/, ''), c = p.ctx;
      if (!t && !c.table && c.area === 'body') { if (++emptyRun > 2) continue; } else emptyRun = 0;
      const where = [c.area !== 'body' ? c.area : null, c.table ? `table ${c.table} row ${c.row} col ${c.col}` : null,
        c.rowLabel ? `row label "${c.rowLabel}"` : null, c.colHeader ? `column "${c.colHeader}"` : null].filter(Boolean).join(', ');
      lines.push(`[${p.id}]${where ? ' (' + where + ')' : ''} ${t ? JSON.stringify(clip(t, 300)) : '(empty)'}`);
      const label = [c.rowLabel, c.colHeader].filter(Boolean).join(' · ') || (t ? clip(t.trim(), 60) : (c.table ? `Table ${c.table}, row ${c.row}, column ${c.col}` : 'Blank line'));
      items.set(p.id, { where: label + (c.area !== 'body' ? ' · ' + c.area.replace(/\d+$/, '') : ''), text: p.text, el: p.el });
    }

    return {
      kind: 'docx', mime: MIME.docx, items,
      listing: 'A Word document, listed paragraph by paragraph. Each line starts with [id]. Table cells show their table, row, column, the row\'s label and the column\'s header. "(empty)" is a blank paragraph waiting to be filled.\n\n' + lines.join('\n'),
      guide: '- For a table cell, fill the first empty paragraph of that cell.\n- Use "\\n" inside text for line breaks; start lines with "• " for bullet lists.',
      normalizeId: (id) => { const s = String(id).trim(); return /^\d+$/.test(s) ? 'p' + s : s; },
      async build(fills) {
        const fresh = await loadDocx(buffer); // start from a clean copy every time
        for (const f of fills) { const it = fresh.items.get(f.id); if (it && f.text) docxFill(it.el, f.mode, f.text); }
        const ser = new XMLSerializer();
        for (const [name, doc] of Object.entries(fresh._parts)) fresh._zip.file(name, ser.serializeToString(doc));
        return fresh._zip.generateAsync({ type: 'blob', mimeType: MIME.docx, compression: 'DEFLATE' });
      },
      _parts: parts, _zip: zip,
    };
  }

  function closestW(el, name) {
    for (let n = el.parentNode; n && n.nodeType === 1; n = n.parentNode) if (n.namespaceURI === W_NS && n.localName === name) return n;
    return null;
  }
  function wText(el) {
    let s = '';
    const walk = el.ownerDocument.createTreeWalker(el, NodeFilter.SHOW_ELEMENT);
    for (let n = walk.currentNode; n; n = walk.nextNode()) {
      if (n.namespaceURI !== W_NS) continue;
      if (n.localName === 't') s += n.textContent; else if (n.localName === 'tab') s += '\t'; else if (n.localName === 'br') s += '\n';
    }
    return s;
  }
  function wRun(doc, text, rPr) {
    const r = doc.createElementNS(W_NS, 'w:r');
    if (rPr) r.appendChild(rPr.cloneNode(true));
    text.split('\n').forEach((line, i) => {
      if (i) r.appendChild(doc.createElementNS(W_NS, 'w:br'));
      const t = doc.createElementNS(W_NS, 'w:t');
      t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
      t.textContent = line;
      r.appendChild(t);
    });
    return r;
  }
  function docxFill(p, mode, text) {
    const doc = p.ownerDocument;
    const runs = p.getElementsByTagNameNS(W_NS, 'r');
    if (mode === 'append') {
      const last = runs[runs.length - 1];
      let rPr = last && kids(last, W_NS, 'rPr')[0];
      if (rPr) { // labels are often bold/underlined, answers usually aren't (a guess)
        rPr = rPr.cloneNode(true);
        for (const tag of ['b', 'bCs', 'u']) kids(rPr, W_NS, tag).forEach((n) => rPr.removeChild(n));
      }
      const existing = wText(p);
      p.appendChild(wRun(doc, (!existing || /\s$/.test(existing) ? '' : ' ') + text, rPr));
    } else {
      const first = runs[0];
      let rPr = first && kids(first, W_NS, 'rPr')[0];
      if (!rPr) { const pPr = kids(p, W_NS, 'pPr')[0]; rPr = pPr && kids(pPr, W_NS, 'rPr')[0]; }
      [...p.childNodes].forEach((c) => { if (!(c.nodeType === 1 && c.namespaceURI === W_NS && c.localName === 'pPr')) p.removeChild(c); });
      p.appendChild(wRun(doc, text, rPr || null));
    }
  }

  /* ================= Shared spreadsheet helpers ================= */
  const colName = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  const colNum = (s) => [...s.toUpperCase()].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
  const splitRef = (ref) => { const m = /^([A-Z]+)(\d+)$/i.exec(ref); return m ? { col: colNum(m[1]), row: +m[2] } : null; };

  // grid: Map "r,c" -> { text, formula?, exists? }. Returns listing lines + item map entries.
  function describeGrid(prefix, grid, maxRow, maxCol, hidden, mergedSpan) {
    const lines = [], items = new Map();
    const get = (r, c) => grid.get(r + ',' + c);
    const textAt = (r, c) => (get(r, c)?.text || '').trim();
    let blankRun = 0;
    for (let r = 1; r <= maxRow; r++) {
      let rowHasAny = false;
      for (let c = 1; c <= maxCol; c++) if (get(r, c)) { rowHasAny = true; break; }
      if (!rowHasAny) { if (++blankRun <= 1) lines.push(`Row ${r}: (blank row)`); continue; }
      blankRun = 0;
      const cells = [];
      for (let c = 1; c <= maxCol; c++) {
        const key = r + ',' + c;
        if (hidden.has(key)) continue;
        const cell = get(r, c), ref = colName(c) + r, id = prefix + ref;
        const span = mergedSpan.get(key);
        const refShow = span ? `${ref}:${span}` : ref;
        if (cell?.formula) { cells.push(`${refShow}=(formula, don't fill)`); continue; }
        const t = cell?.text ?? '';
        cells.push(`[${id}]${span ? ' (merged ' + refShow + ')' : ''}=${t.trim() ? JSON.stringify(clip(t, 200)) : '(empty)'}`);
        // context for the review screen
        let rowLabel = '', colHeader = '';
        for (let cc = c - 1; cc >= 1 && !rowLabel; cc--) rowLabel = textAt(r, cc);
        for (let rr = r - 1; rr >= 1 && !colHeader; rr--) colHeader = textAt(rr, c);
        const where = [rowLabel, colHeader].filter(Boolean).map((s) => clip(s, 40)).join(' · ') || (t.trim() ? clip(t.trim(), 40) : '');
        items.set(id, { where: (where ? where + ' · ' : '') + ref, text: t, row: r, col: c });
      }
      lines.push(`Row ${r}: ` + cells.join(' | '));
    }
    return { lines, items };
  }

  /* ================= Excel (.xlsx) ================= */
  async function loadXlsx(buffer) {
    const zip = await JSZip.loadAsync(buffer);
    const wbFile = zip.file('xl/workbook.xml');
    if (!wbFile) throw new Error('this doesn\'t look like an Excel .xlsx file');
    const wb = parseXml(await wbFile.async('string'), 'workbook');
    const rels = parseXml(await zip.file('xl/_rels/workbook.xml.rels').async('string'), 'workbook rels');
    const relTarget = {};
    for (const r of rels.getElementsByTagNameNS(PKG_REL_NS, 'Relationship')) relTarget[r.getAttribute('Id')] = r.getAttribute('Target');

    let sst = [];
    const sstFile = zip.file('xl/sharedStrings.xml');
    if (sstFile) {
      const sdoc = parseXml(await sstFile.async('string'), 'shared strings');
      sst = kids(sdoc.documentElement, S_NS, 'si').map((si) => [...si.getElementsByTagNameNS(S_NS, 't')]
        .filter((t) => !closestS(t, 'rPh')).map((t) => t.textContent).join(''));
    }

    const sheetEls = [...wb.getElementsByTagNameNS(S_NS, 'sheet')];
    const visible = sheetEls.filter((s) => (s.getAttribute('state') || 'visible') === 'visible');
    const sheets = [];
    const items = new Map();
    const listingParts = [];
    for (const s of visible) {
      const name = s.getAttribute('name');
      let target = relTarget[s.getAttributeNS(R_NS, 'id')] || '';
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
      const f = zip.file(path);
      if (!f) continue;
      const doc = parseXml(await f.async('string'), name);
      const grid = new Map();
      let maxRow = 0, maxCol = 0;
      for (const c of doc.getElementsByTagNameNS(S_NS, 'c')) {
        const ref = splitRef(c.getAttribute('r') || '');
        if (!ref) continue;
        const t = c.getAttribute('t');
        const v = kids(c, S_NS, 'v')[0]?.textContent ?? '';
        const formula = kids(c, S_NS, 'f').length > 0;
        let text = '';
        if (t === 's') text = sst[+v] ?? '';
        else if (t === 'inlineStr') text = [...c.getElementsByTagNameNS(S_NS, 't')].map((x) => x.textContent).join('');
        else text = v;
        grid.set(ref.row + ',' + ref.col, { text, formula });
        maxRow = Math.max(maxRow, ref.row); maxCol = Math.max(maxCol, ref.col);
      }
      // merged cells: only the top-left cell holds a value
      const hidden = new Set(), mergedSpan = new Map(), redirect = new Map();
      for (const m of doc.getElementsByTagNameNS(S_NS, 'mergeCell')) {
        const [a, b] = (m.getAttribute('ref') || '').split(':');
        const A = splitRef(a || ''), B = splitRef(b || a || '');
        if (!A || !B) continue;
        mergedSpan.set(A.row + ',' + A.col, colName(B.col) + B.row);
        for (let r = A.row; r <= B.row; r++) for (let c = A.col; c <= B.col; c++) {
          if (r === A.row && c === A.col) continue;
          hidden.add(r + ',' + c); redirect.set(colName(c) + r, colName(A.col) + A.row);
        }
        maxRow = Math.max(maxRow, B.row); maxCol = Math.max(maxCol, B.col);
      }
      maxRow = Math.min(maxRow, 200); maxCol = Math.min(maxCol, 40); // keep the prompt a sane size
      const prefix = name + '!';
      const d = describeGrid(prefix, grid, maxRow, maxCol, hidden, mergedSpan);
      for (const [id, it] of d.items) items.set(id, { ...it, sheet: name });
      listingParts.push(`=== Sheet "${name}" ===\n` + d.lines.join('\n'));
      sheets.push({ name, path, redirect, grid });
    }
    if (!sheets.length) throw new Error('no visible sheets found');

    const single = sheets.length === 1 ? sheets[0].name : null;
    const normalizeId = (id) => {
      let s = String(id).trim().replace(/^\[|\]$/g, '');
      let sheet = single, ref = s;
      const bang = s.lastIndexOf('!');
      if (bang >= 0) { sheet = s.slice(0, bang).replace(/^'|'$/g, ''); ref = s.slice(bang + 1); }
      ref = ref.toUpperCase().replace(/\$/g, '').split(':')[0];
      const sh = sheets.find((x) => x.name === sheet);
      if (sh && sh.redirect.has(ref)) ref = sh.redirect.get(ref);
      return sheet + '!' + ref;
    };

    const plan = detectPlan(sheets[0]);
    return {
      kind: 'xlsx', mime: MIME.xlsx, items, normalizeId, plan,
      buildPlan: plan ? (data) => buildXlsxPlan(buffer, sheets[0], plan, data) : null,
      listing: 'An Excel workbook, listed row by row. Each fillable cell is shown as [Sheet!Cell]=value; "(empty)" is a blank cell waiting to be filled. Merged cells are shown once with their range.\n\n' + listingParts.join('\n\n'),
      guide: '- Fill the empty cells next to or under each label (for example the cell to the right of "Objective", or under a day-of-week header).\n- Never overwrite a label or header cell. Never fill a formula cell.\n- Use "\\n" for line breaks inside a cell; start lines with "• " for bullet lists.',
      async build(fills) {
        const z = await JSZip.loadAsync(buffer);
        const docs = {};
        for (const f of fills) {
          const it = items.get(f.id);
          if (!it || !f.text) continue;
          const sh = sheets.find((x) => x.name === it.sheet);
          docs[sh.path] ||= parseXml(await z.file(sh.path).async('string'), sh.name);
          const value = f.mode === 'append' && it.text.trim() ? it.text.replace(/\s*$/, ' ') + f.text : f.text;
          xlsxSetCell(docs[sh.path], it.row, it.col, value);
        }
        const ser = new XMLSerializer();
        for (const [path, doc] of Object.entries(docs)) z.file(path, ser.serializeToString(doc));
        // Ask Excel to recalculate formulas when the file opens.
        const wbDoc = parseXml(await z.file('xl/workbook.xml').async('string'), 'workbook');
        let calc = wbDoc.getElementsByTagNameNS(S_NS, 'calcPr')[0];
        if (!calc) { calc = wbDoc.createElementNS(S_NS, 'calcPr'); wbDoc.documentElement.appendChild(calc); }
        calc.setAttribute('fullCalcOnLoad', '1');
        z.file('xl/workbook.xml', ser.serializeToString(wbDoc));
        return z.generateAsync({ type: 'blob', mimeType: MIME.xlsx, compression: 'DEFLATE' });
      },
    };
  }

  function closestS(el, name) {
    for (let n = el.parentNode; n && n.nodeType === 1; n = n.parentNode) if (n.namespaceURI === S_NS && n.localName === name) return n;
    return null;
  }

  function xlsxSetCell(doc, row, col, text) {
    const sheetData = doc.getElementsByTagNameNS(S_NS, 'sheetData')[0];
    const ref = colName(col) + row;
    // find or create the row, keeping rows in order
    let rowEl = kids(sheetData, S_NS, 'row').find((r) => +r.getAttribute('r') === row);
    if (!rowEl) {
      rowEl = doc.createElementNS(S_NS, 'row');
      rowEl.setAttribute('r', String(row));
      const after = kids(sheetData, S_NS, 'row').find((r) => +r.getAttribute('r') > row);
      sheetData.insertBefore(rowEl, after || null);
    }
    rowEl.removeAttribute('spans'); // optional hint; drop it so it can't be wrong
    // find or create the cell, keeping cells in column order
    let c = kids(rowEl, S_NS, 'c').find((x) => x.getAttribute('r') === ref);
    if (!c) {
      c = doc.createElementNS(S_NS, 'c');
      c.setAttribute('r', ref);
      const after = kids(rowEl, S_NS, 'c').find((x) => (splitRef(x.getAttribute('r') || '')?.col || 0) > col);
      rowEl.insertBefore(c, after || null);
      // inherit the row's or column's style if the cell had none (keeps borders on blank template boxes)
      if (rowEl.getAttribute('customFormat') === '1' && rowEl.getAttribute('s')) c.setAttribute('s', rowEl.getAttribute('s'));
    }
    while (c.firstChild) c.removeChild(c.firstChild);
    c.setAttribute('t', 'inlineStr');
    const is = doc.createElementNS(S_NS, 'is');
    const t = doc.createElementNS(S_NS, 't');
    t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    t.textContent = text;
    is.appendChild(t);
    c.appendChild(is);
  }

  /* ================= Lesson-plan grid (Excel) =================
     Detects a sheet laid out like: heading rows (school logo, title with academic year,
     SUBJECT / LESSON / DATE labels), then one row of section headers, then one tall row
     where each section's content goes. Pictures go in the row under the content. */
  const DRAW_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

  function detectPlan(sheet) {
    if (!sheet) return null;
    const g = sheet.grid;
    const textAt = (r, c) => (g.get(r + ',' + c)?.text || '').trim();
    let headerRow = 0, sections = [];
    for (let r = 1; r <= 20 && !headerRow; r++) {
      const cells = [];
      for (let c = 1; c <= 30; c++) { const t = textAt(r, c); if (t && !g.get(r + ',' + c)?.formula) cells.push({ col: c, title: t }); }
      if (cells.length >= 4) { headerRow = r; sections = cells; }
    }
    if (!headerRow) return null;
    const meta = {};
    const free = [];
    for (let r = 1; r < headerRow; r++) for (let c = 1; c <= 30; c++) {
      const t = textAt(r, c);
      const ref = { row: r, col: c, text: t };
      if (!t) { if (g.has(r + ',' + c)) free.push(ref); continue; }
      if (/(20\d\d)\s*[-–]\s*(\d{2,4})/.test(t) && !meta.year) meta.year = ref;
      else if (/subject/i.test(t) && !meta.subject) meta.subject = ref;
      else if (/lesson|topic/i.test(t) && !meta.lesson) meta.lesson = ref;
      else if (/date/i.test(t) && !meta.date) meta.date = ref;
      else if (/class|grade/i.test(t) && !meta.klass) meta.klass = ref;
    }
    if (!meta.klass) {
      // No CLASS label in the template: use the first empty cell on the SUBJECT/LESSON row, right of the lesson.
      const anchor = meta.lesson || meta.subject || meta.date;
      if (anchor) {
        const right = free.filter((f) => f.row === anchor.row && f.col > anchor.col).sort((a, b) => a.col - b.col);
        const used = new Set(Object.values(meta).map((m) => m.row + ',' + m.col));
        const pick = right.find((f) => !used.has(f.row + ',' + f.col));
        if (pick) meta.klass = { ...pick, created: true };
      }
    }
    return {
      sheet: sheet.name, headerRow, contentRow: headerRow + 1, imageRow: headerRow + 2,
      sections: sections.map((s) => ({ ...s, letter: colName(s.col) })), meta,
    };
  }

  async function buildXlsxPlan(buffer, sheet, planIn, data) {
    let plan = planIn;
    const z = await JSZip.loadAsync(buffer);
    const ser = new XMLSerializer();
    const doc = parseXml(await z.file(sheet.path).async('string'), sheet.name);
    const stylesDoc = z.file('xl/styles.xml') ? parseXml(await z.file('xl/styles.xml').async('string'), 'styles') : null;
    const d = data.details || {};
    const m = plan.meta;

    // ---- heading fields ----
    const afterLabel = (label, value) => {
      const base = label.replace(/[_\s]+$/, '').replace(/[:：]\s*_*\s*$/, '').trim();
      return value ? `${base} : ${value}` : label;
    };
    if (m.year && d.year) xlsxSetCell(doc, m.year.row, m.year.col, m.year.text.replace(/(20\d\d)\s*[-–]\s*(\d{2,4})/, d.year));
    if (m.subject && d.subject) xlsxSetCell(doc, m.subject.row, m.subject.col, afterLabel(m.subject.text, d.subject));
    if (m.lesson && d.lesson) xlsxSetCell(doc, m.lesson.row, m.lesson.col, afterLabel(m.lesson.text, d.lesson));
    if (m.date && d.date) xlsxSetCell(doc, m.date.row, m.date.col, afterLabel(m.date.text, d.date));
    if (m.klass && d.klass) {
      if (m.klass.created) {
        xlsxSetCell(doc, m.klass.row, m.klass.col, 'CLASS : ' + d.klass);
        const styleFrom = m.lesson || m.subject;
        const src = styleFrom && findCell(doc, styleFrom.row, styleFrom.col);
        const dst = findCell(doc, m.klass.row, m.klass.col);
        if (src && dst && src.getAttribute('s')) dst.setAttribute('s', src.getAttribute('s'));
      } else xlsxSetCell(doc, m.klass.row, m.klass.col, afterLabel(m.klass.text, d.klass));
    }

    // ---- section content: each section is a column; each entry goes in its own row (cell) ----
    const cellStyle = makeStyleCloner(stylesDoc);
    const colWidths = readColWidths(doc);
    const rowLines = new Map(); // row -> most wrapped lines in any cell of that row
    let usedRows = 0;
    for (const s of plan.sections) {
      let entries = data.sections?.[s.letter] || [];
      if (typeof entries === 'string') entries = entries.split(/\n\s*\n/);
      entries = entries.map((t) => String(t).trim()).filter(Boolean);
      const cpl = Math.max(8, Math.floor((colWidths(s.col) || 14) * 1.15)); // rough characters per line
      entries.forEach((text, i) => {
        const r = plan.contentRow + i;
        xlsxSetCell(doc, r, s.col, text);
        const c = findCell(doc, r, s.col);
        c.setAttribute('s', String(cellStyle(+(c.getAttribute('s') || 0))));
        const lines = text.split('\n').reduce((n, l) => n + Math.max(1, Math.ceil(l.length / cpl)), 0);
        rowLines.set(r, Math.max(rowLines.get(r) || 0, lines));
      });
      usedRows = Math.max(usedRows, entries.length);
    }
    for (const [r, lines] of rowLines) {
      const row = ensureRow(doc, r);
      row.setAttribute('ht', String(Math.max(30, Math.ceil(lines * 13 + 8))));
      row.setAttribute('customHeight', '1');
    }
    plan = { ...plan, imageRow: plan.contentRow + Math.max(1, usedRows) }; // pictures go in the row after the content

    // ---- pictures ----
    await placePictures(z, doc, sheet, plan, data.images || {}, colWidths);

    z.file(sheet.path, ser.serializeToString(doc));
    if (stylesDoc) z.file('xl/styles.xml', ser.serializeToString(stylesDoc));
    return z.generateAsync({ type: 'blob', mimeType: MIME.xlsx, compression: 'DEFLATE' });
  }

  function findCell(doc, row, col) {
    const ref = colName(col) + row;
    return [...doc.getElementsByTagNameNS(S_NS, 'c')].find((c) => c.getAttribute('r') === ref) || null;
  }
  function ensureRow(doc, row) {
    const sheetData = doc.getElementsByTagNameNS(S_NS, 'sheetData')[0];
    let el = kids(sheetData, S_NS, 'row').find((r) => +r.getAttribute('r') === row);
    if (!el) {
      el = doc.createElementNS(S_NS, 'row');
      el.setAttribute('r', String(row));
      sheetData.insertBefore(el, kids(sheetData, S_NS, 'row').find((r) => +r.getAttribute('r') > row) || null);
    }
    return el;
  }
  function readColWidths(doc) {
    const cols = [...doc.getElementsByTagNameNS(S_NS, 'col')];
    const fmt = doc.getElementsByTagNameNS(S_NS, 'sheetFormatPr')[0];
    const def = +(fmt?.getAttribute('defaultColWidth') || 8.43);
    return (c) => { const x = cols.find((k) => +k.getAttribute('min') <= c && c <= +k.getAttribute('max')); return x ? +x.getAttribute('width') : def; };
  }
  // Returns a function: style index -> index of a copy with wrap text on, aligned top-left.
  function makeStyleCloner(stylesDoc) {
    const cache = new Map();
    return (idx) => {
      if (!stylesDoc) return idx;
      if (cache.has(idx)) return cache.get(idx);
      const xfs = stylesDoc.getElementsByTagNameNS(S_NS, 'cellXfs')[0];
      const list = kids(xfs, S_NS, 'xf');
      const src = list[idx] || list[0];
      const xf = src.cloneNode(true);
      let al = kids(xf, S_NS, 'alignment')[0];
      if (!al) { al = stylesDoc.createElementNS(S_NS, 'alignment'); xf.insertBefore(al, xf.firstChild); }
      al.setAttribute('wrapText', '1'); al.setAttribute('vertical', 'top'); al.setAttribute('horizontal', 'left');
      xf.setAttribute('applyAlignment', '1');
      const bid = thinBorderId(stylesDoc);
      if (bid != null) { xf.setAttribute('borderId', String(bid)); xf.setAttribute('applyBorder', '1'); }
      xfs.appendChild(xf);
      xfs.setAttribute('count', String(list.length + 1));
      cache.set(idx, list.length);
      return list.length;
    };
  }

  const thinBorderCache = new WeakMap();
  function thinBorderId(stylesDoc) {
    if (thinBorderCache.has(stylesDoc)) return thinBorderCache.get(stylesDoc);
    const borders = stylesDoc.getElementsByTagNameNS(S_NS, 'borders')[0];
    if (!borders) return null;
    const b = stylesDoc.createElementNS(S_NS, 'border');
    for (const side of ['left', 'right', 'top', 'bottom']) {
      const e = stylesDoc.createElementNS(S_NS, side);
      e.setAttribute('style', 'thin');
      const c = stylesDoc.createElementNS(S_NS, 'color'); c.setAttribute('auto', '1'); e.appendChild(c);
      b.appendChild(e);
    }
    b.appendChild(stylesDoc.createElementNS(S_NS, 'diagonal'));
    const id = kids(borders, S_NS, 'border').length;
    borders.appendChild(b);
    borders.setAttribute('count', String(id + 1));
    thinBorderCache.set(stylesDoc, id);
    return id;
  }
  const relsPathFor = (path) => path.replace(/([^/]+)$/, '_rels/$1.rels');
  const resolveRel = (fromPath, target) => {
    if (target.startsWith('/')) return target.slice(1);
    const parts = fromPath.split('/').slice(0, -1);
    for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
    return parts.join('/');
  };
  const EMU = 9525; // per pixel

  async function placePictures(z, doc, sheet, plan, images, colWidths) {
    const ser = new XMLSerializer();
    const ctPath = '[Content_Types].xml';
    const ct = parseXml(await z.file(ctPath).async('string'), 'content types');
    const sheetRelsPath = relsPathFor(sheet.path);
    let sheetRels = z.file(sheetRelsPath) ? parseXml(await z.file(sheetRelsPath).async('string'), 'sheet rels')
      : parseXml(`<Relationships xmlns="${PKG_REL_NS}"/>`, 'rels');

    // Find or create the sheet's drawing part.
    let drawingPath = null;
    const drawingEl = doc.getElementsByTagNameNS(S_NS, 'drawing')[0];
    if (drawingEl) {
      const rid = drawingEl.getAttributeNS(R_NS, 'id');
      const rel = [...sheetRels.getElementsByTagNameNS(PKG_REL_NS, 'Relationship')].find((r) => r.getAttribute('Id') === rid);
      if (rel) drawingPath = resolveRel(sheet.path, rel.getAttribute('Target'));
    }
    const entries = Object.entries(images).filter(([, im]) => im && im.bytes);
    let dr;
    if (drawingPath && z.file(drawingPath)) dr = parseXml(await z.file(drawingPath).async('string'), 'drawing');
    else {
      if (!entries.length) return;
      let n = 1; while (z.file(`xl/drawings/drawing${n}.xml`)) n++;
      drawingPath = `xl/drawings/drawing${n}.xml`;
      dr = parseXml(`<xdr:wsDr xmlns:xdr="${DRAW_NS}" xmlns:a="${A_NS}"/>`, 'drawing');
      const rid = 'rIdLpDrawing';
      const rel = sheetRels.createElementNS(PKG_REL_NS, 'Relationship');
      rel.setAttribute('Id', rid);
      rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing');
      rel.setAttribute('Target', '../drawings/' + drawingPath.split('/').pop());
      sheetRels.documentElement.appendChild(rel);
      const el = doc.createElementNS(S_NS, 'drawing');
      el.setAttributeNS(R_NS, 'r:id', rid);
      const before = ['legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst']
        .map((n) => doc.getElementsByTagNameNS(S_NS, n)[0]).find(Boolean);
      doc.documentElement.insertBefore(el, before || null);
      const ov = ct.createElementNS(CT_NS, 'Override');
      ov.setAttribute('PartName', '/' + drawingPath);
      ov.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.drawing+xml');
      ct.documentElement.appendChild(ov);
      z.file(sheetRelsPath, ser.serializeToString(sheetRels));
    }

    // Remove pictures that belong to an old lesson (anything anchored at or below the section headers).
    // The school heading pictures above the headers are kept.
    for (const a of [...dr.documentElement.childNodes]) {
      if (a.nodeType !== 1) continue;
      const from = a.getElementsByTagNameNS(DRAW_NS, 'from')[0];
      const row = from ? +(from.getElementsByTagNameNS(DRAW_NS, 'row')[0]?.textContent || 0) : 0;
      if (row >= plan.headerRow - 1) dr.documentElement.removeChild(a);
    }
    if (!entries.length) { z.file(drawingPath, ser.serializeToString(dr)); z.file(ctPath, ser.serializeToString(ct)); return; }

    const drRelsPath = relsPathFor(drawingPath);
    const drRels = z.file(drRelsPath) ? parseXml(await z.file(drRelsPath).async('string'), 'drawing rels')
      : parseXml(`<Relationships xmlns="${PKG_REL_NS}"/>`, 'rels');
    const ensureDefault = (ext, type) => {
      if ([...ct.getElementsByTagNameNS(CT_NS, 'Default')].some((d) => d.getAttribute('Extension').toLowerCase() === ext)) return;
      const d = ct.createElementNS(CT_NS, 'Default'); d.setAttribute('Extension', ext); d.setAttribute('ContentType', type);
      ct.documentElement.insertBefore(d, ct.documentElement.firstChild);
    };
    let maxId = 1;
    for (const c of dr.getElementsByTagNameNS(DRAW_NS, 'cNvPr')) maxId = Math.max(maxId, +c.getAttribute('id') || 0);

    let tallest = 0;
    const sec = new Map(plan.sections.map((s) => [s.letter, s]));
    let n = 0;
    for (const [letter, im] of entries) {
      const s = sec.get(letter);
      if (!s) continue;
      n++;
      const ext = im.mime === 'image/png' ? 'png' : 'jpeg';
      ensureDefault(ext, ext === 'png' ? 'image/png' : 'image/jpeg');
      const media = `xl/media/lp_${Date.now().toString(36)}_${n}.${ext}`;
      z.file(media, im.bytes);
      const rid = 'rIdLp' + n;
      const rel = drRels.createElementNS(PKG_REL_NS, 'Relationship');
      rel.setAttribute('Id', rid);
      rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image');
      rel.setAttribute('Target', '../media/' + media.split('/').pop());
      drRels.documentElement.appendChild(rel);

      // Fit inside the column, at most 220px tall.
      const colPx = Math.floor((colWidths(s.col) || 14) * 7 + 5) - 12;
      const scale = Math.min(colPx / im.width, 220 / im.height, 1);
      const w = Math.max(20, Math.round(im.width * scale)), h = Math.max(20, Math.round(im.height * scale));
      tallest = Math.max(tallest, h);
      const off = Math.max(0, Math.round((colPx + 12 - w) / 2));
      const xml = `<xdr:oneCellAnchor xmlns:xdr="${DRAW_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}">` +
        `<xdr:from><xdr:col>${s.col - 1}</xdr:col><xdr:colOff>${off * EMU}</xdr:colOff><xdr:row>${plan.imageRow - 1}</xdr:row><xdr:rowOff>${6 * EMU}</xdr:rowOff></xdr:from>` +
        `<xdr:ext cx="${w * EMU}" cy="${h * EMU}"/>` +
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${++maxId}" name="Lesson picture ${n}" descr="${escapeAttr(im.caption || '')}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
        `<xdr:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
        `<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
      const frag = parseXml(xml, 'picture');
      dr.documentElement.appendChild(dr.importNode(frag.documentElement, true));
    }
    if (tallest) {
      const row = ensureRow(doc, plan.imageRow);
      row.setAttribute('ht', String(Math.ceil(tallest * 0.75 + 10)));
      row.setAttribute('customHeight', '1');
    }
    z.file(drawingPath, ser.serializeToString(dr));
    z.file(drRelsPath, ser.serializeToString(drRels));
    z.file(ctPath, ser.serializeToString(ct));
  }
  const escapeAttr = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  /* ================= CSV ================= */
  function parseCsv(text, delim) {
    const rows = [];
    let row = [], field = '', i = 0, q = false;
    while (i < text.length) {
      const ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i += 2; continue; } q = false; i++; continue; }
        field += ch; i++; continue;
      }
      if (ch === '"' && field === '') { q = true; i++; continue; }
      if (ch === delim) { row.push(field); field = ''; i++; continue; }
      if (ch === '\r' || ch === '\n') {
        row.push(field); rows.push(row); row = []; field = '';
        i += ch === '\r' && text[i + 1] === '\n' ? 2 : 1; continue;
      }
      field += ch; i++;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    return rows;
  }

  async function loadCsv(buffer) {
    let text = new TextDecoder('utf-8').decode(buffer);
    const bom = text.charCodeAt(0) === 0xfeff;
    if (bom) text = text.slice(1);
    const firstLine = text.split(/\r?\n/)[0] || '';
    const delim = [',', ';', '\t'].sort((a, b) => firstLine.split(b).length - firstLine.split(a).length)[0];
    const eol = /\r\n/.test(text) ? '\r\n' : '\n';
    const rows = parseCsv(text, delim);
    const grid = new Map();
    let maxCol = 0;
    rows.forEach((r, ri) => { r.forEach((v, ci) => grid.set((ri + 1) + ',' + (ci + 1), { text: v })); maxCol = Math.max(maxCol, r.length); });
    const d = describeGrid('', grid, rows.length, maxCol, new Set(), new Map());

    return {
      kind: 'csv', mime: MIME.csv, items: d.items,
      normalizeId: (id) => String(id).trim().replace(/^\[|\]$/g, '').replace(/^.*!/, '').replace(/\$/g, '').toUpperCase(),
      listing: 'A CSV spreadsheet, listed row by row. Each cell is shown as [Cell]=value; "(empty)" is a blank cell waiting to be filled.\n\n' + d.lines.join('\n'),
      guide: '- Fill the empty cells next to or under each label.\n- Never overwrite a label or header cell.\n- Keep each cell to plain text; use "\\n" only if a line break is really needed.',
      async build(fills) {
        const out = rows.map((r) => r.slice());
        for (const f of fills) {
          const it = d.items.get(f.id);
          if (!it || !f.text) continue;
          const r = out[it.row - 1] || (out[it.row - 1] = []);
          while (r.length < it.col) r.push('');
          r[it.col - 1] = f.mode === 'append' && it.text.trim() ? it.text.replace(/\s*$/, ' ') + f.text : f.text;
        }
        const width = Math.max(...out.map((r) => r.length));
        const enc = (v) => (/[",\r\n;\t]/.test(v) || v.includes(delim) ? '"' + v.replace(/"/g, '""') + '"' : v);
        const body = out.map((r) => { const x = r.slice(); while (x.length < width) x.push(''); return x.map(enc).join(delim); }).join(eol) + eol;
        return new Blob([(bom ? '﻿' : '') + body], { type: MIME.csv });
      },
    };
  }

  /* ================= entry point ================= */
  function kindOf(name) {
    const m = /\.([a-z0-9]+)$/i.exec(name || '');
    return m ? m[1].toLowerCase() : '';
  }
  async function load(name, buffer) {
    const k = kindOf(name);
    if (k === 'xlsx' || k === 'xlsm') return loadXlsx(buffer);
    if (k === 'csv') return loadCsv(buffer);
    if (k === 'docx') return loadDocx(buffer);
    if (k === 'xls') throw new Error('this is an old-style .xls file. In Excel, use File > Save As and pick "Excel Workbook (.xlsx)".');
    if (k === 'numbers') throw new Error('this is a Numbers file. In Numbers, use Share > Export > Excel, then pick that file.');
    throw new Error('please pick an Excel (.xlsx), CSV (.csv) or Word (.docx) file.');
  }

  window.Templates = { load, kindOf, _parseCsv: parseCsv };
})();
