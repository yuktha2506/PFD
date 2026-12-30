/* Reads and writes .xlsx using ExcelJS. ExcelJS does not read page breaks or write column breaks,
   so those are handled directly in the sheet XML with JSZip. */
(function (root) {
  'use strict';
  const M = root.MOP;
  const INDEXED = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ');

  function themeColors(xml) {
    const at = t => { const m = new RegExp(`<a:${t}>.*?(?:lastClr|srgbClr val)="([0-9A-Fa-f]{6})"`, 's').exec(xml || ''); return m ? m[1] : '000000'; };
    return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(at);
  }
  function tinted(hex, tint) {
    if (!tint) return hex;
    // Mixing toward white/black equals Excel's lightness tint closely enough to be indistinguishable.
    return [0, 2, 4].map(i => { const v = parseInt(hex.substr(i, 2), 16); return Math.round(tint > 0 ? v + (255 - v) * tint : v * (1 + tint)).toString(16).padStart(2, '0'); }).join('').toUpperCase();
  }
  function fixColors(o, theme) {
    if (!o || typeof o !== 'object') return o;
    if (Array.isArray(o)) return o.map(x => fixColors(x, theme));
    const out = {};
    for (const [k, v] of Object.entries(o)) {
      if (/color$/i.test(k) && v && typeof v === 'object') {
        const hex = v.argb ? v.argb.slice(-6) : v.theme != null ? tinted(theme[v.theme] || '000000', v.tint) : v.indexed >= 8 && v.indexed < 64 ? INDEXED[v.indexed - 8] : null;
        if (hex) out[k] = { argb: 'FF' + hex };
      } else out[k] = fixColors(v, theme);
    }
    return out;
  }
  const serial = d => d.getTime() / 864e5 + 25569;
  function plain(v) {
    if (v == null) return null;
    if (v instanceof Date) return serial(v);
    if (typeof v !== 'object') return v;
    if (v.richText) return v.richText.map(x => x.text).join('');
    if (v.error) return v.error;
    if (v.text != null) return plain(v.text);
    return null;
  }
  async function readBreaks(zip) {
    const text = async p => (zip.file(p) ? zip.file(p).async('string') : '');
    const wb = await text('xl/workbook.xml'), rels = await text('xl/_rels/workbook.xml.rels'), out = [];
    for (const m of wb.matchAll(/<sheet\b[^>]*?\br:id="([^"]+)"/g)) {
      const rel = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map(x => x[0]).find(x => x.includes(`Id="${m[1]}"`)) || '';
      const target = (/Target="([^"]+)"/.exec(rel) || [])[1] || '';
      const xml = await text(target[0] === '/' ? target.slice(1) : 'xl/' + target);
      const ids = tag => [...((new RegExp(`<${tag}\\b.*?</${tag}>`, 's').exec(xml) || [''])[0]).matchAll(/<brk\b[^>]*?\bid="(\d+)"/g)].map(x => +x[1]);
      out.push({ rows: ids('rowBreaks'), cols: ids('colBreaks') });
    }
    return out;
  }
  const bytesToB64 = b => { b = new Uint8Array(b); let s = ''; for (let i = 0; i < b.length; i += 8192) s += String.fromCharCode.apply(null, b.subarray(i, i + 8192)); return btoa(s); };

  M.readExcel = async function (buffer, file) {
    const wb = new root.ExcelJS.Workbook();
    await wb.xlsx.load(buffer);
    const source = await root.JSZip.loadAsync(buffer), breaks = await readBreaks(source);
    const theme = themeColors(wb._themes && String(wb._themes.theme1));
    const book = { file, styles: [{}], sheets: [] }, media = {}, seen = new Map([['{}', 0]]);
    const styleOf = st => { const f = fixColors(M.clone(st || {}), theme), k = JSON.stringify(f); if (!seen.has(k)) seen.set(k, book.styles.push(f) - 1); return seen.get(k); };
    wb.worksheets.forEach((ws, si) => {
      const ps = ws.pageSetup || {}, titles = /^\$?(\d+):\$?(\d+)$/.exec(ps.printTitlesRow || ''), sides = /^\$?([A-Z]+):\$?([A-Z]+)$/.exec(ps.printTitlesColumn || '');
      let R = 0, C = 0;
      ws.eachRow({ includeEmpty: true }, (row, r) => row.eachCell({ includeEmpty: true }, (c, i) => {
        const b = c.style.border || {}, f = c.style.fill;
        if (c.value != null || b.left || b.right || b.top || b.bottom || (f && f.pattern && f.pattern !== 'none')) { R = Math.max(R, r); C = Math.max(C, i); }
      }));
      // Borders far outside the print area are left out, unless there is something written there.
      const area = /^\$?([A-Z]+)\$?\d+:\$?([A-Z]+)\$?(\d+)$/.exec(ps.printArea || '');
      if (area) {
        let r0 = +area[3], c0 = M.colIndex(area[2]) + 1;
        ws.eachRow({ includeEmpty: false }, (row, r) => row.eachCell({ includeEmpty: false }, (c, i) => { if (c.value != null) { r0 = Math.max(r0, r); c0 = Math.max(c0, i); } }));
        R = Math.min(R, r0); C = Math.min(C, c0);
      }
      R = Math.max(R, 1); C = Math.max(C, 1); const beyond = area && (+area[3] < R || M.colIndex(area[2]) + 1 < C) ? [Math.min(R, +area[3]), Math.min(C, M.colIndex(area[2]) + 1)] : null;
      const sh = {
        name: ws.name, hidden: ws.state !== 'visible', rows: [], cols: [], merges: [], images: [],
        titleRows: titles && +titles[1] === 1 ? Math.min(+titles[2], R) : 0, titleCols: sides && sides[1] === 'A' ? M.colIndex(sides[2]) + 1 : 0,
        landscape: ps.orientation === 'landscape', paper: ps.paperSize === 8 ? 8 : 9,
        margins: Object.assign({ left: .7, right: .7, top: .75, bottom: .75, header: .3, footer: .3 }, ps.margins)
      };
      // Page footer. The register forms print "Format No.: / Rev No.:" there; those two become fill-in boxes.
      const hf = ws.headerFooter || {}, form = /^&R(?:&\d+)?\s*Format No\.?\s*[:;][ \t]*([^\n]*?)[ \t]*\r?\n\s*Rev No\.?\s*:\s*(.*?)\s*$/s.exec(hf.oddFooter || '');
      const left = /^&L(?:(.*?)\s*;\s*)?Rev:\s*(.*?)\s*&R&P of &N$/s.exec(hf.oddFooter || ''); // "F/MR/34; Rev:00" on the left, page number on the right
      if (left) sh.foot = { format: (left[1] || '').trim().replace(/&&/g, '&'), rev: left[2].replace(/&&/g, '&'), left: true }; else if (form) sh.foot = { format: form[1].replace(/&&/g, '&'), rev: form[2].replace(/&&/g, '&') }; else if (hf.oddFooter) {
        const by = /^&L\s*Prepared by\s*:\s*((?:&&|[^&])*)&R\s*Approved by\s*:\s*((?:&&|[^&])*)$/i.exec(hf.oddFooter);
        if (by) sh.sign = { prepared: by[1].trim().replace(/&&/g, '&'), approved: by[2].trim().replace(/&&/g, '&') }; else sh.footer = hf.oddFooter;
      }
      if (beyond) sh.print = beyond;
      if (hf.oddHeader) sh.header = hf.oddHeader;
      for (let c = 1; c <= C; c++) { const k = ws.getColumn(c), o = { w: k.width || ws.properties.defaultColWidth || 9.14 }; if (k.hidden) o.hidden = true; if (breaks[si] && breaks[si].cols.includes(c) && c < C) o.br = true; sh.cols.push(o); }
      for (let r = 1; r <= R; r++) {
        const row = ws.getRow(r), o = { h: row.height || ws.properties.defaultRowHeight || 15, cells: [] };
        if (breaks[si] && breaks[si].rows.includes(r) && r < R) o.br = true;
        for (let c = 1; c <= C; c++) {
          const x = row.getCell(c), n = { v: null, s: styleOf(x.style) };
          if (!x.isMerged || x.master === x) {
            if (x.formula) { n.f = x.formula; n.v = plain(x.result); } else n.v = plain(x.value);
          }
          o.cells.push(n.v == null && n.f == null && !n.s ? null : n);
        }
        sh.rows.push(o);
      }
      (ws.model.merges || []).forEach(a => { const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(a); if (m) { const g = [m[2] - 1, M.colIndex(m[1]), m[4] - 1, M.colIndex(m[3])]; if (g[0] < R && g[1] < C) sh.merges.push([g[0], g[1], Math.min(g[2], R - 1), Math.min(g[3], C - 1)]); } });
      ws.getImages().forEach(im => {
        const md = wb.getImage(im.imageId), t = im.range.tl, b = im.range.br, px = v => v / 9525;
        const cx = i => M.colPx((sh.cols[i] || { w: 9 }).w), rx = i => ((sh.rows[i] || { h: 12 }).h) * 96 / 72;
        let w = im.range.ext && im.range.ext.width, h = im.range.ext && im.range.ext.height;
        if (b) {
          w = px(b.nativeColOff) - px(t.nativeColOff); for (let i = t.nativeCol; i < b.nativeCol; i++) w += cx(i);
          h = px(b.nativeRowOff) - px(t.nativeRowOff); for (let i = t.nativeRow; i < b.nativeRow; i++) h += rx(i);
        }
        if (!w || !h || !['png', 'jpeg', 'jpg', 'gif'].includes(md.extension)) return;
        const id = 'm' + im.imageId;
        media[id] = { ext: md.extension === 'jpg' ? 'jpeg' : md.extension, b64: bytesToB64(md.buffer) };
        sh.images.push({ media: id, c: t.nativeCol, co: px(t.nativeColOff), r: t.nativeRow, ro: px(t.nativeRowOff), w, h });
      });
      book.sheets.push(sh);
    });
    if (M.readCharts) await M.readCharts(source, book);
    book.sheets.forEach(s => { if (!s.chart || !s.chart.across) delete s.print; }); // only a trend page keeps figures outside the printed area
    return { book, media };
  };

  M.writeExcel = async function (book, media) {
    const wb = new root.ExcelJS.Workbook(), ids = {};
    wb.calcProperties.fullCalcOnLoad = true;
    book.sheets.forEach(sh => {
      M.fitPhotos(sh);
      const pg = M.pages(sh), R = sh.rows.length, C = sh.cols.length;
      const ws = wb.addWorksheet(sh.name, {
        state: sh.hidden ? 'hidden' : 'visible',
        ...(sh.titleRows && sh.rows.slice(0, sh.titleRows).reduce((n, r) => n + r.h, 0) < 170 ? { views: [{ state: 'frozen', xSplit: 0, ySplit: sh.titleRows, topLeftCell: 'A' + (sh.titleRows + 1) }] } : { views: [{ state: 'normal' }] }), // without any view Excel shows the rows at two thirds of their height on a scaled display
        headerFooter: {
          ...(sh.header ? { oddHeader: sh.header } : {}),
          ...(sh.foot && sh.foot.left ? { oddFooter: `&L${[sh.foot.format.replace(/&/g, '&&').replace(/^(?=\d)/, ' '), 'Rev:' + sh.foot.rev.replace(/&/g, '&&')].filter(Boolean).join('; ')}&R&P of &N` } : sh.foot ? { oddFooter: `&RFormat No.: ${sh.foot.format.replace(/&/g, '&&')}\nRev No.: ${sh.foot.rev.replace(/&/g, '&&')}` } : sh.sign ? { oddFooter: `&LPrepared by: ${sh.sign.prepared.replace(/&/g, '&&')}&RApproved by: ${sh.sign.approved.replace(/&/g, '&&')}` } : sh.footer ? { oddFooter: sh.footer } : {})
        },
        pageSetup: {
          paperSize: sh.paper, orientation: sh.landscape ? 'landscape' : 'portrait', scale: pg.scale, fitToPage: false,
          margins: sh.margins, horizontalCentered: true, printArea: `A1:${M.colName((sh.print ? sh.print[1] : C) - 1)}${sh.print ? sh.print[0] : R}`,
          ...(sh.titleRows ? { printTitlesRow: `1:${sh.titleRows}` } : {}),
          ...(sh.titleCols && pg.cols.length > 1 ? { printTitlesColumn: `A:${M.colName(sh.titleCols - 1)}` } : {})
        }
      });
      const calc = M.calculator(sh);
      sh.cols.forEach((c, i) => { const k = ws.getColumn(i + 1); k.width = c.w; if (c.hidden) k.hidden = true; });
      sh.rows.forEach((row, r) => {
        const wr = ws.getRow(r + 1); wr.height = row.h;
        for (let c = 0; c < C; c++) {
          const x = row.cells[c]; if (!x) continue;
          const k = wr.getCell(c + 1); k.style = M.clone(book.styles[x.s] || {});
          if (x.f != null) { const v = calc(r, c); k.value = { formula: x.f, result: v && v.error ? (/^#(DIV\/0!|VALUE!|REF!)$/.test(v.error) ? { error: v.error } : undefined) : v ?? undefined }; }
          else if (x.v != null) k.value = x.v;
        }
      });
      for (let c = 0; c < C; c++) {
        const rows = sh.rows.map((row, r) => M.isDays(row.cells[c]) ? r + 1 : 0).filter(Boolean); if (!rows.length) continue;
        const a = M.colName(c) + rows[0], look = ([, bg, fg]) => ({ font: { color: { argb: fg } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: bg } } });
        ws.addConditionalFormatting({ ref: `${a}:${M.colName(c)}${rows.at(-1)}`, rules: M.DAYS.map((d, i) => ({ type: 'expression', priority: i + 1, style: look(d), formulae: [`AND(ISNUMBER(${a}),${i ? `${a}>=${M.DAYS[i - 1][0]}` : 'TRUE'}${d[0] < Infinity ? `,${a}<${d[0]}` : ''})`] })) });
      }
      const vc = M.verdictCol(sh);
      if (vc >= 0 && R > sh.titleRows) ws.addConditionalFormatting({ ref: `${M.colName(vc)}${sh.titleRows + 1}:${M.colName(vc)}${R}`, rules: [{ type: 'cellIs', operator: 'equal', priority: 9, formulae: ['"NC"'], style: { font: { bold: true, color: { argb: 'FFFF0000' } } } }] });
      sh.merges.forEach(m => ws.mergeCellsWithoutStyle(m[0] + 1, m[1] + 1, m[2] + 1, m[3] + 1));
      sh.rows.forEach((row, r) => { if (row.br && r < R - 1) ws.getRow(r + 1).addPageBreak(); });
      sh.images.forEach(g => {
        const md = media[g.media]; if (!md) return;
        if (ids[g.media] == null) ids[g.media] = wb.addImage({ base64: md.b64, extension: md.ext });
        ws.addImage(ids[g.media], { tl: { nativeCol: g.c, nativeColOff: Math.round(g.co * 9525), nativeRow: g.r, nativeRowOff: Math.round(g.ro * 9525) }, ext: { width: g.w, height: g.h }, editAs: 'oneCell' });
      });
    });
    const first = book.sheets.findIndex(s => !s.hidden);
    wb.views = [{ x: 0, y: 0, width: 20000, height: 12000, firstSheet: 0, activeTab: Math.max(first, 0), visibility: 'visible' }];
    let buf = await wb.xlsx.writeBuffer();
    if (book.sheets.some(s => s.name.includes("'"))) { // ExcelJS forgets to double an apostrophe in a sheet name, and Excel then refuses the file
      const zip = await root.JSZip.loadAsync(buf), p = 'xl/workbook.xml';
      const xml = (await zip.file(p).async('string')).replace(/(<definedName\b[^>]*localSheetId="(\d+)"[^>]*>)&apos;.*?&apos;!(?=\$)/g, (m, tag, n) => `${tag}&apos;${book.sheets[+n].name.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;&apos;')}&apos;!`);
      zip.file(p, xml); buf = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
    }
    if (book.sheets.some(s => s.cols.some((c, i) => c.br && i < s.cols.length - 1))) {
      const zip = await root.JSZip.loadAsync(buf);
      for (let i = 0; i < book.sheets.length; i++) {
        const at = book.sheets[i].cols.map((c, k) => c.br && k < book.sheets[i].cols.length - 1 ? k + 1 : 0).filter(Boolean);
        if (!at.length) continue;
        const p = `xl/worksheets/sheet${i + 1}.xml`; let xml = await zip.file(p).async('string');
        const tag = `<colBreaks count="${at.length}" manualBreakCount="${at.length}">${at.map(n => `<brk id="${n}" max="1048575" man="1"/>`).join('')}</colBreaks>`;
        const next = /<(drawing|legacyDrawing|tableParts|extLst)\b|<\/worksheet>/.exec(xml);
        const rb = xml.indexOf('</rowBreaks>'), pos = rb >= 0 ? rb + 12 : next.index;
        zip.file(p, xml.slice(0, pos) + tag + xml.slice(pos));
      }
      buf = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
    }
    if (M.hasCharts && M.hasCharts(book)) { const zip = await root.JSZip.loadAsync(buf); await M.writeCharts(zip, book); buf = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }); }
    return buf;
  };
})(typeof window !== 'undefined' ? window : globalThis);
