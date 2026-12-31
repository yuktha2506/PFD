/* Trend pages: a chart fed by another sheet of the same workbook, the satisfactory / unsatisfactory arrows and the photo box.
   ExcelJS neither reads nor writes charts, so they are handled here directly in the file's XML.
   sheet.chart = { src: name of the data sheet, cat: month column, title, series: [{ name, c, kind: 'bar'|'line', color, thin }], avg: the AVERAGE row is plotted too, axis: [max, step], xml: the original chart, at, shapes: [{ kind, at }], result: 'up'|'down'|'', resultAt }
   across: { from, to } when the months run from left to right; then cat and every series c are rows and from/to are columns.
   across.names: the column with the names, when it is not the one just before the first month. The figures may also stand in a sheet of their own.
   right: the scale stands on the right. min: where the scale starts. notes: words drawn inside the chart, kept for the Excel in user.
   A place "at" is { r, ro, c, co, r2, ro2, c2, co2 }: first and last row/column with pixel offsets. */
(function (root) {
  'use strict';
  const M = root.MOP, COLOR = { up: '008000', down: 'FF0000' };
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const plainXml = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const first = (re, s) => { const m = re.exec(s || ''); return m ? m[1] : null; };
  const find = (sh, re) => { for (let r = 0; r < sh.rows.length; r++) for (let c = 0; c < sh.cols.length; c++) { const x = M.cell(sh, r, c); if (x && typeof x.v === 'string' && re.test(x.v)) return [r, c]; } return null; };

  /* ---------- the data ---------- */
  // The closing line under the months: AVERAGE, TOTAL, or a sum or average of its own column without a name.
  M.isClosing = (x, c) => { const m = x && x.f != null && /\b(?:SUM|AVERAGE)\(\$?([A-Z]+)\$?\d+:\$?\1\$?\d+\)/.exec(x.f); return !!m && M.colIndex(m[1]) === c; };
  M.averageRow = sh => sh.rows.findIndex((row, r) => { const x = r >= sh.titleRows && row.cells.find(k => k && k.v != null); return !!x && typeof x.v === 'string' && /^\s*(AVERAGE|TOTAL)\s*$/i.test(x.v) || r >= sh.titleRows && row.cells.some(M.isClosing); });
  M.isChartData = (book, sh) => book.sheets.some(s => s.chart && s.chart.src === sh.name);
  // The chart of another page that takes its months from this sheet from left to right.
  M.sideways = (book, sh) => { const s = !sh.chart && book.sheets.find(s => s.chart && s.chart.across && s.chart.src === sh.name); return s ? s.chart : null; };
  M.nameCol = ch => ch.across.names ?? ch.across.from - 1;
  // A series is named by the cell in front of its figures, so a changed customer name shows in the chart too.
  const nameOf = (sh, ch, s) => { if (!sh || !ch.across || ch.series.length < 3) return s.name; const x = M.cell(sh, s.c, M.nameCol(ch)); return x && x.v != null ? String(x.v) : ''; };
  // Columns were added to the sheet with the figures: the charts that read it follow.
  // ref: the selected column they were added next to. n below 0: columns were deleted.
  M.shiftChart = (book, sh, at, n, ref) => book.sheets.forEach(s => {
    const ch = s.chart; if (!ch || ch.src !== sh.name) return;
    if (ch.across) {
      const a = ch.across, { from, to } = a;
      if (n < 0) { const before = c => Math.max(0, Math.min(c, at - n) - at); a.from = from - before(from); a.to = to - before(to + 1); }
      else { const grows = ref >= from && ref <= to; a.from = !grows && at <= from ? from + n : from; a.to = grows || at <= to ? to + n : to; }
      if (ch.xml) ch.xml = ch.xml.replace(/(<c:f>[^<]*!\$?)[A-Z]+(\$?\d+:\$?)[A-Z]+(\$?\d+)(?=<\/c:f>)/g, (all, x, y, z) => x + M.colName(a.from) + y + M.colName(a.to) + z);
      return;
    }
    if (n < 0) return;
    const to = c => c >= at ? c + n : c;
    ch.cat = to(ch.cat); ch.series.forEach(k => { k.c = to(k.c); });
    if (ch.xml) ch.xml = ch.xml.replace(/(<c:f>[^<]*!)([^<!]*)(?=<\/c:f>)/g, (all, name, ref) => name + ref.replace(/(\$?)([A-Z]+)(\$?\d+)/g, (m, d, c, r) => d + M.colName(to(M.colIndex(c))) + r));
  });
  M.chartData = function (book, ch) {
    const sh = book.sheets.find(s => s.name === ch.src); if (!sh) return null;
    if (ch.across) {
      const calc = M.calculator(sh), cols = []; for (let c = ch.across.from; c <= ch.across.to; c++) cols.push(c);
      const x = M.cell(sh, ch.cat, cols[0]), fmt = (x && book.styles[x.s] && book.styles[x.s].numFmt) || 'General', val = (r, c) => { const v = calc(r, c); return v == null || v.error || v === '' ? null : v; };
      return { from: cols[0], to: cols.at(-1), fmt, cats: cols.map(c => val(ch.cat, c)), labels: cols.map(c => M.format(val(ch.cat, c), fmt)), values: ch.series.map(s => cols.map(c => { const v = val(s.c, c); return typeof v === 'number' ? v : null; })) };
    }
    const end = M.averageRow(sh), from = sh.titleRows, calc = M.calculator(sh), rows = [];
    let to = (end < 0 ? sh.rows.length : end) - 1; const dated = r => { const k = M.cell(sh, r, ch.cat); return k && (k.f != null || k.v != null && k.v !== ''); };
    for (let r = to; r >= from; r--) if (dated(r)) { to = r; break; } // notes below the last month are not part of the chart
    for (let r = from; r <= to; r++) rows.push(r);
    const last = ch.avg && end >= 0 ? end : to; if (last > to) rows.push(end);
    const x = M.cell(sh, from, ch.cat), fmt = (x && book.styles[x.s] && book.styles[x.s].numFmt) || 'General';
    const val = (r, c) => { const v = calc(r, c); return v == null || v.error || v === '' ? null : v; };
    return { from, to: last, fmt, cats: rows.map(r => val(r, ch.cat)), labels: rows.map(r => M.format(val(r, ch.cat), fmt)), pct: ch.series.every(s => { const k = M.cell(sh, from, s.c); return /%/.test((k && book.styles[k.s] && book.styles[k.s].numFmt) || ''); }), values: ch.series.map(s => rows.map(r => { const v = val(r, s.c); return typeof v === 'number' ? v : null; })) };
  };
  // Months and targets fill themselves from the row above. These formulas are put right again after rows are added or deleted.
  const FILL = /IF\((?:[A-Z]+\d+|#REF!)="","",/;
  M.fillFormula = (c, r, month) => { const a = M.colName(c) + r; return month ? `IFERROR(IF(${a}="","",EDATE(${a},1)),"")` : `IF(${a}="","",${a})`; };
  M.refill = function (sh, from, to, calc) {
    const end = M.averageRow(sh), stop = end < 0 ? sh.rows.length : end;
    sh.cols.forEach((k, c) => {
      const f = sh.rows.map(r => r.cells[c] && r.cells[c].f).find(x => x && FILL.test(x)); if (!f) return;
      for (let r = sh.titleRows; r < stop; r++) {
        const x = M.cell(sh, r, c); if (!x || !(x.f != null ? FILL.test(x.f) : x.v == null && r >= from && r <= to)) continue;
        if (r > sh.titleRows) x.f = M.fillFormula(c, r, /EDATE/.test(f)); else if (x.f != null) { // the first month is typed, not calculated
          const v = calc ? calc(c) : null; delete x.f; x.v = v === '' ? null : v; }
      }
    });
  };

  // Mistakes in the Marketing files, corrected in the blank formats, in work saved earlier and in opened files.
  M.fixMarketing = function (book) {
    book.sheets.forEach(sh => {
      const ch = sh.chart; if (!ch || !ch.across) return; const a = ch.across, src = book.sheets.find(s => s.name === ch.src); if (!src) return;
      // Delivery Performance: the chart left out the first month.
      if (src === sh && a.names === a.from - 2) { const was = M.colName(a.from); a.from--; delete a.names; if (ch.xml) ch.xml = ch.xml.replace(new RegExp(`(<c:f>[^<]*!\\$?)${was}(?=\\$?\\d+:)`, 'g'), (m, x) => x + M.colName(a.from)); }
      // Turn Over: the bars and the line had no names, and the page no company name.
      if (/^SALES TURN OVER/i.test((M.cell(src, ch.series[0].c, 0) || {}).v || '')) {
        [['Series2', 1, 'SALES TURN OVER'], ['Series1', 0, 'TARGET']].forEach(([was, id, now]) => {
          const s = ch.series.find(k => k.name === was); if (!s) return; s.name = now;
          if (ch.xml) ch.xml = ch.xml.replace(new RegExp(`(<c:ser><c:idx val="${id}"/><c:order val="\\d+"/>)(?!<c:tx>)`), (m, x) => `${x}<c:tx><c:v>${now}</c:v></c:tx>`);
        });
        const top = M.ensure(sh, 0, 0); if (top.v == null || top.v === '') { top.v = 'MICRO-TECH CNC [P] LTD'; top.k = 1; }
      }
      // Export Parts: a 13th month after March, which the chart never showed. It stays if something was entered in it.
      if (src !== sh && a.to - a.from >= 11) {
        const c = a.to + 1, head = M.cell(src, ch.cat, c), x = M.cell(src, ch.series[0].c, c);
        if (head && /EDATE/.test(head.f || '') && (!x || x.f == null && (x.v == null || x.v === ''))) M.remove(src, 'c', c, c);
      }
    });
    return book;
  };

  /* ---------- the page ---------- */
  const ME = /^\s*I AM RESPONSIBI?LE/i;
  M.photoBox = sh => { const at = sh.chart && find(sh, ME); if (!at || !at[0]) return null; const own = M.mergeAt(sh, ...at); if (own && own[2] - own[0] > 2) return [own[0], own[1]]; // the words stand at the bottom of the box itself
    const m = M.mergeAt(sh, at[0] - 1, at[1]); return m ? [m[0], m[1]] : [at[0] - 1, at[1]]; };
  // Runs before the fixed texts are locked.
  M.prepareTrend = function (book) {
    book.sheets.forEach(sh => {
      const ch = sh.chart; if (!ch) return;
      // The red arrow stands in front of the word UNSATISFACTORY. Calibration Plan vs Actual and House Keeping Levels had it behind the word; saved work is put right too.
      const word = find(sh, /---\s*UNSATISFACTORY/i), red = word && ch.shapes.find(s => s.kind === 'down' && s.at.c > word[1]);
      if (red) { const w = 28; Object.assign(red.at, { c: word[1], co: 8, c2: word[1], co2: 8 + w }); }
      if (ch.ready) return; ch.ready = 1;
      if (!sh.titleRows) sh.titleRows = 1;
      const top = find(sh, /^\s*PERFORMANCE RESULT/i), me = find(sh, ME);
      if (!ch.resultAt && top) ch.resultAt = { r: top[0], ro: 8, c: sh.cols.length - 2, co: 60, r2: top[0] + 2, ro2: 15, c2: sh.cols.length - 1, co2: 26 };
      // The empty space above "I AM RESPONSIBLE" becomes one cell for the photo.
      if (me && me[0] > 2 && !M.mergeAt(sh, me[0] - 1, me[1])) M.merge(sh, 1, me[1], me[0] - 1, me[1] + 1);
      for (let r = ch.at.r; r <= ch.at.r2; r++) for (let c = ch.at.c; c <= ch.at.c2; c++) { const x = M.cell(sh, r, c) || (sh.rows[r].cells[c] = { v: null, s: 0 }); x.k = 1; }
    });
    return book;
  };
  const FIXED = /^\s*(PERSON\b|SECTION\b|PERFORMANCE RESULT|I AM RESPONSIBI?LE|---)/i, LABEL = /^\s*(TARGET\s*:|DATE\s*:)/i;
  M.lockTrend = (sh, x, r, c) => { const ch = sh.chart; if (ch.across && r >= ch.cat && r > ch.at.r2) { if (c <= M.nameCol(ch)) x.k = 1; return; } if (typeof x.v !== 'string') return; const m = LABEL.exec(x.v); if (m) { x.k = 2; x.p = m[1]; } else if (FIXED.test(x.v)) x.k = 1; };

  /* ---------- reading ---------- */
  const place = xml => { const p = (tag, k) => +(first(new RegExp(`<xdr:${tag}>.*?<xdr:${k}>(-?\\d+)<`, 's'), xml) || 0), px = n => n / 9525; return { r: p('from', 'row'), ro: px(p('from', 'rowOff')), c: p('from', 'col'), co: px(p('from', 'colOff')), r2: p('to', 'row'), ro2: px(p('to', 'rowOff')), c2: p('to', 'col'), co2: px(p('to', 'colOff')) }; };
  const relOf = (xml, test) => { const x = [...(xml || '').matchAll(/<Relationship\b[^>]*>/g)].map(m => m[0]).find(test); return x ? first(/Target="([^"]+)"/, x) : null; };
  const join = (base, t) => { if (t[0] === '/') return t.slice(1); const o = base.split('/').slice(0, -1); t.split('/').forEach(x => x === '..' ? o.pop() : o.push(x)); return o.join('/'); };
  const relsPath = p => p.replace(/([^/]+)$/, '_rels/$1.rels');
  async function sheetPaths(zip) {
    const text = async p => (p && zip.file(p) ? zip.file(p).async('string') : ''), wb = await text('xl/workbook.xml'), rels = await text('xl/_rels/workbook.xml.rels');
    return [text, [...wb.matchAll(/<sheet\b[^>]*?\br:id="([^"]+)"/g)].map(m => join('xl/workbook.xml', relOf(rels, x => x.includes(`Id="${m[1]}"`)) || ''))];
  }
  const tenth = v => { const p = 10 ** Math.floor(Math.log10(v / 10)); return [1, 2, 5, 10].map(k => k * p).find(k => k >= v / 10 - 1e-9); };
  // Without a lowest value of its own, Excel counts down from the highest one, below zero if the steps do not end there.
  const scale = (max, unit, low) => { const min = low != null ? +low : +(max - Math.ceil(max / unit - 1e-9) * unit).toPrecision(10); return { axis: [max, unit], ...(min ? { min } : {}) }; };
  const CLASSIC = ['4572A7', 'AA4643', '89A54E', '71588F', '4198AF', 'DB843D', '93A9CF', 'D19392']; // Excel's own colours for bars without one
  const axisOf = x => { const v = first(/(<c:valAx>.*?<\/c:valAx>)/s, x), n = t => +(first(new RegExp(`<c:${t} val="([^"]+)"`), v) || 0); return n('max') > 0 ? scale(n('max'), n('majorUnit') || tenth(n('max')), first(/<c:min val="([^"]+)"/, v)) : n('majorUnit') > 0 ? { step: n('majorUnit') } : {}; };
  // The title above the chart; one without words of its own shows the name of the only series.
  const headOf = (x, series) => { const t = first(/<c:chart>\s*<c:title>(.*?)<\/c:title>/s, x); if (t == null) return {}; const s = plainXml([...t.matchAll(/<a:t>([^<]*)</g)].map(m => m[1]).join('')).trim() || (series.length === 1 ? series[0].name.trim() : ''); return s ? { head: s } : {}; };
  // Words drawn inside the chart, with their place as a share of its size. Left out when they use pictures or links.
  const notesOf = x => /\br:(?:embed|id|link)=/.test(x) ? [] : [...x.matchAll(/<cdr:relSizeAnchor\b.*?<\/cdr:relSizeAnchor>/gs)].map(([a]) => { const p = (t, k) => +first(new RegExp(`<cdr:${t}>.*?<cdr:${k}>([^<]+)<`, 's'), a); return { t: plainXml([...a.matchAll(/<a:t>([^<]*)</g)].map(m => m[1]).join('')).trim(), x: p('from', 'x'), y: p('from', 'y'), x2: p('to', 'x'), y2: p('to', 'y') }; }).filter(k => k.t);
  // The chart as it is in the file, without its stored figures and the parts that point to other files.
  function slim(x) {
    x = x.replace(/<c:(num|str)Cache>.*?<\/c:\1Cache>/gs, '').replace(/<c:userShapes\b[^>]*\/>|<c:externalData\b.*?<\/c:externalData>|<c:printSettings>.*?<\/c:printSettings>|<c:printSettings\/>/gs, '');
    for (let was = ''; was !== x;) { was = x; x = x.replace(/<c:extLst>(?:(?!<c:extLst>).)*?<\/c:extLst>/gs, ''); }
    return x;
  }
  M.readCharts = async function (zip, book) {
    const [text, paths] = await sheetPaths(zip);
    for (let i = 0; i < book.sheets.length; i++) {
      const sh = book.sheets[i], result = find(sh, /^\s*PERFORMANCE RESULT/i); if (!result || !paths[i]) continue; // only the trend pages
      const t = relOf(await text(relsPath(paths[i])), x => /\/drawing"/.test(x)); if (!t) continue;
      const dp = join(paths[i], t), dx = await text(dp), dr = await text(relsPath(dp)), shapes = []; let ch = null;
      for (const [a] of dx.matchAll(/<xdr:twoCellAnchor\b.*?<\/xdr:twoCellAnchor>/gs)) {
        const id = first(/<c:chart\b[^>]*r:id="([^"]+)"/, a), turned = /<a:xfrm\b[^>]*\b(?:rot="10800000"|flipV="1")/.test(a), arrow = (k => k && turned ? (k === 'up' ? 'down' : 'up') : k)(first(/prstGeom prst="(up|down)Arrow"/, a));
        if (arrow) shapes.push({ kind: arrow, at: place(a) });
        if (!id || ch) continue;
        const cp = join(dp, relOf(dr, y => y.includes(`Id="${id}"`)) || ''), x = await text(cp), series = [], across = /<c:val>(?:(?!<\/c:val>).)*<c:f>[^<]*!\$?([A-Z]+)\$?(\d+):\$?(?!\1\$?\d)[A-Z]+\$?\2</s.test(x); let src = null, cat = null, names = null; const blank = [];
        for (const [, kind, body] of x.matchAll(/<c:(bar|line)Chart>(.*?)<\/c:\1Chart>/gs)) for (const [s] of body.matchAll(/<c:ser>.*?<\/c:ser>/gs)) {
          const own = first(/<c:spPr>.*?srgbClr val="([0-9A-Fa-f]{6})"/s, s), thin = kind === 'bar' ? own === 'FFFFFF' && /<c:trendline>/.test(s) : /<c:symbol val="none"/.test(s); // invisible bars with a trend line: drawn as that line
          const ref = tag => (across ? /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?\4$/ : /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Z]+)\$?(\d+):\$?\3\$?(\d+)$/).exec(plainXml(first(new RegExp(`<c:${tag}>.*?<c:f>([^<]+)<`, 's'), s) || '')), v = ref('val'), c = ref('cat'); if (!v) continue;
          const label = across && /^(?:'(?:[^']|'')+'|([^'!]+))!(\$?)([A-Z]+)\$?\d+$/.exec(plainXml(first(/<c:tx>.*?<c:f>([^<]+)</s, s) || '')); if (label && names == null) names = M.colIndex(label[3]); if (!own && kind === 'bar') blank.push(series.length);
          src = src || { name: (v[1] || v[2]).replace(/''/g, "'"), from: +v[4], to: across ? v[5] : +v[5], first: v[3] }; if (c) cat = across ? c[4] - 1 : M.colIndex(c[3]); // one series may leave out the months
          series.push({ name: plainXml(first(/<c:tx>.*?<c:v>([^<]*)</s, s) || 'Series' + (+(first(/<c:idx val="(\d+)"/, s) ?? series.length) + 1)), c: across ? v[4] - 1 : M.colIndex(v[3]), kind: thin ? 'line' : kind, color: thin && kind === 'bar' ? '000000' : own || (kind === 'bar' ? '00B050' : '000080'), ...(thin ? { thin: 1 } : {}), ...(/<c:showVal val="1"/.test(s) ? { show: 1 } : {}) });
        }
        if (blank.length > 2) blank.forEach(i => { series[i].color = CLASSIC[i % 8]; });
        const data = src && cat != null && book.sheets.find(s => s.name === src.name); if (!data) continue;
        if (!data.titleRows && !across) data.titleRows = src.from - 1; else if (!data.titleRows && data !== sh) data.titleRows = cat + 1;
        const seen = /<c:plotVisOnly val="0"/.test(x) || across ? series : series.filter(s => !data.cols[s.c] || !data.cols[s.c].hidden), box = place(a), last = sh.cols.length - 1, sign = sh.rows.findIndex(r => r.cells.some(M.isSignature));
        // A chart drawn slightly over the edge of the page or over the signatures is kept inside its space.
        if (box.c2 > last) { box.c2 = last; box.co2 = M.colPx(sh.cols[last].w) - 2; }
        if (sign > box.r && box.r2 >= sign) { box.r2 = sign - 1; box.ro2 = sh.rows[sign - 1].h * 96 / 72 - 2; }
        const own = first(/<c:userShapes\b[^>]*r:id="([^"]+)"/, x), user = own ? await text(join(cp, relOf(await text(relsPath(cp)), y => y.includes(`Id="${own}"`)) || '')) : '', notes = notesOf(user);
        ch = { src: src.name, cat, ...(notes.length ? { notes, user } : {}), ...(/<c:valAx>(?:(?!<\/c:valAx>).)*<c:crosses val="max"/s.test(x) ? { right: 1 } : {}), ...(across ? { across: { from: M.colIndex(src.first), to: M.colIndex(src.to), ...(names != null && data === sh && names !== M.colIndex(src.first) - 1 ? { names } : {}) } } : M.averageRow(data) === src.to - 1 ? { avg: 1 } : {}), ...axisOf(x), ...headOf(x, series), ...(/<c:showKeys val="0"/.test(x) ? { plain: 1 } : {}), xml: slim(x), title: plainXml([...(first(/<c:valAx>.*?<c:title>(.*?)<\/c:title>/s, x) || '').matchAll(/<a:t>([^<]*)</g)].map(m => m[1]).join('')).trim(), series: seen, at: box };
      }
      if (!ch) continue;
      const m = M.mergeAt(sh, ...result) || [result[0], 0, result[0], 0], own = shapes.find(s => s.at.r >= m[0] && s.at.r <= m[2]);
      ch.shapes = shapes.filter(s => s !== own); ch.result = own ? own.kind : ''; if (own) ch.resultAt = own.at;
      sh.chart = ch;
    }
  };

  /* ---------- writing ---------- */
  const line = (color, w) => `<a:ln w="${w}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:prstDash val="solid"/></a:ln>`;
  const font = (tag, size, bold) => `<c:${tag}><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="${bold}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:${tag}>`;
  // Room left of the plot for the longest name in the table of figures, as a share of the chart's width.
  const nameRoom = ch => Math.max(...ch.series.map(s => s.name.length)) * 7.8 + 52;
  // The original chart with today's figures. Its axis limits stay as long as the figures fit inside them.
  function originalXml(book, ch) {
    const sh = book.sheets.find(s => s.name === ch.src), d = M.chartData(book, ch), calc = M.calculator(sh), name = `'${ch.src.replace(/'/g, "''")}'`;
    // A name written into the chart itself is linked to its cell, like the other names.
    const linked = !ch.across || ch.series.length < 3 ? ch.xml : ch.xml.replace(/<c:ser>.*?<\/c:ser>/gs, s => { const row = first(/<c:val>.*?<c:f>[^<]*!\$?[A-Z]+\$?(\d+):/s, s); return row ? s.replace(/<c:tx><c:v>[^<]*<\/c:v><\/c:tx>/, `<c:tx><c:strRef><c:f>${esc(name)}!$${M.colName(M.nameCol(ch))}$${row}</c:f></c:strRef></c:tx>`) : s; });
    let x = linked.replace(/<c:(num|str)Ref><c:f>([^<]*)<\/c:f><\/c:\1Ref>/g, (all, kind, f) => {
      const m = /!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(plainXml(f)); if (!m) return all;
      let r = m[2] - 1, c = M.colIndex(m[1]), r2 = r, c2 = c; if (m[3]) { if (ch.across) c2 = M.colIndex(m[3]); else { r = d.from; r2 = d.to; } }
      const list = []; for (let i = r; i <= r2; i++) for (let j = c; j <= c2; j++) { const v = calc(i, j), k = M.cell(sh, i, j); list.push([v == null || v.error || v === '' ? null : v, (k && book.styles[k.s] && book.styles[k.s].numFmt) || 'General']); }
      const at = (a, b) => `$${M.colName(b)}$${a + 1}`, text = kind === 'str' || list.some(([v]) => typeof v === 'string'), t = text ? 'str' : 'num';
      return `<c:${t}Ref><c:f>${esc(name)}!${at(r, c)}${m[3] ? ':' + at(r2, c2) : ''}</c:f><c:${t}Cache>${text ? '' : `<c:formatCode>${esc(list[0][1])}</c:formatCode>`}<c:ptCount val="${list.length}"/>${list.map(([v, fmt], i) => v == null ? '' : `<c:pt idx="${i}"><c:v>${esc(text ? M.format(v, fmt) : v)}</c:v></c:pt>`).join('')}</c:${t}Cache></c:${t}Ref>`;
    });
    const all = d.values.flat().filter(v => v != null), top = Math.max(0, ...all), low = Math.min(...all, Infinity);
    return x.replace(/<c:valAx>.*?<\/c:valAx>/s, v => {
      const max = +(first(/<c:max val="([^"]+)"/, v) ?? Infinity), min = +(first(/<c:min val="([^"]+)"/, v) ?? -Infinity);
      if (top > max) v = v.replace(/<c:max val="[^"]*"\/>|<c:majorUnit val="[^"]*"\/>|<c:minorUnit val="[^"]*"\/>/g, '');
      return low < min ? v.replace(/<c:min val="[^"]*"\/>/, '') : v;
    });
  }
  function chartXml(book, ch) {
    if (ch.xml) return originalXml(book, ch);
    const fx = Math.min(.4, Math.max(.198, nameRoom(ch) / 985)), names = d => `<c:strRef><c:f>${esc(sheet)}!$${M.colName(ch.cat)}$${d.from + 1}:$${M.colName(ch.cat)}$${d.to + 1}</c:f><c:strCache><c:ptCount val="${d.labels.length}"/>${d.labels.map((t, i) => t === '' ? '' : `<c:pt idx="${i}"><c:v>${esc(t)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef>`;
    const d = M.chartData(book, ch), sheet = `'${ch.src.replace(/'/g, "''")}'`;
    const ref = (c, list, fmt) => `<c:numRef><c:f>${esc(sheet)}!$${M.colName(c)}$${d.from + 1}:$${M.colName(c)}$${d.to + 1}</c:f><c:numCache><c:formatCode>${esc(fmt)}</c:formatCode><c:ptCount val="${list.length}"/>${list.map((v, i) => typeof v === 'number' ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : '').join('')}</c:numCache></c:numRef>`;
    const ser = (s, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${esc(s.name)}</c:v></c:tx><c:spPr>${s.kind === 'bar' ? `<a:solidFill><a:srgbClr val="${s.color}"/></a:solidFill>` : ''}${line(s.color, s.thin ? 9525 : s.kind === 'bar' ? 12700 : 25400)}</c:spPr>${s.kind === 'bar' ? '<c:invertIfNegative val="0"/>' : s.thin ? '<c:marker><c:symbol val="none"/></c:marker>' : `<c:marker><c:symbol val="diamond"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="${s.color}"/></a:solidFill>${line(s.color, 9525)}</c:spPr></c:marker>`}<c:cat>${d.cats.some(v => typeof v === 'string') ? names(d) : ref(ch.cat, d.cats, d.fmt)}</c:cat><c:val>${ref(s.c, d.values[i], 'General')}</c:val>${s.kind === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
    const of = k => ch.series.map((s, i) => s.kind === k ? ser(s, i) : '').join(''), bars = of('bar'), lines = of('line'), ax = '<c:axId val="101"/><c:axId val="102"/>', solid = w => line('000000', w);
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="${fx.toFixed(3)}"/><c:y val="0.1"/><c:w val="${(.968 - fx).toFixed(3)}"/><c:h val="0.62"/></c:manualLayout></c:layout>`
      + (bars ? `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${bars}<c:gapWidth val="300"/>${ax}</c:barChart>` : '') + (lines ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${lines}<c:marker val="1"/>${ax}</c:lineChart>` : '')
      + `<c:catAx><c:axId val="101"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="${esc(d.fmt)}" sourceLinked="1"/><c:majorTickMark val="cross"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr>${solid(3175)}</c:spPr>${font('txPr', fx > .2 ? 800 : 1000, 0)}<c:crossAx val="102"/><c:crosses val="autoZero"/><c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:tickLblSkip val="1"/><c:noMultiLvlLbl val="0"/></c:catAx>`
      + `<c:valAx><c:axId val="102"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${ch.title ? `<c:title><c:tx><c:rich><a:bodyPr rot="-5400000" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="800" b="1"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>${esc(ch.title)}</a:t></a:r></a:p></c:rich></c:tx><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.084"/><c:y val="0.27"/></c:manualLayout></c:layout><c:overlay val="0"/></c:title>` : ''}<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="cross"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr>${solid(25400)}</c:spPr>${font('txPr', 1000, 1)}<c:crossAx val="101"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`
      + `<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/><c:spPr>${solid(12700)}</c:spPr>${font('txPr', fx > .2 ? 750 : ch.avg ? 800 : 900, 1)}</c:dTable><c:spPr><a:noFill/>${solid(25400)}</c:spPr></c:plotArea><c:plotVisOnly val="0"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>${solid(25400)}</c:spPr>${font('txPr', 1000, 0)}</c:chartSpace>`;
  }
  const anchor = (at, body) => { const p = (tag, r, ro, c, co) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>${Math.round(co * 9525)}</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>${Math.round(ro * 9525)}</xdr:rowOff></xdr:${tag}>`; return `<xdr:twoCellAnchor>${p('from', at.r, at.ro, at.c, at.co)}${p('to', at.r2, at.ro2, at.c2, at.co2)}${body}<xdr:clientData/></xdr:twoCellAnchor>`; };
  const arrowsOf = ch => [...ch.shapes, ...(ch.result && ch.resultAt ? [{ kind: ch.result, at: ch.resultAt, result: true }] : [])];
  M.hasCharts = book => book.sheets.some(s => s.chart && M.chartData(book, s.chart));
  M.writeCharts = async function (zip, book) {
    const [text, paths] = await sheetPaths(zip), REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    const NEW = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`, addRel = async (p, tag) => zip.file(p, (await text(p) || NEW).replace('</Relationships>', tag + '</Relationships>'));
    let types = await text('[Content_Types].xml'), n = 0;
    const type = (p, t) => { types = types.replace('</Types>', `<Override PartName="/${p}" ContentType="application/vnd.openxmlformats-officedocument.${t}+xml"/></Types>`); };
    for (let i = 0; i < book.sheets.length; i++) {
      const ch = book.sheets[i].chart; if (!ch || !M.chartData(book, ch)) continue; n++;
      const t = relOf(await text(relsPath(paths[i])), x => /\/drawing"/.test(x)); let dp = t && join(paths[i], t);
      if (!dp) { // no picture on this sheet, so ExcelJS made no drawing for it
        dp = `xl/drawings/drawingTrend${n}.xml`; type(dp, 'drawing'); zip.file(dp, `${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"></xdr:wsDr>`);
        await addRel(relsPath(paths[i]), `<Relationship Id="rIdTrend" Type="${REL}/drawing" Target="../drawings/drawingTrend${n}.xml"/>`);
        zip.file(paths[i], (await text(paths[i])).replace(/<legacyDrawing\b|<tableParts\b|<extLst\b|<\/worksheet>/, m => `<drawing xmlns:r="${REL}" r:id="rIdTrend"/>` + m));
      }
      const cp = `xl/charts/chart${n}.xml`, user = ch.user && ch.xml; zip.file(cp, chartXml(book, ch).replace('</c:chartSpace>', m => (user ? `<c:userShapes xmlns:r="${REL}" r:id="rIdUser"/>` : '') + m));
      if (user) { const up = `xl/drawings/drawingChart${n}.xml`; zip.file(up, ch.user); type(up, 'drawingml.chartshapes'); await addRel(relsPath(cp), `<Relationship Id="rIdUser" Type="${REL}/chartUserShapes" Target="../drawings/drawingChart${n}.xml"/>`); } type(cp, 'drawingml.chart');
      await addRel(relsPath(dp), `<Relationship Id="rIdChart" Type="${REL}/chart" Target="../charts/chart${n}.xml"/>`);
      const body = anchor(ch.at, `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="1001" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="rIdChart"/></a:graphicData></a:graphic></xdr:graphicFrame>`)
        + arrowsOf(ch).map((s, k) => anchor(s.at, `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${1002 + k}" name="${s.result ? 'Performance result' : 'Arrow ' + (k + 1)}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="285750" cy="552450"/></a:xfrm><a:prstGeom prst="${s.kind}Arrow"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${COLOR[s.kind]}"/></a:solidFill>${line('000000', 9525)}</xdr:spPr></xdr:sp>`)).join('');
      zip.file(dp, (await text(dp)).replace('</xdr:wsDr>', body + '</xdr:wsDr>'));
    }
    zip.file('[Content_Types].xml', types);
  };

  /* ---------- on the screen ---------- */
  function scaleOf(max) { if (!(max > 0)) return [1, 1]; const raw = max / 6, p = 10 ** Math.floor(Math.log10(raw)), step = [1, 2, 5, 10].map(k => k * p).find(k => k >= raw); let top = Math.ceil(max / step) * step; if (top - max < step * .3) top += step; return [top, step]; }
  M.chartSvg = function (book, ch, W, H) {
    const data = book.sheets.find(s => s.name === ch.src); ch = { ...ch, series: ch.series.map(s => ({ ...s, name: nameOf(data, ch, s) })) }; // today's names
    const d = M.chartData(book, ch), n = d ? d.cats.length : 0, T = (x, y, s, size, o = '') => `<text x="${x}" y="${y}" font-size="${size}" ${o}>${esc(s)}</text>`;
    let o = `<rect x="1" y="1" width="${W - 2}" height="${H - 2}" fill="#fff" stroke="#000" stroke-width="2"/>`;
    const note = s => o + T(W / 2, H / 2, s, 16, 'text-anchor="middle" fill="#555"');
    if (!d) return note(`The sheet "${ch.src}" with the figures is missing.`);
    if (!d.values.some(l => l.some(v => v != null))) return note(ch.across ? 'The chart appears here after you enter the figures in the table at the bottom.' : `The chart appears here after you enter the figures in the sheet "${ch.src}".`);
    const x0 = Math.max(150, W * .198, nameRoom(ch)), w = W * (ch.right ? .93 : .968) - x0, y0 = H * .1, h = H * .62, y1 = y0 + h, step = w / n, rh = Math.min(19, H * .27 / (ch.series.length + 1)), all = d.values.flat().filter(v => v != null), high = Math.max(0, ...all), lo = ch.min && ch.axis && high <= ch.axis[0] && Math.min(...all) >= ch.min ? ch.min : 0, [top, unit] = ch.axis && high <= ch.axis[0] ? ch.axis : ch.step && high / ch.step <= 12 ? [Math.max(1, Math.ceil(high / ch.step)) * ch.step, ch.step] : scaleOf(high);
    const size = Math.max(6, Math.min(12, step / 4.6)), Y = v => y1 - (Math.max(lo, v) - lo) / (top - lo) * h, base = Y(0), X = i => x0 + step * (i + .5), num = v => d.pct ? +(v * 100).toPrecision(6) + '%' : String(+v.toPrecision(10));
    if (ch.head) o += T(W / 2, y0 * .62, ch.head, 14, 'text-anchor="middle"');
    const over = (s, i) => s.show ? d.values[i].map((v, k) => v == null ? '' : T(X(k), Y(v) - 6, num(v), 11, 'text-anchor="middle"')).join('') : '';
    const ax = ch.right ? x0 + w : x0; for (let k = 0; lo + k * unit <= top + unit / 1e6; k++) { const v = lo + k * unit; o += `<path d="M${ax - 5} ${Y(v)}h10" stroke="#000" stroke-width="2"/>` + T(ch.right ? ax + 9 : ax - 9, Y(v) + 4.5, num(v), 13, `text-anchor="${ch.right ? 'start' : 'end'}" font-weight="700"`); }
    if (ch.title) o += `<text transform="translate(${x0 * .45} ${y0 + h / 2}) rotate(-90)" text-anchor="middle" font-size="11" font-weight="700">${esc(ch.title)}</text>`;
    const bars = ch.series.filter(s => s.kind === 'bar').length, bw = step / (bars + 3); let b = 0;
    ch.series.forEach((s, i) => { if (s.kind !== 'bar') return; d.values[i].forEach((v, k) => { if (v != null) o += `<rect data-bar="${k}" x="${X(k) - bw * bars / 2 + bw * b}" y="${Math.min(Y(v), base)}" width="${bw}" height="${Math.abs(base - Y(v))}" fill="#${s.color}"${/^(FFFFCC|CCFFFF)$/i.test(s.color) ? ' stroke="#000"' : ''}/>`; }); o += over(s, i); b++; });
    ch.series.forEach((s, i) => { if (s.kind !== 'line') return; let p = '', on = false; d.values[i].forEach((v, k) => { p += v == null ? '' : `${on ? 'L' : 'M'}${X(k)} ${Y(v)}`; on = v != null; }); o += `<path d="${p}" fill="none" stroke="#${s.color}" stroke-width="${s.thin ? 1.2 : 2.7}"/>`; if (!s.thin) d.values[i].forEach((v, k) => { if (v != null) o += `<path data-point="${k}" d="M${X(k)} ${Y(v) - 6}l6 6-6 6-6-6z" fill="#${s.color}"/>`; }); });
    o += `<rect x="${x0}" y="${y0}" width="${w}" height="${h}" fill="none" stroke="#000" stroke-width="2.5"/>`;
    (ch.notes || []).forEach(k => { const bx = k.x * W, bw = (k.x2 - k.x) * W, by = k.y * H, bh = Math.max(16, (k.y2 - k.y) * H); o += `<rect x="${bx}" y="${by}" width="${bw}" height="${bh}" fill="#fff" stroke="#000"/>` + T(bx + bw / 2, by + bh / 2 + 4.5, k.t, Math.min(13, bw / k.t.length * 1.3), 'text-anchor="middle" font-weight="700"'); });
    // The table of figures under the chart
    const left = Math.max(8, x0 - Math.max(150, nameRoom(ch) - 10)), yb = y1 + rh * (ch.series.length + 1);
    o += `<path d="M${x0} ${y1 + rh}H${left}V${yb}H${x0 + w}V${y1}M${left} ${y1 + rh}H${x0 + w}${ch.series.map((s, i) => `M${left} ${y1 + rh * (i + 2)}H${x0 + w}`).join('')}${Array.from({ length: n }, (_, i) => `M${x0 + step * i} ${y1}V${yb}`).join('')}" fill="none" stroke="#000" stroke-width="1.4"/>`;
    d.labels.forEach((t, i) => { o += T(X(i), y1 + rh * .74, t, Math.min(size, rh * .8), 'text-anchor="middle" font-weight="700"'); });
    ch.series.forEach((s, i) => { const y = y1 + rh * (i + 1); o += (ch.plain || s.kind === 'bar' && /^FFFFFF$/i.test(s.color) ? '' : s.kind === 'bar' ? `<rect x="${left + 4}" y="${y + rh / 2 - 4}" width="28" height="8" fill="#${s.color}" stroke="#000" stroke-width=".7"/>` : `<path d="M${left + 4} ${y + rh / 2}h28" stroke="#${s.color}" stroke-width="${s.thin ? 1.2 : 2.5}"/>${s.thin ? '' : `<path d="M${left + 18} ${y + rh / 2 - 5}l5 5-5 5-5-5z" fill="#${s.color}"/>`}`) + T(left + 36, y + rh * .74, s.name, Math.min(12, rh * .8), 'font-weight="700"'); d.values[i].forEach((v, k) => { if (v != null) o += T(X(k), y + rh * .74, num(v), Math.min(size, rh * .8), 'text-anchor="middle" font-weight="700"'); }); });
    return o;
  };
  M.arrowSvg = (kind, W, H) => { const k = Math.min(H / 2, W / 2), a = W / 4, p = [[W / 2, 1], [W - 1, k], [W - a, k], [W - a, H - 1], [a, H - 1], [a, k], [1, k]].map(([x, y]) => `${x},${kind === 'up' ? y : H - y}`).join(' '); return `<polygon points="${p}" fill="#${COLOR[kind]}" stroke="#000"/>`; };
  M.arrowsOf = arrowsOf;
})(typeof window !== 'undefined' ? window : globalThis);
