(function () {
  'use strict';
  const M = window.MOP, $ = id => document.getElementById(id), doc = document;
  // One entry per tab. Each has its own workbook, saved work, undo history and download.
  const MODULES = [
    { id: 'performance', name: 'Measurement of Performance', key: 'mop-website-v1', template: window.MOP_TEMPLATE, zoom: 60 },
    { id: 'external-documents', name: 'List of External Documents', key: 'mop-external-documents-v1', template: window.EXTERNAL_TEMPLATE, zoom: 100, fill: true },
    { id: 'document-issue', name: 'Document Issue Register', key: 'mop-document-issue-v1', template: window.ISSUE_TEMPLATE, zoom: 100, fill: true },
    { id: 'customer-complaints', name: 'Customer Complaint Register', key: 'mop-customer-complaints-v1', template: window.COMPLAINT_TEMPLATE, zoom: 60 },
    { id: 'rework', name: 'Rework Register', key: 'mop-rework-v1', template: window.REWORK_TEMPLATE, zoom: 100 },
    { id: 'poka-yoke', name: 'List of Poka Yoke', key: 'mop-poka-yoke-v1', template: window.POKAYOKE_TEMPLATE, zoom: 100, fill: true },
    { id: 'calibration', name: 'Calibration Schedule', key: 'mop-calibration-v1', template: window.CALIBRATION_TEMPLATE, zoom: 60, fill: true },
    { id: 'drawing-list', name: 'Master List of Drawing', key: 'mop-drawing-list-v1', template: window.DRAWING_TEMPLATE, zoom: 100, fill: true },
    { id: 'iqa-checklist', name: 'IQA Checklist', key: 'mop-iqa-checklist-v1', template: window.IQA_TEMPLATE, zoom: 100, fill: true },
    // A group is a main tab; its entries are the sub tabs below it.
    { id: 'hr-cost-of-training', group: 'HR', name: 'Cost of Training', key: 'mop-hr-cost-of-training-v1', template: window.HR_TRAINING_TEMPLATE, zoom: 130, fill: true },
    { id: 'hr-absenteeism', group: 'HR', name: 'Absenteeism', key: 'mop-hr-absenteeism-v2', before: 'mop-hr-absenteeism-v1', template: window.HR_TEMPLATES['absenteeism'], zoom: 130, fill: true },
    { id: 'hr-continual-improvement', group: 'HR', name: 'Continual Improvement', key: 'mop-hr-continual-improvement-v2', before: 'mop-hr-continual-improvement-v1', template: window.HR_TEMPLATES['continual-improvement'], zoom: 130, fill: true },
    { id: 'hr-employee-satisfaction', group: 'HR', name: 'Employee Satisfaction Level', key: 'mop-hr-employee-satisfaction-v2', before: 'mop-hr-employee-satisfaction-v1', template: window.HR_TEMPLATES['employee-satisfaction'], zoom: 130, fill: true },
    { id: 'hr-house-keeping', group: 'HR', name: 'House Keeping Levels', key: 'mop-hr-house-keeping-v2', before: 'mop-hr-house-keeping-v1', template: window.HR_TEMPLATES['house-keeping'], zoom: 130, fill: true },
    { id: 'hr-safety', group: 'HR', name: 'Safety (Accident)', key: 'mop-hr-safety-v2', before: 'mop-hr-safety-v1', template: window.HR_TEMPLATES['safety'], zoom: 130, fill: true },
    { id: 'hr-training-hours', group: 'HR', name: 'Training Hours', key: 'mop-hr-training-hours-v2', before: 'mop-hr-training-hours-v1', template: window.HR_TEMPLATES['training-hours'], zoom: 130, fill: true },
    { id: 'hr-training-planned', group: 'HR', name: 'Training Planned vs Achieved', key: 'mop-hr-training-planned-v2', before: 'mop-hr-training-planned-v1', template: window.HR_TEMPLATES['training-planned'], zoom: 130, fill: true },
    { id: 'quality-mrm', group: 'Quality', name: 'Actions Proposed vs Completed (MRM)', key: 'mop-quality-mrm-v1', template: window.QUALITY_TEMPLATES['mrm'], zoom: 130, fill: true },
    { id: 'quality-calibration-plan', group: 'Quality', name: 'Calibration Plan vs Actual', key: 'mop-quality-calibration-plan-v1', template: window.QUALITY_TEMPLATES['calibration-plan'], zoom: 130, fill: true },
    { id: 'quality-copq', group: 'Quality', name: 'Cost of Poor Quality', key: 'mop-quality-copq-v1', template: window.QUALITY_TEMPLATES['copq'], zoom: 130, fill: true },
    { id: 'quality-customer-end-ppm', group: 'Quality', name: 'Customer End PPM', key: 'mop-quality-customer-end-ppm-v1', template: window.QUALITY_TEMPLATES['customer-end-ppm'], zoom: 130, fill: true },
    { id: 'quality-customer-complaint', group: 'Quality', name: 'Customer Complaint', key: 'mop-quality-customer-complaint-v1', template: window.QUALITY_TEMPLATES['customer-complaint'], zoom: 130, fill: true },
    { id: 'quality-final-rejection', group: 'Quality', name: 'Final Rejection', key: 'mop-quality-final-rejection-v1', template: window.QUALITY_TEMPLATES['final-rejection'], zoom: 130, fill: true },
    { id: 'quality-inhouse-rejection', group: 'Quality', name: 'In-house Rejection', key: 'mop-quality-inhouse-rejection-v1', template: window.QUALITY_TEMPLATES['inhouse-rejection'], zoom: 130, fill: true },
    { id: 'quality-nc', group: 'Quality', name: "No. of NC's", key: 'mop-quality-nc-v1', template: window.QUALITY_TEMPLATES['nc'], zoom: 130, fill: true },
    { id: 'quality-rework', group: 'Quality', name: 'Rework', key: 'mop-quality-rework-v1', template: window.QUALITY_TEMPLATES['rework'], zoom: 130, fill: true },
    { id: 'quality-warranty-claim', group: 'Quality', name: 'Warranty Claim', key: 'mop-quality-warranty-claim-v1', template: window.QUALITY_TEMPLATES['warranty-claim'], zoom: 130, fill: true },
    { id: 'npd-fixture-calibration', group: 'NPD', name: 'Fixture Calibration Plan vs Actual', key: 'mop-npd-fixture-calibration-v1', template: window.NPD_TEMPLATES['fixture-calibration'], zoom: 130, fill: true },
    { id: 'npd-new-tools', group: 'NPD', name: 'New Tools, Jigs, Fixtures Developed On-time', key: 'mop-npd-new-tools-v1', template: window.NPD_TEMPLATES['new-tools'], zoom: 130, fill: true },
    { id: 'npd-npd-plan', group: 'NPD', name: 'NPD Plan vs Actual', key: 'mop-npd-npd-plan-v1', template: window.NPD_TEMPLATES['npd-plan'], zoom: 130, fill: true },
    { id: 'marketing-delivery-performance', group: 'Marketing', name: 'Delivery Performance Trend', key: 'mop-marketing-delivery-performance-v1', template: window.MARKETING_TEMPLATES['delivery-performance'], zoom: 130, fill: true },
    { id: 'marketing-export-parts', group: 'Marketing', name: 'Export Parts', key: 'mop-marketing-export-parts-v1', template: window.MARKETING_TEMPLATES['export-parts'], zoom: 130, fill: true },
    { id: 'marketing-oe-parts', group: 'Marketing', name: 'OE Parts', key: 'mop-marketing-oe-parts-v1', template: window.MARKETING_TEMPLATES['oe-parts'], zoom: 130, fill: true },
    { id: 'marketing-turn-over', group: 'Marketing', name: 'Turn Over Trend', key: 'mop-marketing-turn-over-v1', template: window.MARKETING_TEMPLATES['turn-over'], zoom: 130, fill: true }
  ];
  let mod = MODULES[0];
  // The boxes for the page footer: input, part of the sheet, field.
  const FOOT = [['footFormat', 'foot', 'format'], ['footRev', 'foot', 'rev'], ['footPrepared', 'sign', 'prepared'], ['footApproved', 'sign', 'approved']];
  const HEAD = 30, SIDE = 54, PX = 96 / 72;
  let book, media, tab = 0, zoom = 60;
  let sel = { r: 0, c: 0, r2: 0, c2: 0 };
  let oldSheet = false; // saved work still has the dropped "(2)" sheet with entries in it
  let undo = [], redo = [], editing = null, calc = null;
  const sheet = () => book.sheets[tab];
  const styleAt = (r, c) => { const x = M.cell(sheet(), r, c); return (x && book.styles[x.s]) || {}; };

  /* ---------- saving ---------- */
  function save() {
    try {
      const used = {}; book.sheets.forEach(s => s.images.forEach(g => { if (media[g.media]) used[g.media] = media[g.media]; })); // not the removed photos
      localStorage.setItem(mod.key, JSON.stringify({ book, media: used, tab, zoom, view, userBreaks: 1, issueSheets: 4 }));
      $('saved').className = '';
      $('saved').textContent = 'Saved in this browser at ' + new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    } catch (e) {
      $('saved').className = 'bad';
      $('saved').textContent = 'Could not save in this browser. Download the Excel to keep your work.';
    }
  }
  // Spelling mistakes in the names and labels of the Quality and NPD files, corrected in work saved earlier. Names typed by the user are left alone.
  function correctNames(b) {
    const f = { 'CUSTOEMR END PPM': 'CUSTOMER END PPM', 'COST OF POOR QUALITY TERND': 'COST OF POOR QUALITY TREND', "NO. OF NC'S TERND": "NO. OF NC'S TREND", 'WARRANTY CLAIM TERND': 'WARRANTY CLAIM TREND' }, base = (b.file || '').replace(/\.xlsx$/i, '');
    if (f[base]) b.file = b.file.replace(base, f[base]);
    const bad = 'In Proess Rejection PPM', good = 'In Process Rejection PPM';
    b.sheets.forEach(s => { s.rows.forEach(r => r.cells.forEach(x => { if (x && x.v === bad) x.v = good; })); if (s.chart) s.chart.series.forEach(k => { if (k.name === bad) k.name = good; }); });
    for (const [was, now] of [['CUTOMER END PPM (2)', 'CUSTOMER END PPM (2)'], ['SPPLIER ', 'SUPPLIER']]) {
      const sh = b.sheets.find(s => s.name === was); if (!sh || b.sheets.some(s => s.name === now)) continue;
      sh.name = now; b.sheets.forEach(s => { if (s.chart && s.chart.src === was) { s.chart.src = now; if (s.chart.xml) s.chart.xml = s.chart.xml.split(was).join(now); } });
    }
    // The heading over the middle column was empty in the NPD files.
    const data = mod.group === 'NPD' && b.sheets.find(s => s.name === 'SUPPLIER'), head = data && M.cell(data, 3, 1);
    if (head && (head.v == null || head.v === '')) { head.v = 'ACTUAL'; head.k = 1; }
  }
  function load() {
    let d = null;
    try { d = JSON.parse(localStorage.getItem(mod.key)); } catch (e) { /* unreadable: start from the template */ }
    const fresh = !d || !d.book || !d.book.sheets || !d.book.sheets.length;
    if (fresh) d = M.clone(mod.template);
    if (!fresh && mod.id === 'performance' && !d.userBreaks) M.dropExampleBreaks(d.book);
    if (!fresh && (mod.group === 'Quality' || mod.group === 'NPD')) correctNames(d.book);
    if (!fresh && mod.group === 'Marketing') M.fixMarketing(d.book);
    book = M.lockFormat(M.fixActionPlan(d.book)); media = d.media; zoom = d.zoom || mod.zoom; view = d.view || 'fit';
    tab = d.tab || 0; oldSheet = false;
    // The updated register no longer has the "(2)" sheet. Saved work loses it once; if something was entered in it, the user is asked.
    if (!fresh && mod.id === 'document-issue' && d.issueSheets !== 4) {
      const i = book.sheets.findIndex(s => s.name === 'Document Issue Register (2)');
      const filled = i >= 0 && (book.sheets[i].images.length > 1 || book.sheets[i].rows.some(r => r.cells.some(c => c && c.k !== 1 && c.v != null && !['', 'MICRO-TECH CNC PVT LTD', 'DOCUMENT ISSUE REGISTER'].includes(c.v))));
      if (i >= 0 && !filled && book.sheets.length > 1) { book.sheets.splice(i, 1); if (tab > i) tab--; }
      oldSheet = i >= 0 && filled;
    }
    if (fresh && mod.before) { try { carryOver(JSON.parse(localStorage.getItem(mod.before))); } catch (e) { console.error(e); } }
    tab = Math.min(tab, book.sheets.length - 1);
    $('saved').textContent = fresh ? 'Changes save automatically in this browser' : 'Restored your last saved work';
  }
  // The HR registers first had a layout of their own. Anything typed there moves to the same place in the layout of the Excel files.
  function carryOver(old) {
    if (!old || !old.book) return;
    const trend = b => b.sheets.find(s => s.chart), figures = b => b.sheets.find(s => !s.chart), from = figures(old.book), ot = trend(old.book), nt = trend(book), to = figures(book), typed = x => x && x.f == null && x.v != null && x.v !== '' && !x.k;
    if (from) {
      const T = from.titleRows, end = M.averageRow(from), n = (end < 0 ? from.rows.length : end) - T, wideForm = from.cols.length > 5, ch = nt.chart, place = c => wideForm ? c + 1 : to.titleRows === 4 ? c : [1, 13, 14][c];
      if (to && n > 12) { const b = to.titleRows + 11; M.insert(to, 'r', b - (n - 12) + 1, b, true); M.refill(to, b + 1, b + n - 12, () => null); }
      for (let i = 0; i < n; i++) from.rows[T + i].cells.forEach((x, c) => {
        if (!typed(x)) return;
        const r = ch.across ? [ch.cat, ch.series[0].c, ch.series[1].c][c] : to.titleRows + i, k = ch.across ? ch.across.from + i : place(c);
        if (r == null || k == null || ch.across && k > ch.across.to) return;
        const y = M.ensure(ch.across ? nt : to, r, k); y.v = x.v; delete y.f;
      });
      const year = from.rows[1].cells[0], own = to && to.rows[1].cells.find(x => x && x.k === 2); if (year && year.k === 2 && own) own.v = (own.p + ' ' + year.v.slice(year.v.indexOf(year.p) + year.p.length).trim()).trim();
    }
    if (ot) {
      ot.rows.forEach((row, r) => row.cells.forEach((x, c) => { if (!x || x.v == null || x.k === 1 || r >= 36 || !nt.rows[r]) return; const y = M.ensure(nt, r, c); if (!y.k) y.v = x.v; else if (y.k === 2 && x.k === 2) y.v = (y.p + ' ' + x.v.slice(x.p.length).trim()).trim(); }));
      ot.images.filter(g => g.r > 0).forEach(g => { media = { ...media, [g.media]: old.media[g.media] }; nt.images.push(g); }); nt.chart.result = ot.chart.result;
    }
  }
  // Every change goes through here so that it can be undone.
  function change(fn, message) {
    const before = JSON.stringify({ book, tab }), oldMedia = media;
    fn();
    const now = JSON.stringify({ book, tab });
    if (now === before) return;
    undo.push([before, oldMedia]); if (undo.length > 60) undo.shift(); redo = [];
    render(); save(); if (message) toast(message);
  }
  function travel(from, to) {
    if (!from.length) return;
    to.push([JSON.stringify({ book, tab }), media]);
    const [s, md] = from.pop(); ({ book, tab } = JSON.parse(s)); media = md;
    $('toast').hidden = true; $('fname').value = fileName(); render(); save();
  }
  let timer;
  function toast(text, plain) {
    $('toast').querySelector('span').textContent = text; $('toast').querySelector('button').hidden = !!plain;
    $('toast').hidden = false; clearTimeout(timer); timer = setTimeout(() => $('toast').hidden = true, 6000);
  }

  const FIXED = 'This is part of the fixed format and cannot be changed.';
  const locked = (r, c) => { const x = M.cell(sheet(), r, c); return !!(x && x.k === 1); };
  // What the user may edit in a cell: for a labelled line, only the part after the label.
  const rawText = (r, c) => { const x = M.cell(sheet(), r, c); return x && x.k === 2 ? x.v.slice(x.v.indexOf(x.p) + x.p.length).trim() : M.editText(x, styleAt(r, c).numFmt); };

  /* ---------- drawing ---------- */
  // fill: the columns are spread over the screen's width. Only the view changes; the Excel keeps its own widths.
  // view: 'fit' picks the zoom at which all columns are in sight; a page that is only a little too tall, fits in height too.
  let wide = 1, view = 'fit', squeezed = null;
  function fitWidth() {
    if (drag) return; // steady while a column is being resized
    const sh = sheet(), fit = view === 'fit', fill = mod.fill || fit, labels = fill && sh.rows.some(x => x.br) ? 90 : 5; // room for the page labels, or for the last column's resize handle
    const W = $('scroll').clientWidth - 1, H = $('scroll').offsetHeight - 2, natural = sum(sh.cols, plainPx, 0, sh.cols.length), least = mod.fill ? .9 : 1;
    squeezed = null;
    if (fit) {
      zoom = Math.min(mod.zoom, W / (SIDE + labels + natural * least) * 100);
      const all = HEAD + sum(sh.rows, rowPx, 0, sh.rows.length), z = H / all * 100;
      if (sh.chart) {
        // A trend page fills the width at a readable size and scrolls down. Where its figures stay in view at the bottom, the chart is made to fit above them.
        zoom = Math.min(zoom, Math.max(90, H / 4)); // on a low screen a little smaller, so that the chart is seen whole
        const { r, r2 } = sh.chart.at, rows = sh.rows.slice(r, r2 + 1), was = sum(rows, rowPx, 0, rows.length), foot = bottomRows(sh);
        if (foot.length) { const k = Math.max(Math.min(was, 235), H / zoom * 100 - HEAD - foot.reduce((n, x) => n + rowPx(sh.rows[x]), 0) - 8) / was; if (k < 1) squeezed = { rows: new Set(rows), k }; }
      } else if (z < zoom && z >= zoom * .75) zoom = z;
      zoom = Math.max(25, Math.floor(zoom * 10) / 10);
    }
    $('sheet').style.paddingRight = fill ? '0' : '';  $('sheet').style.paddingBottom = fit && !sh.cols.some(x => x.br) ? '0' : ''; // room for the labels of column breaks
    wide = fill ? Math.max(least, (W / (zoom / 100) - labels - SIDE) / natural) : 1;
  }
  window.addEventListener('resize', () => { if ((mod.fill || view === 'fit') && !editing) render(); });
  // Columns hidden in the Excel are only a thin strip next to the figures of a chart.
  const plainPx = c => c.hidden && M.isChartData(book, sheet()) ? 6 : M.colPx(c.w), colPx = c => plainPx(c) * wide, rowPx = r => r.h * PX * (squeezed && squeezed.rows.has(r) ? squeezed.k : 1);
  const sum = (list, fn, a, b) => { let n = 0; for (let i = a; i < b; i++) n += fn(list[i]); return n; };
  const css = c => c && c.argb ? '#' + c.argb.slice(-6) : '';
  const LINE = { hair: 1, thin: 1, dotted: 1, dashed: 1, medium: 2, thick: 3, double: 3 };
  // The row holding the signatures stays in view at the bottom.
  const signatureRow = sh => sh.rows.findIndex((row, r) => r >= sh.titleRows && row.cells.some(x => x && x.k && M.isSignature(x)));
  // Rows that stay in view at the bottom: the signatures, or the figures that stand below a trend page.
  function bottomRows(sh) {
    if (sh.chart) {
      const list = sh.chart.across ? sh.rows.map((x, r) => r).slice(sh.chart.cat) : [];
      return sum(list, r => sh.rows[r].h * PX, 0, list.length) > 160 ? [] : list; // a long list of customers would cover the chart
    }
    const s = signatureRow(sh); return s >= 0 ? [s] : [];
  }
  const PLAN = css({ argb: M.MARK.P });
  // Which tools this sheet has. Done before measuring, because they take room from the sheet.
  function showTools() {
    const sh = sheet();
    $('markTools').hidden = !sh.cols.some((k, c) => M.markOf(sh, c));
    $('footBox').hidden = !sh.foot && !sh.sign; $('picTools').hidden = !sh.chart && M.imageCol(sh) < 0 && !M.photosIn(sh, 0, 0, sh.rows.length, sh.cols.length).length;
    $('downloadSheet').hidden = book.sheets.length < 2; if (!$('download').disabled) $('download').textContent = book.sheets.length < 2 ? 'Download Excel' : 'Download all sheets';
    $('trendTools').hidden = !sh.chart; $('colTools').hidden = !!sh.chart; $('rowTools').hidden = !!sh.chart || !!M.sideways(book, sh); // a trend page has a fixed layout
  }
  // First of the heading rows that stay in view. Headings taller than half the screen scroll away, except the column names.
  function pinFrom(sh) {
    if (sh.chart) return sh.titleRows; // a trend page scrolls as a whole
    if (!sh.titleRows || sum(sh.rows, rowPx, 0, sh.titleRows) * zoom / 100 < $('scroll').offsetHeight * .5) return 0;
    const last = sh.titleRows - 1; return sh.merges.reduce((n, m) => m[2] === last ? Math.min(n, m[0]) : n, last);
  }
  function render() {
    const sh = sheet(), R = sh.rows.length, C = sh.cols.length;
    calc = M.calculator(sh); M.fitPhotos(sh); showTools(); fitWidth();
    clampSel();
    const covered = new Set(), span = new Map();
    sh.merges.forEach(m => { span.set(m[0] + ',' + m[1], m); for (let r = m[0]; r <= m[2]; r++) for (let c = m[1]; c <= m[3]; c++) if (r !== m[0] || c !== m[1]) covered.add(r + ',' + c); });
    const table = document.createElement('table'), cg = table.appendChild(document.createElement('colgroup'));
    const width = SIDE + sum(sh.cols, colPx, 0, C); table.style.width = width + 'px';
    const col = w => { const x = document.createElement('col'); x.style.width = w + 'px'; cg.append(x); };
    col(SIDE); sh.cols.forEach(c => col(colPx(c)));
    const hr = table.createTHead().insertRow(), th = (t, cls) => { const x = document.createElement('th'); x.textContent = t; if (cls) x.className = cls; return x; };
    hr.append(th('', 'corner'));
    sh.cols.forEach((k, c) => { const x = th(M.colName(c), k.hidden ? 'off' : ''); x.dataset.col = c; if (k.hidden) x.title = 'Hidden in the Excel file'; x.append(document.createElement('i')); hr.append(x); });
    const body = table.createTBody(), left = [], top = [];
    sh.cols.forEach((k, c) => left.push(SIDE + sum(sh.cols, colPx, 0, c))); sh.rows.forEach((k, r) => top.push(HEAD + sum(sh.rows, rowPx, 0, r)));
    const verdict = M.verdictCol(sh), frozenCols = Math.min(sh.titleCols, 3);
    const edge = (r, c, side) => { const b = styleAt(r, c).border; return b && b[side] && b[side].style ? b[side] : null; };
    const pin = pinFrom(sh), pinTop = r => top[r] - top[pin] + HEAD + 'px';
    const foot = bottomRows(sh), under = r => foot.filter(x => x > r).reduce((n, x) => n + rowPx(sh.rows[x]), 0);
    for (let c = 0; c < frozenCols; c++) Object.assign(hr.cells[c + 1].style, { left: left[c] + 'px', zIndex: 7 });
    for (let r = 0; r < R; r++) {
      const tr = body.insertRow(); if (foot.includes(r)) tr.className = r === foot[0] ? 'sign' : 'sign more'; tr.style.height = rowPx(sh.rows[r]) + 'px';
      const h = th(r + 1); h.dataset.row = r; if (squeezed && squeezed.rows.has(sh.rows[r])) h.className = 'thin'; h.append(document.createElement('i')); if (r < sh.titleRows && r >= pin) Object.assign(h.style, { top: pinTop(r), zIndex: 7 }); tr.append(h);
      for (let c = 0; c < C; c++) {
        if (covered.has(r + ',' + c)) continue;
        const td = tr.insertCell(), m = span.get(r + ',' + c), er = m ? m[2] : r, ec = m ? m[3] : c, st = styleAt(r, c), v = calc(r, c);
        td.dataset.r = r; td.dataset.c = c;
        if (m) { td.rowSpan = er - r + 1; td.colSpan = ec - c + 1; }
        const fr = er < sh.titleRows && r >= pin, fc = ec < frozenCols;
        if (fr || fc) { td.className = 'fix' + (fr && fc ? ' both' : fr ? ' head' : ''); if (fr) td.style.top = pinTop(r); if (fc) td.style.left = left[c] + 'px'; }
        // Each cell draws its right and bottom edge; a neighbour's left/top border counts as the same line.
        const line = (a, b, name) => { const x = a || b; if (x) td.style['border' + name] = `${LINE[x.style] || 1}px ${/dot|dash|double/i.test(x.style) ? x.style.replace(/.*dash.*/i, 'dashed').replace(/.*dot.*/i, 'dotted') : 'solid'} ${css(x.color) || '#20262e'}`; };
        line(edge(r, ec, 'right'), ec + 1 < C && edge(r, ec + 1, 'left'), 'Right');
        line(edge(er, c, 'bottom'), er + 1 < R && edge(er + 1, c, 'top'), 'Bottom');
        const f = st.font || {}, al = st.alignment || {}, fill = st.fill && st.fill.pattern === 'solid' && css(st.fill.fgColor);
        if (fill) { td.style.background = fill; if (fill === PLAN) td.classList.add('tint'); }
        td.style.font = `${f.italic ? 'italic ' : ''}${f.bold ? '700 ' : ''}${(f.size || 11) * PX}px/1.2 "${(f.name || 'Arial').replace(/["\\;]/g, '')}", Arial, sans-serif`;
        if (css(f.color)) td.style.color = css(f.color);
        if (typeof v === 'number' && M.isDays(M.cell(sh, r, c))) { const d = M.DAYS.find(x => v < x[0]); td.style.background = css({ argb: d[1] }); td.style.color = css({ argb: d[2] }); }
        if (c === verdict && r >= sh.titleRows && typeof v === 'string' && v.toUpperCase() === 'NC') { td.style.color = '#ff0000'; td.style.fontWeight = '700'; }
        if (f.underline) td.style.textDecoration = 'underline';
        const box = document.createElement('div'), txt = document.createElement('span'), text = M.format(v, st.numFmt);
        const hor = al.horizontal && al.horizontal !== 'general' ? al.horizontal : typeof v === 'number' ? 'right' : 'left';
        const ha = /^center/.test(hor) ? 'center' : hor === 'right' ? 'right' : 'left';
        box.style.height = sum(sh.rows, rowPx, r, er + 1) - 2 + 'px';
        box.style.justifyContent = ha === 'center' ? 'center' : ha === 'right' ? 'flex-end' : 'flex-start';
        box.style.alignItems = al.vertical === 'middle' ? 'center' : al.vertical === 'top' ? 'flex-start' : 'flex-end';
        td.style.textAlign = ha; txt.style.whiteSpace = al.wrapText ? 'pre-wrap' : 'pre'; txt.style.overflowWrap = 'anywhere';
        const next = M.cell(sh, r, ec + 1);
        if (!al.wrapText && !m && ha === 'left' && typeof v === 'string' && ec + 1 < C && (!next || (next.v == null && next.f == null)) && !covered.has(r + ',' + (ec + 1))) { box.className = 'spill'; td.classList.add('over'); txt.style.maxWidth = 'none'; }
        if (locked(r, c)) { td.classList.add('lock'); td.title = 'Fixed format'; }
        if (v && v.error) td.classList.add('err');
        txt.textContent = text; box.append(txt); td.append(box);
      }
    }
    if (foot.length > 1) foot.forEach(r => [...body.rows[r].cells].forEach(x => { x.style.bottom = under(r) + 'px'; }));
    const host = $('sheet'); host.style.zoom = zoom / 100; host.style.setProperty('--mark', Math.max(12, 1020 / zoom) + 'px'); host.replaceChildren(table);
    sh.images.forEach(g => { if (!media[g.media]) return; const i = new Image(); i.className = g.r < sh.titleRows && g.r >= pin ? 'pic' : 'pic in'; i.alt = ''; i.src = `data:image/${media[g.media].ext};base64,${media[g.media].b64}`; Object.assign(i.style, { width: g.w + 'px', height: g.h + 'px' });
      const [r0, c0] = origin(g.r, g.c), cell = table.querySelector(`td[data-r="${r0}"][data-c="${c0}"]`); // the picture may start inside a merged block
      if (cell) { i.style.left = left[g.c] - left[c0] + (g.co + g.w / 2) * wide - g.w / 2 + 'px'; i.style.top = top[g.r] - top[r0] + g.ro + 'px'; cell.append(i); } });
    const total = top[R - 1] + rowPx(sh.rows[R - 1]);
    // The box above "I AM RESPONSIBLE" is a button for the person's picture. The words are on screen only, not in the Excel.
    const face = M.photoBox(sh), faceCell = face && table.querySelector(`td[data-r="${face[0]}"][data-c="${face[1]}"]`);
    if (faceCell) {
      const has = M.photosIn(sh, ...face, ...face).length, x = M.cell(sh, ...face);
      if (has || !x || x.k === 1 || x.v == null && x.f == null) {
        const b = doc.createElement('button'); b.type = 'button'; b.className = 'face' + (has ? ' has' : '') + (x && x.k === 1 ? ' over' : ''); b.dataset.do = 'picAdd'; b.textContent = has ? 'Change picture' : 'Click to upload picture'; faceCell.append(b);
      }
    }
    if (sh.chart) {
      const put = (at, cls, inside) => {
        const k = cls === 'draw chart' ? wide : 1, x = left[at.c] + at.co * k, y = top[at.r] + at.ro, h = top[at.r2] + at.ro2 - y, w = k === 1 ? sum(sh.cols, c => M.colPx(c.w), at.c, at.c2) + at.co2 - at.co : left[at.c2] + at.co2 * wide - x, s = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
        s.setAttribute('class', cls); s.setAttribute('width', w); s.setAttribute('height', h); Object.assign(s.style, { left: x + 'px', top: y + 'px' }); s.innerHTML = inside(w, h); host.append(s);
      };
      put(sh.chart.at, 'draw chart', (w, h) => M.chartSvg(book, sh.chart, w, h));
      M.arrowsOf(sh.chart).forEach(a => put(a.at, 'draw arrow ' + a.kind + (a.result ? ' result' : ''), (w, h) => M.arrowSvg(a.kind, w, h)));
    }
    $('result').value = sh.chart ? sh.chart.result : '';
    let page = 1;
    sh.rows.forEach((k, r) => { if (k.br && r < R - 1) { page++; mark('r', { top: top[r] + rowPx(k) - 2 + 'px', width: width + 'px' }, 'Page ' + page); } });
    let part = 1;
    sh.cols.forEach((k, c) => { if (k.br && c < C - 1) { part++; mark('c', { left: left[c] + colPx(k) - 2 + 'px', height: total + 'px' }, 'New page across'); } });
    function mark(cls, st, label) { const d = document.createElement('div'); d.className = 'brk ' + cls; Object.assign(d.style, st); const b = document.createElement('b'); b.textContent = label; d.append(b); host.append(d); }

    FOOT.forEach(([id, part, k]) => { $(id).parentNode.hidden = !sh[part]; if (sh[part]) $(id).value = sh[part][k]; });
    const pg = M.pages(sh);
    $('pages').textContent = `${pg.overflow ? 'At least ' : ''}${pg.count} printed page${pg.count > 1 ? 's' : ''}, ${sh.paper === 8 ? 'A3' : 'A4'} ${sh.landscape ? 'landscape' : 'portrait'}, ${pg.scale}% size${pg.overflow ? '. Too long to fit: add a page break' : pg.scale < 25 ? '. Small print: add a page break to print larger' : ''}`;
    $('orient').value = sh.landscape ? 'l' : 'p'; $('paper').value = sh.paper; $('zoom').value = view;
    // Rebuilt only when the sheets change: a click that also ends typing in a box would otherwise lose its button.
    const names = JSON.stringify(book.sheets.map(s => [s.name, !!s.hidden]));
    if ($('tabs').dataset.names !== names) {
      $('tabs').dataset.names = names;
      $('tabs').replaceChildren(...book.sheets.map((s, i) => { const b = document.createElement('button'); b.textContent = s.name.trim().replace(/^check list\s*-\s*(?=\S)/i, ''); b.title = s.name.trim(); if (s.hidden) { const q = document.createElement('small'); q.textContent = ' (hidden in Excel)'; b.append(q); } b.onclick = () => { commit(); tab = i; sel = home(); render(); save(); $('scroll').scrollTo(0, 0); }; return b; }));
    }
    [...$('tabs').children].forEach((b, i) => b.setAttribute('aria-current', i === tab));
    if (doc.activeElement !== $('fname')) $('fname').value = fileName();
    paintSel();
  }

  /* ---------- selection ---------- */
  const home = () => { const sh = sheet(), side = M.sideways(book, sh); if (side) return { r: side.cat, c: side.across.from, r2: side.cat, c2: side.across.from }; const r = Math.min(sh.titleRows, sh.rows.length - 1), fed = book.sheets.find(s => s !== sh && s.chart && s.chart.src === sh.name), c = fed ? fed.chart.cat : 0; return { r, c, r2: r, c2: c }; };
  function clampSel() { const sh = sheet(), R = sh.rows.length - 1, C = sh.cols.length - 1; sel.r = Math.min(sel.r, R); sel.r2 = Math.min(sel.r2, R); sel.c = Math.min(sel.c, C); sel.c2 = Math.min(sel.c2, C); }
  // The selected rectangle, widened so that it never cuts through a merged block.
  function range() {
    const a = [Math.min(sel.r, sel.r2), Math.min(sel.c, sel.c2), Math.max(sel.r, sel.r2), Math.max(sel.c, sel.c2)];
    return sel.line ? a : whole(a);
  }
  // Rows/columns for structural tools: the picked lines themselves, not those pulled in by merges.
  const picked = ax => ax === 'r' ? [Math.min(sel.r, sel.r2), Math.max(sel.r, sel.r2)] : [Math.min(sel.c, sel.c2), Math.max(sel.c, sel.c2)];
  // Widens an area so that no merged block is cut in half.
  function whole(a) {
    for (let again = true; again;) { again = false; for (const m of sheet().merges) if (m[0] <= a[2] && m[2] >= a[0] && m[1] <= a[3] && m[3] >= a[1]) { const n = [Math.min(a[0], m[0]), Math.min(a[1], m[1]), Math.max(a[2], m[2]), Math.max(a[3], m[3])]; if (n.join() !== a.join()) { a = n; again = true; } } }
    return a;
  }
  // The cells that merging acts on. Picking a column by its letter means the rows between the headings and the signatures.
  function area() {
    const sh = sheet(), a = range(); if (!sel.line) return a;
    if (sel.line === 'c') { const s = signatureRow(sh), top = sh.titleRows < sh.rows.length ? sh.titleRows : 0; a[0] = top; a[2] = s > top ? s - 1 : sh.rows.length - 1; }
    return whole(a);
  }
  // The merged cells that pressing Merge would make. One whole row or column keeps blocks shared with its neighbours.
  function mergeBlocks() {
    const sh = sheet(), line = sel.line === 'r' && sel.r === sel.r2 ? 'r' : sel.line === 'c' && sel.c === sel.c2 ? 'c' : '';
    let a = area();
    if (line === 'c') { const s = signatureRow(sh); a = [sh.titleRows < sh.rows.length ? sh.titleRows : 0, sel.c, s > sh.titleRows ? s - 1 : sh.rows.length - 1, sel.c]; } else if (line) a = [sel.r, 0, sel.r, sh.cols.length - 1];
    if (!line && M.hasLocked(sh, ...a)) return { why: 'The column names and the PREPARED BY / APPROVED BY line are part of the format, so they cannot be merged.', list: [] };
    const list = (line ? M.mergeRuns(sh, line, ...a) : [a]).filter(m => (m[0] !== m[2] || m[1] !== m[3]) && !sh.merges.some(x => x.join() === m.join()));
    return { list, why: list.length ? '' : !line && M.mergeAt(sh, a[0], a[1]) ? 'This is already one merged cell. Choose more rows or columns.' : 'Choose the rows and columns to merge, or drag across the cells in the sheet.' };
  }
  const addr = m => M.colName(m[1]) + (m[0] + 1) + ':' + M.colName(m[3]) + (m[2] + 1);
  function paintMerge() {
    const open = !$('mergeBox').hidden, { list, why } = open ? mergeBlocks() : { list: [] };
    $('sheet').querySelectorAll('td').forEach(td => { const r = +td.dataset.r, c = +td.dataset.c; td.classList.toggle('pick', list.some(m => r >= m[0] && r <= m[2] && c >= m[1] && c <= m[3])); });
    if (!open) return;
    const sh = sheet(), cut = t => (t = t.replace(/\s+/g, ' ').trim(), t.length > 34 ? t.slice(0, 33) + '…' : t), label = (r, c) => { const [y, x] = origin(r, c); return cut(M.format(calc(y, x), styleAt(y, x).numFmt)); };
    const fill = (id, items, v) => { $(id).replaceChildren(...items.map(([i, t]) => new Option(t, i))); $(id).value = v; };
    const rows = [], cols = sh.cols.map((k, c) => [c, `${M.colName(c)}  ${sh.titleRows ? label(sh.titleRows - 1, c) : ''}`]), kpi = Math.max(0, sh.titleCols - 1);
    sh.rows.forEach((k, r) => { if (!M.hasLocked(sh, r, 0, r, sh.cols.length - 1)) rows.push([r, `${r + 1}  ${sh.titleCols ? label(r, r < sh.titleRows ? 1 : kpi) : ''}`]); });
    const [r1, r2] = picked('r'), [c1, c2] = picked('c');
    fill('mr1', rows, r1); fill('mr2', rows, r2); fill('mc1', cols, c1); fill('mc2', cols, c2);
    $('mergeGo').disabled = !list.length;
    $('mergeInfo').textContent = why || (list.length === 1 ? `${addr(list[0])} will become one cell.` : `These will each become one cell: ${list.map(addr).join(', ')}.`);
  }
  const origin = (r, c) => { const m = M.mergeAt(sheet(), r, c); return m ? [m[0], m[1]] : [r, c]; };
  function paintSel(reveal) {
    const sh = sheet(), a = range(), [or, oc] = origin(sel.r, sel.c), host = $('sheet');
    host.querySelectorAll('td').forEach(td => {
      const r = +td.dataset.r, c = +td.dataset.c, er = r + td.rowSpan - 1, ec = c + td.colSpan - 1;
      td.classList.toggle('sel', r <= a[2] && er >= a[0] && c <= a[3] && ec >= a[1] && (a[0] !== a[2] || a[1] !== a[3]));
      td.classList.toggle('cur', r === or && c === oc);
    });
    host.querySelectorAll('th[data-row]').forEach(x => x.classList.toggle('on', +x.dataset.row >= a[0] && +x.dataset.row <= a[2]));
    host.querySelectorAll('th[data-col]').forEach(x => x.classList.toggle('on', +x.dataset.col >= a[1] && +x.dataset.col <= a[3]));
    $('ref').textContent = M.colName(oc) + (or + 1);
    $('bar').value = rawText(or, oc); $('bar').readOnly = locked(or, oc);
    const [r1, r2] = picked('r'), [c1, c2] = picked('c'), b = n => document.querySelector(`.tools [data-do=${n}], footer [data-do=${n}]`);
    if (doc.activeElement !== $('rowCount')) { const e = entryRows(); $('rowCount').value = e ? e[1] - e[0] + 1 : ''; }
    b('undo').disabled = !undo.length; b('redo').disabled = !redo.length;
    b('rowDelete').disabled = r2 - r1 + 1 >= sh.rows.length; b('colDelete').disabled = c2 - c1 + 1 >= sh.cols.length;
    b('breakRow').textContent = sh.rows[r2].br ? 'Remove row break' : 'Break below row'; b('breakRow').disabled = r2 >= sh.rows.length - 1;
    b('breakCol').textContent = sh.cols[c2].br ? 'Remove column break' : 'Break after column'; b('breakCol').disabled = c2 >= sh.cols.length - 1;
    b('breakClear').disabled = !sh.rows.some(x => x.br) && !sh.cols.some(x => x.br);
    b('colHide').textContent = sh.cols[c1].hidden ? 'Show in Excel' : 'Hide in Excel';
    const g = area(), fixed = M.hasLocked(sh, ...g);
    b('unmerge').disabled = fixed || !sh.merges.some(m => m[0] <= g[2] && m[2] >= g[0] && m[1] <= g[3] && m[3] >= g[1]);
    b('picRemove').disabled = !photosHere().length;
    b('sheetDelete').disabled = book.sheets.filter((s, i) => i !== tab && !s.hidden).length === 0;
    paintMerge();
    if (reveal) show(or, oc);
  }
  function show(r, c) {
    const td = $('sheet').querySelector(`td[data-r="${r}"][data-c="${c}"]`), box = $('scroll'); if (!td) return;
    const sh = sheet(), z = zoom / 100, t = td.getBoundingClientRect(), b = box.getBoundingClientRect();
    const T = b.top + (HEAD + sum(sh.rows, rowPx, pinFrom(sh), sh.titleRows)) * z, L = b.left + (SIDE + sum(sh.cols, colPx, 0, Math.min(sh.titleCols, 3))) * z;
    const foot = bottomRows(sh), B = b.bottom - 18 - (foot.length && r < foot[0] ? foot.reduce((n, x) => n + rowPx(sh.rows[x]), 0) * z : 0), fed = sh.chart && foot.includes(r);
    if (fed) { const ch = $('sheet').querySelector('.chart'); if (ch) box.scrollTop += ch.getBoundingClientRect().top - b.top - HEAD * z - 4; } // the chart is in view while its figures are typed
    else
    if (r >= sh.titleRows || r < pinFrom(sh)) { if (t.top < T) box.scrollTop -= T - t.top; else if (t.bottom > B) box.scrollTop += Math.min(t.bottom - B, t.top - T); }
    if (c >= sh.titleCols) { if (t.left < L) box.scrollLeft -= L - t.left; else if (t.right > b.right - 18) box.scrollLeft += Math.min(t.right - b.right + 18, t.left - L); }
  }
  function move(dr, dc, extend) {
    const sh = sheet();
    if (extend) { sel.line = null; sel.r2 = Math.max(0, Math.min(sh.rows.length - 1, sel.r2 + dr)); sel.c2 = Math.max(0, Math.min(sh.cols.length - 1, sel.c2 + dc)); return paintSel(); }
    const m = M.mergeAt(sh, sel.r, sel.c) || [sel.r, sel.c, sel.r, sel.c];
    let r = dr > 0 ? m[2] + dr : dr < 0 ? m[0] + dr : sel.r, c = dc > 0 ? m[3] + dc : dc < 0 ? m[1] + dc : sel.c;
    r = Math.max(0, Math.min(sh.rows.length - 1, r)); c = Math.max(0, Math.min(sh.cols.length - 1, c));
    sel = { r, c, r2: r, c2: c }; paintSel(true);
  }

  /* ---------- typing ---------- */
  function setCell(r, c, text) {
    const sh = sheet(), had = M.cell(sh, r, c), st = styleAt(r, c);
    if (had && had.k === 1) return;
    if (had && had.k === 2) { had.v = (had.p + (had.p.endsWith("'") ? '' : ' ') + text.trim()).trim(); return; }
    if (text === M.editText(had, st.numFmt)) return;
    const p = M.parse(text, st.numFmt); if (p.v == null && p.f == null && !had) return;
    const x = M.ensure(sh, r, c); x.v = p.v ?? null; if (p.f != null) x.f = p.f; else delete x.f;
    if (typeof x.v === 'string' && x.v.includes('\n') && !(st.alignment && st.alignment.wrapText)) x.s = M.styleId(book, { ...st, alignment: { ...st.alignment, wrapText: true } });
  }
  function growRow(r, c) { // Excel would cut off wrapped text that is taller than its row
    const m = M.mergeAt(sheet(), r, c); if (m && m[2] > m[0]) return;
    const s = $('sheet').querySelector(`td[data-r="${r}"][data-c="${c}"] span`); if (!s || s.style.whiteSpace !== 'pre-wrap') return;
    const box = s.parentNode; if (wide !== 1) box.style.width = sum(sheet().cols, k => M.colPx(k.w), c, (m ? m[3] : c) + 1) - 1 + 'px'; // measure at the width Excel will use
    const need = (s.offsetHeight + 8) / PX; box.style.width = ''; if (need > sheet().rows[r].h) { sheet().rows[r].h = Math.min(409, Math.ceil(need)); render(); save(); }
  }
  function enter(r, c, text) { change(() => setCell(r, c, text)); growRow(r, c); }
  function edit(first) {
    if (editing) return;
    const [r, c] = origin(sel.r, sel.c), td = $('sheet').querySelector(`td[data-r="${r}"][data-c="${c}"]`); if (!td) return;
    const face = M.photoBox(sheet()); if (face && face.join() === r + ',' + c && (locked(r, c) || rawText(r, c) === '')) { if (first == null) DO.picAdd(); else toast('This box is for the person\'s picture. Click it to upload one.', true); return; }
    if (locked(r, c)) { toast(FIXED, true); return; }
    show(r, c);
    const t = document.createElement('textarea'); t.value = first != null ? first : rawText(r, c);
    t.setAttribute('aria-label', 'Value for ' + M.colName(c) + (r + 1));
    editing = { r, c, t }; td.classList.add('typing'); td.append(t);
    // The box grows downwards so that every line stays visible.
    const grow = () => { t.style.height = ''; if (t.scrollHeight > t.clientHeight) t.style.height = t.scrollHeight + 'px'; };
    t.oninput = grow; grow(); t.focus({ preventScroll: true }); t.setSelectionRange(t.value.length, t.value.length);
    t.onblur = () => commit();
    t.onkeydown = e => {
      e.stopPropagation();
      if (e.isComposing) return;
      if (e.key === 'Escape') { editing = null; t.onblur = null; t.remove(); td.classList.remove('typing'); focusGrid(); }
      // Enter, with or without Shift or Alt, starts a new line in the same cell. Tab or Ctrl+Enter finishes it.
      else if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey) { e.preventDefault(); t.setRangeText('\n', t.selectionStart, t.selectionEnd, 'end'); grow(); }
      else if (e.key === 'Enter' || e.key === 'Tab') { e.preventDefault(); commit(); focusGrid(); e.key === 'Enter' ? move(1, 0) : move(0, e.shiftKey ? -1 : 1); }
      else if (first != null && !t.value.includes('\n') && /^Arrow/.test(e.key)) { e.preventDefault(); commit(); focusGrid(); arrow(e.key); }
    };
  }
  function commit() { if (!editing) return; const { r, c, t } = editing; editing = null; t.onblur = null; const v = t.value.replace(/\n+$/, ''); t.parentNode.classList.remove('typing'); t.remove(); // no empty lines at the end
    enter(r, c, v); }
  const focusGrid = () => $('scroll').focus({ preventScroll: true });
  const arrow = (k, x) => move(k === 'ArrowDown' ? 1 : k === 'ArrowUp' ? -1 : 0, k === 'ArrowRight' ? 1 : k === 'ArrowLeft' ? -1 : 0, x);
  $('scroll').addEventListener('keydown', e => {
    if (editing || e.isComposing) return;
    const ctrl = e.ctrlKey || e.metaKey;
    if (/^Arrow/.test(e.key)) { e.preventDefault(); arrow(e.key, e.shiftKey); }
    else if (e.key === 'Tab') { // at either end of a row, let Tab leave the sheet
      const m = M.mergeAt(sheet(), sel.r, sel.c), end = e.shiftKey ? (m ? m[1] : sel.c) === 0 : (m ? m[3] : sel.c) === sheet().cols.length - 1;
      if (!end) { e.preventDefault(); move(0, e.shiftKey ? -1 : 1); }
    }
    else if (e.key === 'Enter' || e.key === 'F2') { e.preventDefault(); edit(); }
    else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); clear(); }
    else if (!ctrl && !e.altKey && e.key.length === 1) { e.preventDefault(); edit(e.key); }
  });
  document.addEventListener('keydown', e => {
    if (!(e.ctrlKey || e.metaKey) || /^(INPUT|TEXTAREA)$/.test(document.activeElement.tagName) || document.querySelector('dialog[open]')) return;
    const k = e.key.toLowerCase();
    if (k === 'z' && !e.shiftKey) { e.preventDefault(); travel(undo, redo); } else if (k === 'y' || k === 'z') { e.preventDefault(); travel(redo, undo); }
  });
  function clear() { const a = range(); let fixed = false; for (let r = a[0]; r <= a[2]; r++) for (let c = a[1]; c <= a[3]; c++) fixed = fixed || locked(r, c); if (fixed) toast(FIXED, true); change(() => { for (let r = a[0]; r <= a[2]; r++) for (let c = a[1]; c <= a[3]; c++) { const x = M.cell(sheet(), r, c); if (x && x.k === 2) x.v = x.p; else if (x && (!x.k || x.k === 3)) { x.v = null; delete x.f; setMark(r, c, false); } } const p = M.photosIn(sheet(), ...a); if (p.length) sheet().images = sheet().images.filter(g => !p.includes(g)); }); }
  const onGrid = () => document.activeElement === $('scroll') && !editing;
  function copy(e) {
    if (!onGrid()) return false;
    const a = range(), out = [];
    for (let r = a[0]; r <= a[2]; r++) { const row = []; for (let c = a[1]; c <= a[3]; c++) { const t = M.format(calc(r, c), styleAt(r, c).numFmt); row.push(/[\t\n"]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t); } out.push(row.join('\t')); }
    e.clipboardData.setData('text/plain', out.join('\r\n')); e.preventDefault(); return true;
  }
  document.addEventListener('copy', copy);
  document.addEventListener('cut', e => { if (copy(e)) clear(); });
  document.addEventListener('paste', e => {
    if (!onGrid()) return;
    const pic = !e.clipboardData.getData('text/plain') && [...e.clipboardData.files].find(f => /^image\//.test(f.type));
    if (pic) { e.preventDefault(); const at = photoCell(); if (at) putPhoto(pic, at); return; }
    e.preventDefault();
    const text = e.clipboardData.getData('text/plain').replace(/\r\n?/g, '\n').replace(/\n$/, ''), grid = [[]]; let q = false, cur = '';
    for (let i = 0; i < text.length; i++) { const ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
      else if (ch === '"' && cur === '') q = true;
      else if (ch === '\t') { grid.at(-1).push(cur); cur = ''; } else if (ch === '\n') { grid.at(-1).push(cur); cur = ''; grid.push([]); } else cur += ch; }
    grid.at(-1).push(cur);
    const a = range(), sh = sheet(); let lost = 0;
    if (grid.length === 1 && grid[0].length === 1) { const v = grid[0][0]; change(() => { for (let r = a[0]; r <= a[2]; r++) for (let c = a[1]; c <= a[3]; c++) if (origin(r, c).join() === r + ',' + c) setCell(r, c, v); }); return; }
    change(() => grid.forEach((row, i) => row.forEach((v, j) => {
      const r = a[0] + i, c = a[1] + j;
      if (r >= sh.rows.length || c >= sh.cols.length || origin(r, c).join() !== r + ',' + c || locked(r, c)) { if (v !== '') lost++; return; }
      setCell(r, c, v);
    })));
    if (lost) toast(`${lost} pasted value${lost > 1 ? 's' : ''} did not fit: outside the sheet, inside a merged block or on the fixed format.`);
  });

  let barAt = null;
  $('bar').onfocus = () => { barAt = origin(sel.r, sel.c); };
  const barDone = () => { if (!barAt) return; const [r, c] = barAt; barAt = null; const keep = rawText(r, c); // the one-line bar cannot hold line breaks
    if ($('bar').value !== keep.replace(/\n/g, '')) enter(r, c, $('bar').value); };
  $('bar').onblur = barDone;
  $('bar').onkeydown = e => { if (e.key === 'Enter') { barDone(); focusGrid(); move(1, 0); } else if (e.key === 'Escape') { barAt = null; focusGrid(); paintSel(); } };

  /* ---------- mouse ---------- */
  let drag = null;
  $('sheet').addEventListener('pointerdown', e => {
    if (e.button || e.target.tagName === 'TEXTAREA') return;
    const td = e.target.closest('td'), th = e.target.closest('th'); if (!td && !th) return;
    const sh = sheet(), grip = e.target.tagName === 'I', d = th ? { row: th.dataset.row, col: th.dataset.col } : { r: +td.dataset.r, c: +td.dataset.c };
    commit(); if (barAt) barDone();
    if (e.pointerType === 'mouse') e.preventDefault();
    focusGrid();
    if (grip) {
      const ax = d.col != null ? 'c' : 'r', i = +(d.col ?? d.row), start = ax === 'c' ? e.clientX : e.clientY, line = ax === 'c' ? sh.cols[i] : sh.rows[i], was = ax === 'c' ? line.w : line.h;
      drag = { ax, line, was, start, before: JSON.stringify({ book, tab }) }; return;
    }
    if (th) {
      if (d.row != null) sel = { r: e.shiftKey ? sel.r : +d.row, r2: +d.row, c: 0, c2: sh.cols.length - 1, line: 'r' };
      else if (d.col != null) sel = { c: e.shiftKey ? sel.c : +d.col, c2: +d.col, r: 0, r2: sh.rows.length - 1, line: 'c' };
      else sel = { r: 0, c: 0, r2: sh.rows.length - 1, c2: sh.cols.length - 1, line: 'r' };
      drag = { pick: d.row != null ? 'row' : d.col != null ? 'col' : '' };
    } else if (e.shiftKey) { sel.r2 = d.r; sel.c2 = d.c; sel.line = null; } else { sel = { r: d.r, c: d.c, r2: d.r, c2: d.c }; if (e.pointerType === 'mouse') drag = { pick: 'cell' }; }
    paintSel();
  });
  document.addEventListener('pointermove', e => {
    if (!drag) return;
    if (drag.line) { const px = (drag.ax === 'c' ? e.clientX : e.clientY) - drag.start, d = px / (zoom / 100); if (drag.ax === 'c') drag.line.w = Math.max(3, Math.min(255, drag.was + d / 7 / wide)); else drag.line.h = Math.max(12, Math.min(409, drag.was + d / PX)); render(); return; }
    const el = document.elementFromPoint(e.clientX, e.clientY), t = el && el.closest('#sheet td, #sheet th'); if (!t) return;
    const s = JSON.stringify(sel);
    if (drag.pick === 'cell' && t.dataset.r != null) { sel.r2 = +t.dataset.r; sel.c2 = +t.dataset.c; } else if (drag.pick === 'row' && t.dataset.row != null) sel.r2 = +t.dataset.row; else if (drag.pick === 'col' && t.dataset.col != null) sel.c2 = +t.dataset.col;
    if (JSON.stringify(sel) !== s) paintSel();
  });
  const drop = () => { if (drag && drag.line && JSON.stringify({ book, tab }) !== drag.before) { undo.push([drag.before, media]); redo = []; paintSel(); save(); } drag = null; };
  document.addEventListener('pointerup', drop); document.addEventListener('pointercancel', drop);
  $('sheet').addEventListener('dblclick', e => { const td = e.target.closest('td'); if (!td || editing || e.target.closest('[data-do]')) return; const r = +td.dataset.r; if (+td.dataset.c === M.imageCol(sheet()) && r >= sheet().titleRows && !totalRow(r)) DO.picAdd(); else if (markable(r, +td.dataset.c)) DO.mark(); else edit(); });

  /* ---------- tools ---------- */
  const plural = (n, w) => `${n} ${w}${n > 1 ? 's' : ''}`;
  // Rows added at the very end: the table's closing line moves down to the new last row.
  function innerEdge(from, n) {
    const sh = sheet(); if (from < sh.titleRows) return;
    for (let r = from; r < from + n; r++) sh.rows[r].cells.forEach(x => { const st = x && book.styles[x.s], e = st && st.border; if (e && e.bottom && e.top && e.bottom.style !== e.top.style) x.s = M.styleId(book, { ...st, border: { ...e, bottom: e.top } }); });
  }
  // Plan / actual marks: the colour of a P or A cell in the rows between the headings and the signatures.
  const markable = (r, c) => { const sh = sheet(), s = signatureRow(sh); return r >= sh.titleRows && (s < 0 || r < s) && !locked(r, c) && !!M.markOf(sh, c); };
  const marked = (r, c) => { const f = styleAt(r, c).fill; return !!f && f.pattern === 'solid' && css(f.fgColor) === css({ argb: M.markOf(sheet(), c) }); };
  function setMark(r, c, on) {
    if (!markable(r, c) || marked(r, c) === on) return;
    const x = M.ensure(sheet(), r, c), st = M.clone(book.styles[x.s] || {});
    if (on) st.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: M.markOf(sheet(), c) } }; else delete st.fill;
    x.s = M.styleId(book, st);
  }
  function markCells() {
    const a = range(), list = [];
    for (let r = a[0]; r <= a[2]; r++) for (let c = a[1]; c <= a[3]; c++) if (markable(r, c)) list.push([r, c]);
    if (!list.length) { toast('First click a P or A cell under a month.', true); return; }
    const on = !list.every(([r, c]) => marked(r, c)); change(() => list.forEach(([r, c]) => setMark(r, c, on)));
  }
  // The entry rows of the table the selected cell is in, as [first, last]: no headings, total lines, signatures or empty lines before them.
  function entryRows() {
    const sh = sheet(), list = []; let from = -1;
    if (sh.chart) return null;
    for (let r = sh.titleRows; r <= sh.rows.length; r++) {
      const fixed = r === sh.rows.length || sh.rows[r].cells.some(x => x && x.k && !M.isPeriod(x));
      if (!fixed) { if (from < 0) from = r; continue; }
      if (from < 0) continue;
      let to = r - 1; const plain = sh.titleRows && sh.rows[to].cells.every((x, c) => !x || (x.v == null && x.f == null && !(styleAt(to, c).border || {}).bottom));
      if (plain) while (to >= from && sh.rows[to].cells.every((x, c) => !x || (x.v == null && x.f == null && !(styleAt(to, c).border || {}).bottom))) to--;
      if (to >= from) list.push([from, to]);
      from = -1;
    }
    return list.filter(x => x[0] <= sel.r).pop() || list[0] || null;
  }
  // Adds n rows above or below the selected row, formatted like it.
  function addRows(after, n = 1) {
    const sh = sheet(), data = M.isChartData(book, sh), avg = data ? M.averageRow(sh) : -1, sign = avg >= 0 ? avg : signatureRow(sh); let [a, b] = picked('r');
    if (sh.chart) { toast(LAYOUT(sh), true); return; }
    // Never inside the headings or below the signatures: the rows go to the start or the end of the entry rows.
    if (sh.titleRows < sh.rows.length && sign !== sh.titleRows) {
      if ((after ? b : a) < sh.titleRows) { a = b = sh.titleRows; after = false; } else if (sign > 0 && (after ? b : a) >= sign) { a = b = sign - 1; after = true; }
    }
    change(() => insertRows(a, b, after, n, data), `Added ${plural(n, 'row')}.`);
    paintSel(true);
  }
  function insertRows(a, b, after, n, data) {
    const sh = sheet(), at = after ? b + 1 : a, was = data ? M.calculator(sh) : null, top = sh.titleRows, held = data ? sh.cols.map((k, c) => was(top, c)) : [], last = after && b === sh.rows.length - 1;
    M.insert(sh, 'r', after ? b - n + 1 : a, after ? b : a + n - 1, after); if (last) innerEdge(b, n);
    if (data) M.refill(sh, at, at + n - 1, c => held[c]);
    for (let r = at; r < at + n; r++) for (let c = 0; c < sh.cols.length; c++) setMark(r, c, false);
    sel = { r: at, r2: at + n - 1, c: sel.line ? 0 : sel.c, c2: sel.line ? sh.cols.length - 1 : sel.c, line: sel.line };
  }
  // Adds as many columns as are selected, to the left or right of them, with the same look and empty.
  function addCols(after) {
    const sh = sheet(), [a, b] = picked('c'), n = b - a + 1, at = after ? b + 1 : a, plan = sh.cols.map((k, c) => M.markOf(sh, c));
    if (sh.chart) { toast(LAYOUT(sh), true); return; }
    change(() => {
      M.insert(sh, 'c', a, b, after);
      if (M.shiftChart) M.shiftChart(book, sh, at, n, after ? b : a); // a chart keeps taking its figures from the same columns
      // Plan and actual colours belong to the months they were set for, not to the new columns.
      const colours = [...new Set(plan.slice(a, b + 1).filter(Boolean))];
      if (colours.length) sh.rows.forEach((row, r) => { for (let c = at; c < at + n; c++) { const x = row.cells[c], st = x && book.styles[x.s]; if (r >= sh.titleRows && st && st.fill && colours.includes((st.fill.fgColor || {}).argb)) { const s = M.clone(st); delete s.fill; x.s = M.styleId(book, s); } } });
      sel = { c: at, c2: at + n - 1, r: sel.line ? 0 : sel.r, r2: sel.line ? sh.rows.length - 1 : sel.r, line: sel.line };
    }, `Added ${plural(n, 'column')}.`);
    paintSel(true);
  }
  // Gives the table exactly the number of rows in the "Total rows" box: rows are added or removed at its end.
  function setRows() {
    const box = $('rowCount'), n = Number(box.value), max = +box.max, at = entryRows();
    if (!Number.isInteger(n) || n < 1 || n > max) { toast(`Enter the total number of rows, from 1 to ${max}.`, true); box.focus(); box.select(); return false; }
    if (!at) { toast('This sheet has no rows to add to.', true); return; }
    const sh = sheet(), [from, to] = at, now = to - from + 1, say = `The table now has ${plural(n, 'row')}.`;
    if (n === now) { toast(`The table already has ${plural(n, 'row')}.`, true); return; }
    if (n > now) { change(() => insertRows(to, to, true, n - now, M.isChartData(book, sh)), say); paintSel(true); return; }
    const first = from + n; let used = 0;
    for (let r = first; r <= to; r++) if (sh.rows[r].cells.some((x, c) => x && x.f == null && x.v != null && x.v !== '' || M.markOf(sh, c) && marked(r, c)) || M.photosIn(sh, r, 0, r, sh.cols.length - 1).length) used++;
    const cut = () => { change(() => { M.remove(sheet(), 'r', first, to); sel = { r: first - 1, r2: first - 1, c: sel.c, c2: sel.c }; }, say); paintSel(true); };
    if (!used) { cut(); return; }
    ask(`Keep only ${plural(n, 'row')}?`, `${used === 1 ? '1 of the rows' : used + ' of the rows'} to be removed at the end ${used === 1 ? 'has' : 'have'} entries, which will be removed too. You can undo this.`, 'Remove rows').then(yes => { if (yes) cut(); else paintSel(); });
  }
  // A trend page keeps its layout; its months are added in the sheet with the figures.
  const LAYOUT = sh => `This page has a fixed layout. Add or delete months in the sheet "${sh.chart.src}".`;
  function dropLines(ax) { const [a, b] = picked(ax), sh = sheet(), data = ax === 'r' && M.isChartData(book, sh);
    if (sh.chart) { toast(LAYOUT(sh), true); return; }
    if (data) { const end = M.averageRow(sh); if (a <= sh.titleRows && b >= (end < 0 ? sh.rows.length : end) - 1) { toast('At least one month must stay for the chart.', true); return; } }
    const was = data ? M.calculator(sh) : null, held = data ? sh.cols.map((k, c) => b + 1 < sh.rows.length ? was(b + 1, c) : null) : [];
    if (ax === 'c' && book.sheets.some(s => s.chart && !s.chart.across && s.chart.src === sh.name && a <= Math.max(s.chart.cat, ...s.chart.series.map(x => x.c)))) { toast('The chart takes its figures from these columns, so they cannot be deleted. Use "Hide in Excel" instead.', true); return; }
    if (ax === 'r' ? M.hasLocked(sh, a, 0, b, sh.cols.length - 1) : M.hasLocked(sh, 0, a, sh.rows.length - 1, b)) { toast(`This ${ax === 'r' ? 'row' : 'column'} is part of the fixed format and cannot be deleted.`, true); return; }
    change(() => { M.remove(sheet(), ax, a, b); if (ax === 'c') M.shiftChart(book, sheet(), a, a - b - 1); if (data) M.refill(sheet(), -1, -1, c => held[c]); sel = ax === 'r' ? { r: a, r2: a, c: sel.c, c2: sel.c } : { c: a, c2: a, r: sel.r, r2: sel.r }; }, `Deleted ${plural(b - a + 1, ax === 'r' ? 'row' : 'column')}.`); }
  async function mergeCells() {
    const { list, why } = mergeBlocks(), sh = sheet();
    if (!list.length) { toast(why, true); return; }
    let lost = 0;
    list.forEach(m => { let n = 0; for (let r = m[0]; r <= m[2]; r++) for (let c = m[1]; c <= m[3]; c++) if (M.format(calc(r, c)) !== '') n++; lost += Math.max(0, n - 1) + Math.max(0, M.photosIn(sh, ...m).length - 1); });
    if (lost && !await ask('Merge these cells?', `A merged cell keeps only its first value. ${plural(lost, 'other value')} will be removed. You can undo this.`, 'Merge')) return;
    change(() => list.forEach(m => M.merge(sh, ...m)), `Merged ${list.map(addr).join(', ')}.`);
  }
  ['mr1', 'mr2', 'mc1', 'mc2'].forEach(id => { $(id).onchange = () => {
    // From never passes To: the list you did not touch follows the one you changed.
    // A list is empty when the sheet selection was on a fixed row; it follows too.
    const n = k => $(k).value === '' ? null : +$(k).value;
    const pair = (from, to, now) => { let u = n(from), v = n(to); u ??= v ?? now; v ??= u; if (u > v) id === to ? u = v : v = u; return [u, v]; };
    const [r, r2] = pair('mr1', 'mr2', sel.r), [c, c2] = pair('mc1', 'mc2', sel.c);
    sel = { r, c, r2, c2 }; paintSel(); show(...origin(id === 'mr2' ? r2 : r, id === 'mc2' ? c2 : c));
  }; });
  // Photos: one per row in the IMAGE column, or in the selected cell on a sheet without one.
  const totalRow = r => sheet().rows[r].cells.some(x => x && (x.k === 1 || x.k === 3));
  function photoCell(quiet) {
    const box = M.photoBox(sheet()); if (box) return box;
    const sh = sheet(), [r, c0] = origin(sel.r, sel.c), ic = M.imageCol(sh), c = ic >= 0 ? ic : c0;
    if (r < sh.titleRows || totalRow(r)) { if (!quiet) toast('First click the row that the photo belongs to.', true); return null; }
    return origin(r, c);
  }
  const photosHere = () => { const at = photoCell(true); return at ? M.photosIn(sheet(), ...at, ...at) : []; };
  async function putPhoto(file, [r, c]) {
    const sh = sheet(), url = URL.createObjectURL(file), img = new Image();
    try {
      img.src = url; await img.decode();
      // Kept small enough for many photos to fit in the browser's storage and in the Excel file.
      const z = Math.min(1, 720 / Math.max(img.naturalWidth, img.naturalHeight)), k = doc.createElement('canvas');
      k.width = Math.max(1, Math.round(img.naturalWidth * z)); k.height = Math.max(1, Math.round(img.naturalHeight * z));
      const x = k.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, k.width, k.height); x.drawImage(img, 0, 0, k.width, k.height);
      const id = 'p' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), b64 = k.toDataURL('image/jpeg', .82).split(',')[1];
      if (sheet() !== sh) return; // the user went to another sheet meanwhile
      const old = M.photosIn(sh, r, c, r, c);
      change(() => { media = { ...media, [id]: { ext: 'jpeg', b64 } }; sh.images = sh.images.filter(g => !old.includes(g)); sh.images.push({ media: id, r, c, co: 0, ro: 0, w: 1, h: 1, fit: [k.width, k.height] }); }, old.length ? 'Photo replaced.' : 'Photo added.');
    } catch (e) { toast('That picture could not be read. Choose a JPG or PNG file.', true); } finally { URL.revokeObjectURL(url); }
  }
  let photoAt = null;
  $('picFile').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f && photoAt) putPhoto(f, photoAt); };
  const toggleBreak = x => { if (x.br) delete x.br; else x.br = true; };
  const DO = {
    undo: () => travel(undo, redo), redo: () => travel(redo, undo),
    rowAbove: () => addRows(false), rowBelow: () => addRows(true), rowSet: setRows, rowDelete: () => dropLines('r'),
    colLeft: () => addCols(false), colRight: () => addCols(true), colDelete: () => dropLines('c'),
    colHide: () => { const [a, b] = picked('c'), h = !sheet().cols[a].hidden; change(() => { for (let c = a; c <= b; c++) if (h) sheet().cols[c].hidden = true; else delete sheet().cols[c].hidden; }); },
    breakRow: () => change(() => toggleBreak(sheet().rows[picked('r')[1]])), breakCol: () => change(() => toggleBreak(sheet().cols[picked('c')[1]])),
    breakClear: () => change(() => [...sheet().rows, ...sheet().cols].forEach(x => delete x.br), 'Cleared all page breaks on this sheet.'),
    merge: mergeCells, mark: markCells,
    picAdd: () => { photoAt = photoCell(); if (photoAt) $('picFile').click(); },
    picRemove: () => { const p = photosHere(); if (p.length) change(() => { sheet().images = sheet().images.filter(g => !p.includes(g)); }, 'Photo removed.'); },
    mergePanel: () => { const x = $('mergeBox'); x.hidden = !x.hidden; document.querySelector('.tools [data-do=mergePanel]').setAttribute('aria-expanded', !x.hidden); paintMerge(); },
    unmerge: () => { const a = area(); change(() => M.unmerge(sheet(), ...a), 'Unmerged.'); },
    sheetAdd: async () => {
      const got = await askName('Add a sheet', '', true); if (!got) return;
      change(() => {
        const s = got.kind === 'copy' ? M.clone(sheet()) : { rows: Array.from({ length: 30 }, () => ({ h: 24, cells: [] })), cols: Array.from({ length: 12 }, () => ({ w: 16 })), merges: [], images: [], titleRows: 0, titleCols: 0, landscape: true, paper: 9, margins: { left: .25, right: .25, top: .75, bottom: .75, header: .3, footer: .3 } };
        s.name = got.name; s.hidden = false; delete s.file; book.sheets.splice(tab + 1, 0, s); tab++; sel = home();
      });
    },
    sheetRename: async () => { const got = await askName('Rename sheet', sheet().name, false); if (got) change(() => { const old = sheet().name; book.sheets.forEach(s => { if (s.chart && s.chart.src === old) s.chart.src = got.name; }); sheet().name = got.name; }); },
    sheetDelete: () => M.isChartData(book, sheet()) ? toast('The chart takes its figures from this sheet, so it cannot be deleted.', true) : change(() => { const n = sheet(); book.sheets.splice(tab, 1); tab = Math.max(0, tab - 1); sel = home(); return n; }, `Deleted the sheet "${sheet().name.trim()}".`)
  };
  $('rowCount').onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); commit(); if (setRows() !== false && !doc.querySelector('dialog[open]')) focusGrid(); } };
  document.addEventListener('click', e => { const b = e.target.closest('[data-do]'); if (!b || b.disabled) return; commit(); if (DO[b.dataset.do]() !== false && !document.querySelector('dialog[open]')) focusGrid(); });
  // One value for the whole register, so it is set on every sheet that prints it.
  FOOT.forEach(([id, part, k]) => {
    $(id).onchange = e => { const v = e.target.value.trim(); change(() => book.sheets.forEach(s => { if (s[part]) s[part][k] = v; })); };
    $(id).onkeydown = e => { if (e.key === 'Enter') e.target.blur(); };
  });
  $('result').onchange = e => { const v = e.target.value; change(() => { sheet().chart.result = v; }); };
  $('orient').onchange = e => change(() => { sheet().landscape = e.target.value === 'l'; });
  $('paper').onchange = e => change(() => { sheet().paper = +e.target.value; });
  $('zoom').onchange = e => { view = e.target.value; if (view !== 'fit') zoom = +view; render(); save(); };

  /* ---------- dialogs ---------- */
  function askName(title, value, kind) {
    return new Promise(done => {
      const d = $('nameDlg'), own = kind ? -1 : tab; let out = null;
      $('nameTitle').textContent = title; $('nameIn').value = value; $('kindRow').hidden = !kind; $('nameBad').textContent = '';
      $('nameOk').onclick = e => {
        const n = $('nameIn').value, same = book.sheets.some((s, i) => i !== own && s.name.toLowerCase() === n.toLowerCase());
        const bad = !n.trim() ? 'Enter a sheet name.' : /[\[\]:*?\/\\]/.test(n) ? 'Excel does not allow [ ] : * ? / \\ in sheet names.' : /^'|'$/.test(n) || n.toLowerCase() === 'history' ? 'Excel does not allow that sheet name.' : same ? 'Another sheet already has this name.' : '';
        if (bad) { e.preventDefault(); $('nameBad').textContent = bad; } else out = { name: n, kind: $('kind').value };
      };
      $('nameNo').onclick = () => d.close(); d.onclose = () => { focusGrid(); done(out); };
      d.showModal(); $('nameIn').select();
    });
  }
  function ask(title, text, yes) { return new Promise(done => { const d = $('askDlg'); $('askTitle').textContent = title; $('askText').textContent = text; $('askYes').textContent = yes; d.returnValue = ''; d.onclose = () => { focusGrid(); done(d.returnValue === 'yes'); }; d.showModal(); }); }

  /* ---------- files ---------- */
  const cleanName = s => (s.replace(/\.xlsx?$/i, '').replace(/[<>:"\/\\|?*\x00-\x1f]/g, '-').trim() || 'Measurement of performance') + '.xlsx';
  // Each sheet can have a file name of its own; a sheet without one shows the name of the register. Emptying the box brings the earlier name back.
  function fileName() { return sheet().file || book.file; }
  $('fname').onchange = e => {
    const typed = e.target.value.trim(), n = typed && cleanName(typed);
    change(() => {
      const sh = sheet(), own = sh.file; delete sh.file;
      if (!n) { if (!own) book.file = mod.template.book.file; } else if (book.sheets.length < 2) book.file = n; else if (n !== book.file) sh.file = n;
    });
    e.target.value = fileName();
  };
  $('fname').onkeydown = e => { if (e.key === 'Enter') { e.target.blur(); focusGrid(); } };
  // The open sheet as a workbook of its own. A chart page takes the sheet with its figures along, or the chart would be empty.
  function sheetBook() {
    const sh = sheet(), src = sh.chart && sh.chart.src !== sh.name && book.sheets.find(s => s.name === sh.chart.src);
    return { ...book, file: sh.file || cleanName(cleanName(book.file).slice(0, -5) + ' - ' + sh.name.trim()), sheets: [{ ...sh, hidden: false }, ...(src ? [src] : [])] };
  }
  $('download').onclick = () => download('download', () => ({ ...book, file: fileName() }));
  $('downloadSheet').onclick = () => download('downloadSheet', sheetBook);
  async function download(id, pick) {
    commit(); const b = $(id), label = b.textContent; b.disabled = true; b.textContent = 'Preparing file';
    try {
      const out = pick(), buf = await M.writeExcel(out, media), a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); a.download = cleanName(out.file);
      document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
      toast('Downloaded ' + a.download, true);
    } catch (e) { console.error(e); toast('The Excel file could not be created: ' + e.message, true); }
    b.disabled = false; b.textContent = label;
  }
  $('open').onclick = () => { commit(); $('file').click(); };
  $('file').onchange = async e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    let got; try { got = await M.readExcel(await f.arrayBuffer(), f.name); if (!got.book.sheets.length) throw new Error('no sheets'); } catch (x) { console.error(x); toast('That file could not be read. Choose an .xlsx workbook.', true); return; }
    if (!await ask('Open ' + f.name + '?', 'It replaces the sheets on screen. You can undo this until you close the page.', 'Open')) return;
    M.fixActionPlan(got.book); if (mod.group === 'Marketing') M.fixMarketing(got.book);
    got.book.sheets.forEach(s => { if ((s.titleRows === 3 || (s.titleRows === 4 || s.titleRows === 2) && s.foot) && !s.titleCols) s.titleCols = Math.min(3, s.cols.length); if (s.titleRows === 5 && s.sign && !s.titleCols) s.titleCols = 2; });
    M.lockFormat(got.book); got.book.blank = 1;
    change(() => { book = got.book; media = got.media; const has = s => !s.hidden && s.rows.some(r => r.cells.some(x => x && (x.v != null || x.f != null))); tab = Math.max(0, book.sheets.some(has) ? book.sheets.findIndex(has) : book.sheets.findIndex(s => !s.hidden)); sel = home(); }, 'Opened ' + f.name);
    $('fname').value = fileName();
  };
  $('reset').onclick = async () => {
    commit(); if (!await ask('Clear everything?', 'All entries on every sheet are removed and the blank format is shown. You can undo this until you close the page.', 'Clear all')) return;
    startBlank();
  };
  function startBlank() { change(() => { const t = M.clone(mod.template); book = M.lockFormat(t.book); media = t.media; tab = t.tab || 0; sel = home(); }, 'Now showing the blank format.'); $('fname').value = fileName(); }
  // Keep two open browser tabs from overwriting each other.
  window.addEventListener('storage', e => {
    const m = MODULES.find(x => x.key === e.key); if (!m || !e.newValue || (m === mod && editing)) return;
    delete m.state; if (m !== mod) return;
    load(); undo = []; redo = []; $('fname').value = fileName(); render(); $('saved').textContent = 'Updated from another tab';
  });

  /* ---------- tabs of the website ---------- */
  const lastIn = {}; // the sub tab last used under each main tab
  function openModule(m) {
    if (book) { commit(); if (barAt) barDone(); if (/^(foot|fname)/.test(doc.activeElement.id)) doc.activeElement.blur(); mod.state = { book, media, tab, zoom, view, sel, undo, redo, saved: $('saved').textContent, bad: $('saved').className }; }
    mod = m; $('toast').hidden = true; $('mergeBox').hidden = true; document.querySelector('.tools [data-do=mergePanel]').setAttribute('aria-expanded', 'false');
    if (m.state) { ({ book, media, tab, zoom, view, sel, undo, redo } = m.state); $('saved').textContent = m.state.saved; $('saved').className = m.state.bad; }
    else { undo = []; redo = []; $('saved').className = ''; load(); sel = home(); }
    $('fname').value = fileName(); doc.title = (m.group ? m.group + ' - ' : '') + m.name;
    const link = (x, text, on) => { const a = doc.createElement('a'); a.href = '#' + x.id; a.textContent = text; if (on) a.setAttribute('aria-current', 'page'); return a; };
    if (m.group) lastIn[m.group] = m;
    $('modules').replaceChildren(...MODULES.filter((x, i) => !x.group || MODULES.findIndex(y => y.group === x.group) === i).map(x => x.group ? link(lastIn[x.group] || x, x.group, x.group === m.group) : link(x, x.name, x === m)));
    $('subs').hidden = !m.group; $('subs').setAttribute('aria-label', (m.group || '') + ' registers'); $('subs').replaceChildren(...MODULES.filter(x => m.group && x.group === m.group).map(x => link(x, x.name, x === m)));
    $('modules').querySelector('[aria-current]').scrollIntoView({ block: 'nearest', inline: 'nearest' });
    render(); $('scroll').scrollTo(0, 0); focusGrid();
    // Work saved before the format was blank still holds the example figures; ask once before replacing it.
    if (!book.blank) ask('Start with the blank format?', 'Your earlier work saved in this browser still has the example details in it. Start blank to remove them, or cancel to keep that work.', 'Start blank').then(yes => { if (yes) startBlank(); else { book.blank = 1; save(); } });
    else if (oldSheet) { oldSheet = false; ask('Remove "Document Issue Register (2)"?', 'This sheet is no longer in the register, but your saved work has entries in it. Removing it also removes those entries. You can undo this until you close the page.', 'Remove').then(yes => { const i = book.sheets.findIndex(s => s.name === 'Document Issue Register (2)'); if (yes && i >= 0) change(() => { book.sheets.splice(i, 1); if (tab >= i && tab) tab--; sel = home(); }, 'Removed the old sheet.'); else save(); }); }
  }
  const fromHash = () => MODULES.find(m => '#' + m.id === location.hash) || MODULES[0];
  window.addEventListener('hashchange', () => { const d = doc.querySelector('dialog[open]'); if (d) d.close('no'); if (fromHash() !== mod) openModule(fromHash()); });

  /* ---------- dark and light theme (screen only; the Excel file is never affected) ---------- */
  const isDark = () => doc.documentElement.dataset.theme === 'dark';
  function setTheme(dark) { if (dark) doc.documentElement.dataset.theme = 'dark'; else delete doc.documentElement.dataset.theme; $('theme').textContent = dark ? 'Light theme' : 'Dark theme'; }
  $('theme').onclick = () => { setTheme(!isDark()); try { localStorage.setItem('mop-theme', isDark() ? 'dark' : 'light'); } catch (e) { /* lasts until the page is closed */ } };
  window.addEventListener('storage', e => { if (e.key === 'mop-theme') setTheme(e.newValue === 'dark'); });
  setTheme(isDark());

  const lg = window.MOP_TEMPLATE.media.m0; if (lg) $('logo').src = `data:image/${lg.ext};base64,${lg.b64}`; else $('logo').hidden = true;
  openModule(fromHash());
})();
