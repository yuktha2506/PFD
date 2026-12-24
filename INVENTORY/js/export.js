// PDF and Excel downloads
(function () {
  const { fmt, date, blank, n, empty, refPrefix, parseSize, noEntries } = Calc;
  const CO = 'Micro-Tech CNC Private Limited';
  const NOTE = 'Note: * This Trip Memo is not valid unless Director is signed. * This Memo must be annexed with your bill, if not, the bill will not be accounted for payment.';
  const co = unit => CO + (unit ? ' - ' + unit : '');
  const safe = s => String(s || '').trim().replace(/[^\w.-]+/g, '-') || 'undated';

  function save(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  }

  /* ---------- Excel: live formulas, same layout as the original workbook ---------- */
  const L = c => { let s = ''; while (c > 0) { s = String.fromCharCode(65 + (c - 1) % 26) + s; c = (c - 1 - (c - 1) % 26) / 26; } return s; };
  const thin = { style: 'thin', color: { argb: 'FF7F7F7F' } };
  const box = { top: thin, left: thin, bottom: thin, right: thin };
  const HEAD = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1E8' } };
  const F = (formula, result) => ({ formula, result });
  const val = v => (blank(v) ? null : v);

  function put(ws, r, c, v, o = {}) {
    const x = ws.getCell(r, c);
    x.value = v; x.border = box;
    x.font = { name: 'Calibri', size: o.size || 11, bold: !!(o.head || o.bold) };
    x.alignment = { vertical: 'middle', wrapText: !!(o.head || o.wrap), horizontal: o.align || (o.head ? 'center' : undefined) };
    if (o.head) x.fill = HEAD;
    if (o.fmt) x.numFmt = o.fmt;
    return x;
  }
  function band(ws, r, c1, c2, v, o = {}) {
    for (let c = c1; c <= c2; c++) put(ws, r, c, null, { head: true, ...o });
    ws.getCell(r, c1).value = v;
    if (c2 > c1) ws.mergeCells(r, c1, r, c2);
  }
  const page = (ws, paper, rows) => { ws.pageSetup = { orientation: 'landscape', paperSize: paper, fitToPage: true, fitToWidth: 1, fitToHeight: 0,
    margins: { left: .3, right: .3, top: .4, bottom: .4, header: .2, footer: .2 }, ...(rows ? { printTitlesRow: rows } : {}) }; };

  function plateSheet(wb, p) {
    const ws = wb.addWorksheet('RM PLATE PLAN'), k = Calc.plate(p), nm = p.models.length;
    // Column numbers: B S.No, C description, D size, E-G T/W/L, H wt, I-J stock, K.. models, then totals
    const M = 11, O = M + nm, P = O + 1, Q = O + 2, R = O + 3, S = O + 4, T = O + 5, V = T + 2;
    const r0 = 6, r1 = r0 + p.rows.length - 1, tr = r1 + 2;
    [3, 5.5, 60, 17, 7, 8, 9, 10, 12, 12].forEach((w, i) => ws.getColumn(i + 1).width = w);
    for (let c = M; c < T; c++) ws.getColumn(c).width = 12;
    [12, 6, 8, 11, 12, 14].forEach((w, i) => ws.getColumn(T + i).width = w);
    band(ws, 2, 2, P, co(p.unit), { size: 14 });
    band(ws, 2, Q, Q, 'DATE'); band(ws, 2, R, S, p.date ? new Date(p.date + 'T00:00:00Z') : null, { fmt: 'dd/mm/yy' });
    band(ws, 3, 2, P, 'RM PLATE PLAN MONTH OF - ' + p.month, { size: 14 }); band(ws, 3, Q, S, 'PLAN - ' + p.month);
    band(ws, 4, 2, 3, 'INVENTORY STOCK BOARD'); band(ws, 4, 4, 10, p.month + ' PLAN');
    band(ws, 4, M, P, 'BOM'); band(ws, 4, Q, S, 'PURCHASE'); band(ws, 4, T, V + 3, 'SUMMARY');
    ['S.NO', 'DESCRIPTION', 'REQ SHEET SIZE', 'TK', 'W', 'L', 'SHEET WT', 'AVAILABLE STOCK (KG)', 'AVAILABLE SHEET QTY', ...p.models.map(m => m.name),
      'SUM OF TOTAL', 'SUM OF SHEET QTY', 'BALANCE REQ IN KG', 'BALANCE REQ SHEET QTY', 'ROUND OFF WT (KG)'].forEach((h, i) => put(ws, 5, 2 + i, h, { head: true }));
    band(ws, 5, T, T + 1, 'DESCRIPTION');
    ['REQ', 'PRODUCED', 'BALANCE REQ', 'PRIORITY'].forEach((h, i) => put(ws, 5, V + i, h, { head: true }));
    ws.getRow(5).height = 48;
    p.rows.forEach((d, i) => {
      const r = r0 + i, x = k.rows[i], c = (col, f, v, fm) => put(ws, r, col, F(f, v), { fmt: fm });
      const div = a => `IF($H${r}=0,0,${a}/$H${r})`;
      put(ws, r, 2, i + 1, { align: 'center' }); put(ws, r, 3, d.desc);
      put(ws, r, 4, x.size || null);
      // TK, W and L read from the size, as in the original, so changing the size in Excel updates the row; a value typed over stays typed
      const dims = [d.t, d.w, d.l], z3 = parseSize(x.size), star = z3 && x.size.split('*').length === 3 && !/mm/i.test(x.size);
      dims.forEach((v, j) => star && v === z3[j] ? c(5 + j, `VALUE(TRIM(MID(SUBSTITUTE($D${r},"*",REPT(" ",50)),${j * 50 + 1},50)))`, v) : put(ws, r, 5 + j, val(v)));
      c(8, `(E${r}*F${r}*G${r}*0.00785)/1000`, x.wt, '0.0');
      put(ws, r, 9, val(d.stock)); put(ws, r, 10, val(d.availQty));
      p.models.forEach((m, j) => { const v = d.bom[j]; if (v && typeof v === 'object') c(M + j, `${n(v.k)}*$${L(V)}$${r0 + j}`, x.bom[j], '0;-0;;@'); else put(ws, r, M + j, val(v), { fmt: '0;-0;;@' }); });
      c(O, p.models.map((m, j) => L(M + j) + r).join('+') || '0', x.total, '0;-0;;@');   // zeros hidden, as in the sample
      c(P, div(`${L(O)}${r}`), x.sheetQty, '0.0');
      c(Q, `${L(O)}${r}-I${r}`, x.bal, '0');
      blank(d.sheets) ? c(R, div(`${L(Q)}${r}`), x.sheets, '0.0') : put(ws, r, R, d.sheets, { fmt: '0.0' });
      ws.getCell(r, R).font = { name: 'Calibri', size: 11, bold: true };
      c(S, `${L(R)}${r}*H${r}`, x.weight, '0.0');
    });
    p.models.forEach((m, j) => {
      const r = r0 + j;
      put(ws, r, T, m.name); put(ws, r, T + 1, null); ws.mergeCells(r, T, r, T + 1);
      put(ws, r, V, val(m.req)); put(ws, r, V + 1, val(m.produced));
      put(ws, r, V + 2, F(`${L(V)}${r}-${L(V + 1)}${r}`, k.balance[j])); put(ws, r, V + 3, m.priority || null);
    });
    band(ws, tr, 2, 10, 'TOTAL WT in kgs');
    const tot = (c, v) => put(ws, tr, c, F(`SUM(${L(c)}${r0}:${L(c)}${r1 + 1})`, v), { head: true, fmt: '0' });
    k.bom.forEach((v, j) => tot(M + j, v)); tot(O, k.total);
    [P, Q, R].forEach(c => put(ws, tr, c, null, { head: true })); tot(S, k.weight); ws.getCell(tr, S).numFmt = '0.0';
    ws.views = [{ state: 'frozen', xSplit: 3, ySplit: 5, zoomScale: 80 }]; page(ws, 8, '2:5');
  }

  function sectionSheet(wb, s) {
    const ws = wb.addWorksheet('RM INVENTORY'), k = Calc.section(s), nm = s.machines.length;
    const M = 6, T = M + nm, r0 = 5, r1 = r0 + s.rows.length - 1, tr = r1 + 1;
    [6, 17, 58, 9, 9].forEach((w, i) => ws.getColumn(i + 1).width = w);
    for (let c = M; c < T + 8; c++) ws.getColumn(c).width = 11.5;
    ws.getColumn(T + 8).width = 18; ws.getColumn(T + 9).width = 7;
    const last = T + 9;
    band(ws, 1, 1, last, `${co(s.unit)}\nRaw material Requirement for the Month of ${s.month} (As per Customer sch)`, { size: 14 }); ws.getRow(1).height = 44;
    band(ws, 2, 1, 3, null); band(ws, 2, 4, 5, 'STORE'); band(ws, 2, M, T - 1, 'BOM MTRS'); band(ws, 2, T, last, null);
    band(ws, 3, 1, 2, 'INVENTORY STOCK BOARD'); band(ws, 3, 3, last, 'TUBE, CHANNEL & L ANGLE');
    ['S.NO', 'PART NO', 'DESCRIPTION', 'STD LENGTH', 'KG/MTR', ...s.machines.map(m => m.name), 'TOTAL MTRS', 'REQUIRED KGS', 'ROUND OFF MTR', 'ROUND OFF WEIGHT', 'STOCK (KG)', 'BALANCE (KG)', 'EXTRA (KG)', 'BALANCE + EXTRA', 'REMARK', 'REF']
      .forEach((h, i) => { put(ws, 4, 1 + i, h, { head: true }); });
    ws.getRow(4).height = 36;
    s.rows.forEach((d, i) => {
      const r = r0 + i, x = k.rows[i], c = (col, f, v, fm = '0.00') => put(ws, r, col, F(f, v), { fmt: fm });
      put(ws, r, 1, i + 1, { align: 'center' }); put(ws, r, 2, d.part || null); put(ws, r, 3, d.desc);
      put(ws, r, 4, val(d.len)); put(ws, r, 5, val(d.kgm));
      s.machines.forEach((m, j) => { const v = d.m[j]; if (v && typeof v === 'object') c(M + j, `${n(v.q)}*${n(v.k)}`, x.m[j], 'General'); else put(ws, r, M + j, val(v)); });
      const a = j => L(T + j) + r;
      c(T, s.machines.map((m, j) => L(M + j) + r).join('+') || '0', x.mtrs);
      c(T + 1, `E${r}*${a(0)}`, x.kgs);
      put(ws, r, T + 2, val(d.round));
      c(T + 3, `${a(2)}*E${r}`, x.weight); put(ws, r, T + 4, val(d.stock), { fmt: '0.00' });
      c(T + 5, `${a(3)}-${a(4)}`, x.bal); put(ws, r, T + 6, val(d.extra), { fmt: '0.00' });
      c(T + 7, `${a(5)}+${a(6)}`, x.final); put(ws, r, T + 8, d.remark || null); put(ws, r, T + 9, val(d.ref));
    });
    band(ws, tr, 1, 5, 'TOTAL');
    const extra = s.rows.reduce((q, r) => q + n(r.extra), 0);
    [...k.m, k.mtrs, k.kgs, k.round, k.weight, k.stock, k.bal, extra, k.final].forEach((v, j) =>
      put(ws, tr, M + j, F(`SUM(${L(M + j)}${r0}:${L(M + j)}${r1})`, v), { head: true, fmt: '0.00' }));
    put(ws, tr, T + 8, null, { head: true }); put(ws, tr, T + 9, null, { head: true });
    ws.views = [{ state: 'frozen', xSplit: 3, ySplit: 4, zoomScale: 85 }]; page(ws, 8, '1:4');
  }

  const MEMO = [['from', 'From', 34], ['to', 'To', 34], ['purpose', 'Purpose', 14], ['qty', 'Qty/Weight', 12], ['vehicle', 'Type of Veh.', 14], ['transporter', 'Transporter', 28],
    ['trips', 'No. of Trips', 9], ['rate', 'Trip Rate as per PO', 11], ['invoice', 'Invoice/DC No & Date', 20], ['po', 'PO No & Dt', 18]];
  const SIGN = [['Prepared by:', 'prepared'], ['Checked by:', 'checked'], ['Approved by:', 'approved'], ['Director:', 'director']];

  function memoSheet(wb, m, i = 0) {
    const ws = wb.addWorksheet('TRIP MEMO' + (i ? ' ' + (i + 1) : ''));
    ws.getColumn(1).width = 3; MEMO.forEach((c, i) => ws.getColumn(i + 2).width = c[2]);
    band(ws, 3, 2, 11, CO, { size: 14 }); band(ws, 4, 2, 11, m.unit || '', { size: 13 }); band(ws, 5, 2, 11, 'TRIP MEMO', { size: 13 });
    for (let c = 2; c <= 11; c++) put(ws, 6, c, null, { bold: true });
    ws.getCell('B6').value = 'Ref. No: ' + refPrefix(m.unit); ws.getCell('C6').value = m.ref; ws.getCell('J6').value = 'Date:';
    if (m.date) { ws.getCell('K6').value = new Date(m.date + 'T00:00:00Z'); ws.getCell('K6').numFmt = 'd-mmm-yy'; }
    MEMO.forEach((c, i) => put(ws, 7, i + 2, c[1], { head: true })); ws.getRow(7).height = 45;
    m.lines.forEach((l, j) => { MEMO.forEach((c, i) => put(ws, 8 + j, i + 2, val(l[c[0]]), { wrap: true })); ws.getRow(8 + j).height = 32; });
    const r = 8 + m.lines.length;
    for (let c = 2; c <= 11; c++) { put(ws, r, c, null, { wrap: true }); put(ws, r + 1, c, null, { bold: true }); }
    ws.getCell(r, 2).value = NOTE; ws.mergeCells(r, 2, r, 9); ws.getCell(r, 10).value = m.copy; ws.mergeCells(r, 10, r, 11); ws.getRow(r).height = 32;
    [[2, 3], [4, 5], [6, 8], [9, 11]].forEach(([a, b], i) => { ws.getCell(r + 1, a).value = `${SIGN[i][0]} ${m[SIGN[i][1]] || ''}`.trim();
      ws.getCell(r + 1, a).alignment = { vertical: 'top' }; ws.mergeCells(r + 1, a, r + 1, b); });
    ws.getRow(r + 1).height = 60; page(ws, 9);
  }

  // Leave unused rows and machine columns out of the downloads
  function trim(state) {
    const s = JSON.parse(JSON.stringify(state));
    const cols = (heads, rows, key) => { for (let i = heads.length - 1; i >= 0; i--) if (empty(heads[i]) && rows.every(r => blank(r[key][i]))) { heads.splice(i, 1); rows.forEach(r => r[key].splice(i, 1)); } };
    const rows = a => { const k = a.filter(r => !empty(r)); return k.length ? k : a.slice(0, 1); };
    cols(s.plate.models, s.plate.rows, 'bom'); cols(s.section.machines, s.section.rows, 'm');
    s.plate.rows = rows(s.plate.rows); s.section.rows = rows(s.section.rows);
    s.memos.forEach(m => m.lines = rows(m.lines));
    return s;
  }

  // Every trip memo that has something in it (one blank memo if none do)
  const filledMemos = s => { const a = s.memos.filter(m => !noEntries(m)); return a.length ? a : s.memos.slice(0, 1); };

  async function xlsx(state, which) {
    state = trim(state);
    const wb = new ExcelJS.Workbook(); wb.calcProperties.fullCalcOnLoad = true;
    const memo = state.memos[state.memo];
    if (which !== 'section' && which !== 'memo') plateSheet(wb, state.plate);
    if (which === 'section' || which === 'all') sectionSheet(wb, state.section);
    if (which === 'memo') memoSheet(wb, memo);
    if (which === 'all') filledMemos(state).forEach((m, i) => memoSheet(wb, m, i));
    const buf = await wb.xlsx.writeBuffer();
    save(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), fileName(state, which) + '.xlsx');
  }
  const u = d => (d.unit ? safe(d.unit) + '_' : '');
  // The name typed by the user, without characters Windows does not allow; otherwise one made from the sheet's details
  const cleanName = t => String(t || '').replace(/[\\/:*?"<>|\x00-\x1f]+/g, '-').replace(/\.(xlsx|pdf|html)$/i, '').replace(/^[\s.]+|[\s.]+$/g, '');
  const fileName = (s, w) => cleanName((w === 'memo' ? s.memos[s.memo] : s[w] || {}).file) || autoName(s, w);
  const autoName = (s, w) => ({ plate: 'RM_PLATE_PLAN_' + u(s.plate) + safe(s.plate.month), section: 'RM_INVENTORY_' + u(s.section) + safe(s.section.month),
    memo: 'TRIP_MEMO_' + u(s.memos[s.memo]) + safe(s.memos[s.memo].ref), all: 'RM_INVENTORY_ALL_' + [...new Set([s.plate, s.section, ...s.memos].map(u))].join('') + safe(s.plate.month || s.section.month) })[w];

  /* ---------- PDF ---------- */
  const GRID = { theme: 'grid', margin: { left: 7, right: 7, top: 10, bottom: 11 },
    styles: { fontSize: 6.2, cellPadding: .9, lineColor: 130, lineWidth: .1, textColor: 20, valign: 'middle' },
    headStyles: { fillColor: [217, 225, 232], textColor: 20, halign: 'center', lineWidth: .1, lineColor: 130 },
    footStyles: { fillColor: [217, 225, 232], textColor: 20, halign: 'right', lineWidth: .1, lineColor: 130 }, showFoot: 'lastPage', rowPageBreak: 'avoid' };
  const right = (a, b) => { const o = {}; for (let i = a; i <= b; i++) o[i] = { halign: 'right' }; return o; };
  const num = (v, d) => (blank(v) ? '' : fmt(v, d));
  const raw = v => (blank(v) ? '' : String(v));
  const z = (v, d) => (Math.abs(v) < 1e-9 ? '' : fmt(v, d));

  function title(doc, a, b, rt) {
    doc.setFont('helvetica', 'bold').setFontSize(12).text(a, 7, 11); doc.setFontSize(9.5).text(b, 7, 16.5);
    doc.text(rt, doc.internal.pageSize.width - 7, 16.5, { align: 'right' });
  }
  // Each *Doc returns { title, tables }: drawn by pdf() and by html(), so both always show the same thing
  function plateDoc(p) {
    const k = Calc.plate(p), nm = p.models.length;
    return { title: [co(p.unit), 'RM PLATE PLAN - MONTH OF ' + p.month, 'Date: ' + date(p.date)], tables: [{ ...GRID,
      head: [[{ content: 'INVENTORY STOCK BOARD', colSpan: 2 }, { content: p.month + ' PLAN', colSpan: 4 }, { content: 'BOM (KG)', colSpan: nm + 2 }, { content: 'PURCHASE', colSpan: 3 }],
        ['S.NO', 'DESCRIPTION', 'REQ SHEET SIZE', 'SHEET WT', 'AVAILABLE STOCK KG', 'AVAILABLE SHEET QTY', ...p.models.map(m => m.name), 'SUM OF TOTAL', 'SUM OF SHEET QTY', 'BALANCE REQ KG', 'BALANCE REQ SHEETS', 'ROUND OFF WT KG']],
      body: p.rows.map((d, i) => { const x = k.rows[i]; return [i + 1, d.desc, x.size, fmt(x.wt, 1), raw(d.stock), raw(d.availQty), ...x.bom.map(v => z(v)), z(x.total), fmt(x.sheetQty, 1), fmt(x.bal), fmt(x.sheets, 1), fmt(x.weight, 1)]; }),
      foot: [[{ content: 'TOTAL WT in kgs', colSpan: 6 }, ...k.bom.map(v => fmt(v)), fmt(k.total), '', '', '', fmt(k.weight, 1)]],
      columnStyles: { ...right(3, 10 + nm), [9 + nm]: { halign: 'right', fontStyle: 'bold' }, 0: { halign: 'center', cellWidth: 8 }, 1: { cellWidth: 72 }, 2: { cellWidth: 20 } } },
    { ...GRID, gap: 6, tableWidth: 110, pageBreak: 'avoid', showFoot: 'never',
      head: [['SUMMARY', 'REQ', 'PRODUCED', 'BALANCE REQ', 'PRIORITY']],
      body: p.models.map((m, j) => [m.name, raw(m.req), raw(m.produced), fmt(k.balance[j]), m.priority || '']), columnStyles: right(1, 3) }] };
  }
  function sectionDoc(s) {
    const k = Calc.section(s), nm = s.machines.length;
    const extra = s.rows.reduce((q, r) => q + n(r.extra), 0);
    return { title: [co(s.unit), 'RAW MATERIAL REQUIREMENT FOR THE MONTH OF ' + s.month + ' (as per customer schedule)', 'Tube, Channel & L Angle'],
      tables: [{ ...GRID, styles: { ...GRID.styles, fontSize: 5.6, cellPadding: .8 },
      head: [['S.NO', 'PART NO', 'DESCRIPTION', 'STD LEN', 'KG/ MTR', ...s.machines.map(m => m.name), 'TOTAL MTRS', 'REQD KGS', 'ROUND OFF MTR', 'ROUND OFF WT', 'STOCK KG', 'BALANCE KG', 'EXTRA KG', 'BAL + EXTRA', 'REMARK', 'REF']],
      body: s.rows.map((d, i) => { const x = k.rows[i]; return [i + 1, d.part, d.desc, raw(d.len), raw(d.kgm), ...x.m.map(v => (v ? String(+v.toFixed(2)) : '')), fmt(x.mtrs, 2), fmt(x.kgs, 1), raw(d.round), fmt(x.weight, 1), num(d.stock, 1), fmt(x.bal, 1), num(d.extra, 1), fmt(x.final, 1), d.remark, raw(d.ref)]; }),
      foot: [[{ content: 'TOTAL', colSpan: 5 }, ...k.m.map(v => String(+v.toFixed(2))), fmt(k.mtrs, 1), fmt(k.kgs, 1), fmt(k.round, 1), fmt(k.weight, 1), fmt(k.stock, 1), fmt(k.bal, 1), fmt(extra, 1), fmt(k.final, 1), '', '']],
      columnStyles: { ...right(3, 12 + nm), 0: { halign: 'center', cellWidth: 7 }, 1: { cellWidth: 19 }, 2: { cellWidth: 58 }, [13 + nm]: { cellWidth: 17 }, [14 + nm]: { halign: 'right' } } }] };
  }
  function memoDoc(m) {
    return { centre: [CO, m.unit || '', 'TRIP MEMO'], title: ['', 'Ref. No: ' + refPrefix(m.unit) + '  ' + (m.ref || ''), 'Date: ' + date(m.date)], tables: [{ ...GRID, styles: { ...GRID.styles, fontSize: 8.5, cellPadding: 1.8 }, head: [MEMO.map(x => x[1])],
      body: m.lines.map(l => MEMO.map(x => (typeof l[x[0]] === 'number' ? l[x[0]].toLocaleString('en-IN') : raw(l[x[0]])))),
      columnStyles: { 0: { cellWidth: 40 }, 1: { cellWidth: 40 }, 3: { halign: 'right' }, 5: { cellWidth: 42 }, 6: { halign: 'right' }, 7: { halign: 'right' } } },
    { ...GRID, gap: 0, styles: { ...GRID.styles, fontSize: 7.5, cellPadding: 1.8 }, body: [[NOTE, m.copy || '']],
      columnStyles: { 1: { cellWidth: 45, halign: 'right', fontStyle: 'bold' } } },
    { ...GRID, gap: 0, sign: true, pageBreak: 'avoid', styles: { ...GRID.styles, fontSize: 9, cellPadding: 2, minCellHeight: 24, valign: 'top', fontStyle: 'bold' },
      body: [SIGN.map(([t, f]) => t + '\n' + (m[f] || ''))] }] };
  }
  const describe = (s, w) => (w === 'plate' ? plateDoc(s.plate) : w === 'section' ? sectionDoc(s.section) : memoDoc(s.memos[s.memo]));

  /* ---------- HTML: one self-contained page, also used for View ---------- */
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
  function html(state, which) {
    state = trim(state);
    // The full set gets one tab per sheet; all trip memos share the third. The tabs are plain CSS, so they need no script
    const tabs = which === 'all' ? [['RM Plate Plan', [plateDoc(state.plate)]], ['RM Inventory', [sectionDoc(state.section)]], ['Trip Memo', filledMemos(state).map(memoDoc)]] : null;
    const row = (cells, tag, t) => '<tr>' + cells.map((c, i) => {
      const o = c && typeof c === 'object' ? c : { content: c }, st = tag === 'td' && t.columnStyles && t.columnStyles[i];
      return `<${tag}${o.colSpan ? ` colspan="${o.colSpan}"` : ''}${st ? ` class="${[st.halign, st.fontStyle && 'b', !t.sign && 'one'].filter(Boolean).join(' ')}"` : ''}>${esc(o.content).replace(/\n/g, '<br>')}</${tag}>`;
    }).join('') + '</tr>';
    const part = (rows, tag, el, t) => (rows ? `<${el}>${rows.map(r => row(r, tag, t)).join('')}</${el}>` : '');
    const draw = docs => docs.map(d => `<section>
${d.centre ? `<div class="centre"><h1>${esc(d.centre[0])}</h1><p>${esc(d.centre[1])}</p><p>${esc(d.centre[2])}</p></div>` : `<h1>${esc(d.title[0])}</h1>`}
<div class="line"><span>${esc(d.title[1])}</span><span>${esc(d.title[2])}</span></div>
${d.tables.map(t => `<table class="${t.tableWidth ? '' : 'full'}${t.gap === 0 ? ' join' : ''}${t.sign ? ' sign' : ''}">${part(t.head, 'th', 'thead', t)}${part(t.body, 'td', 'tbody', t)}${part(t.foot, 'th', 'tfoot', t)}</table>`).join('\n')}
</section>`).join('\n');
    return `<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>${esc(fileName(state, which))}</title><style>
body{margin:20px;font:13px/1.35 Arial,Helvetica,sans-serif;color:#1c2733;background:#fff}
h1{font-size:18px;margin:0 0 4px}h2{font-size:14px;margin:0}.centre{text-align:center}.centre p{margin:2px 0;font-weight:bold;font-size:15px}
.line{display:flex;justify-content:space-between;gap:20px;font-weight:bold;margin:0 0 10px}
table{border-collapse:collapse;font-size:12px;margin-top:18px}table.full{width:100%}table.join{margin-top:-1px}
th,td{border:1px solid #7f8b96;padding:4px 6px}thead th,tfoot th{background:#d9e1e8}tfoot th{text-align:right}.right{text-align:right}.b{font-weight:bold}.center{text-align:center}
section+section{margin-top:36px;padding-top:28px;border-top:2px solid #b8c2cb}
.sign td{height:80px;vertical-align:top;font-weight:bold;width:25%}
input[name=tab]{position:absolute;opacity:0;pointer-events:none}
nav{display:flex;gap:4px;border-bottom:2px solid #1c2733;margin-bottom:18px;position:sticky;top:0;background:#fff;padding-top:6px}
nav label{padding:9px 18px;cursor:pointer;font-weight:bold;font-size:14px;background:#e6ebf0;border-radius:4px 4px 0 0}nav label:hover{background:#d3dce4}
.panel{display:none}
${[0, 1, 2].map(i => `#t${i}:checked~.p${i}{display:block}#t${i}:checked~nav label[for=t${i}]{background:#1c2733;color:#fff}#t${i}:focus-visible~nav label[for=t${i}]{outline:2px solid #2a8fce;outline-offset:2px}`).join('\n')}
@media screen{.one{white-space:nowrap}.join .one{white-space:normal}}
@media print{nav{display:none}.panel{display:block}.panel+.panel{break-before:page}@page{size:landscape;margin:8mm}body{margin:0}table{font-size:7.5px}th,td{padding:2px 3px}tr{break-inside:avoid}tfoot{display:table-row-group}section+section{break-before:page;margin:0;padding:0;border:0}*{print-color-adjust:exact;-webkit-print-color-adjust:exact}}
</style></head><body>
${tabs ? tabs.map((t, i) => `<input type="radio" name="tab" id="t${i}"${i ? '' : ' checked'}>`).join('') + `<nav>${tabs.map((t, i) => `<label for="t${i}">${t[0]}</label>`).join('')}</nav>` + tabs.map((t, i) => `<div class="panel p${i}">${draw(t[1])}</div>`).join('\n') : draw([describe(state, which)])}
</body></html>`;
  }
  const saveHtml = (state, which) => save(new Blob([html(state, which)], { type: 'text/html;charset=utf-8' }), fileName(state, which) + '.html');

  /* ---------- PDF drawing ---------- */
  function pdf(state, which) {
    state = trim(state);
    const doc = new jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    const d = describe(state, which), { width: W, height: H } = doc.internal.pageSize;
    if (d.centre) {
      d.centre.forEach((t, i) => doc.setFont('helvetica', 'bold').setFontSize([15, 11, 13][i]).text(t, W / 2, [15, 21, 28][i], { align: 'center' }));
      doc.setFontSize(10).text(d.title[1], 7, 36).text(d.title[2], W - 7, 36, { align: 'right' });
    } else title(doc, ...d.title);
    d.tables.forEach(({ gap, sign, ...t }, i) => doc.autoTable({ ...t, startY: i ? doc.lastAutoTable.finalY + gap : d.centre ? 39 : 20 }));
    const N = doc.getNumberOfPages();
    for (let i = 1; i <= N; i++) { doc.setPage(i); doc.setFont('helvetica', 'normal').setFontSize(7).text(`Page ${i} of ${N}`, W - 7, H - 5, { align: 'right' }); }
    save(doc.output('blob'), fileName(state, which) + '.pdf');
  }
  window.Exporter = { xlsx, pdf, html, saveHtml, fileName, autoName, trim, save, MEMO, SIGN };
})();
