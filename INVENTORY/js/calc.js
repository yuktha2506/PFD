// The workbook's formulas, in one place. Used by the screen and by both downloads.
(function () {
  const n = v => (typeof v === 'number' && isFinite(v) ? v : 0);
  const blank = v => v === null || v === undefined || v === '';
  const empty = v => (v && typeof v === 'object' ? Object.values(v).every(empty) : blank(v));  // nothing typed anywhere in it
  const noEntries = sheet => empty({ ...sheet, unit: '', file: '', savedId: '' });     // a unit or file name alone does not count as an entry
  const sum = a => a.reduce((x, y) => x + n(y), 0);

  // "6*2000*6300" or "6 x 2000 x 6300" -> [6, 2000, 6300]; null when it is not three numbers
  function parseSize(t) {
    const m = /^\s*(\d*\.?\d+)\s*(?:mm)?\s*[*x×]\s*(\d*\.?\d+)\s*(?:mm)?\s*[*x×]\s*(\d*\.?\d+)\s*(?:mm)?\s*$/i.exec(t || '');
    return m && m.slice(1).map(Number);
  }
  const joinSize = r => ([r.t, r.w, r.l].every(blank) ? '' : [r.t, r.w, r.l].map(n).join('*'));

  // A BOM cell works like the workbook's: a plain number is the kg itself,
  // { k: 26 } is the formula =26*V8, that is 26 kg x that machine's Req
  const bomKg = (v, req) => (v && typeof v === 'object' ? n(v.k) * n(req) : n(v));

  function plate(p) {
    const rows = p.rows.map(r => {
      const wt = n(r.t) * n(r.w) * n(r.l) * 0.00785 / 1000;          // kg per sheet
      const bom = p.models.map((m, i) => bomKg(r.bom[i], m.req));     // kg per model
      const total = sum(bom);
      const per = x => (wt ? x / wt : 0);
      const bal = total - n(r.stock);                                 // sheet qty in stock is for information only
      const auto = per(bal);
      const sheets = blank(r.sheets) ? auto : n(r.sheets);
      return { size: blank(r.size) ? joinSize(r) : r.size, wt, bom, total,
        sheetQty: per(total), bal, auto, sheets, weight: sheets * wt };
    });
    return { rows, bom: p.models.map((_, i) => sum(rows.map(r => r.bom[i]))),
      total: sum(rows.map(r => r.total)), weight: sum(rows.map(r => r.weight)),
      balance: p.models.map(m => n(m.req) - n(m.produced)) };
  }

  // A metres cell is a plain number, or { q: 18, k: 1.3 } for the formula =18*1.3
  const metres = v => (v && typeof v === 'object' ? n(v.q) * n(v.k) : n(v));

  function section(s) {
    const rows = s.rows.map(r => {
      const m = s.machines.map((k, i) => metres(r.m[i]));       // metres per machine
      const mtrs = sum(m), kgs = mtrs * n(r.kgm);
      const round = n(r.round);                                       // typed by the user, never filled in
      const weight = round * n(r.kgm), bal = weight - n(r.stock);
      return { m, mtrs, kgs, round, short: !blank(r.round) && round < mtrs - 1e-6, weight, bal, final: bal + n(r.extra) };
    });
    const t = k => sum(rows.map(r => r[k]));
    return { rows, m: s.machines.map((_, i) => sum(rows.map(r => r.m[i]))), mtrs: t('mtrs'), kgs: t('kgs'),
      round: t('round'), weight: t('weight'), bal: t('bal'), final: t('final'), stock: sum(s.rows.map(r => r.stock)) };
  }

  const fmt = (v, d = 0) => { const x = +n(v).toFixed(d); return (x || 0).toLocaleString('en-IN', { minimumFractionDigits: d, maximumFractionDigits: d }); };
  const date = iso => (iso ? iso.split('-').reverse().join('-') : '');
  const UNITS = ['UNIT 1', 'UNIT 2', 'UNIT 2A', 'UNIT 3', 'UNIT 4'];
  // The unit is in Roman numerals in the reference: UNIT 2 -> MTC:U-II, UNIT 2A -> MTC:U-IIA
  const ROMAN = { 1: 'I', 2: 'II', 3: 'III', 4: 'IV' };
  const refPrefix = unit => 'MTC:' + (unit ? unit.replace('UNIT ', 'U-').replace(/\d/, d => ROMAN[d]) : '');
  window.Calc = { bomKg, metres, noEntries, parseSize, joinSize, UNITS, refPrefix, plate, section, fmt, date, n, blank, empty };
})();
