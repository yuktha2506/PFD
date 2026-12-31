/* Sheet model: formulas, number formats, and row/column/merge/page-break operations. No DOM here.
   Book  = { file, styles:[style], sheets:[Sheet] }
   Sheet = { name, hidden, rows:[{h,br,cells:[Cell|null]}], cols:[{w,br,hidden}], merges:[[r1,c1,r2,c2]],
             titleRows, titleCols, landscape, paper, margins, images:[{media,c,co,r,ro,w,h}] }
   Cell  = { v, f, s }   v: value (dates are Excel serial numbers), f: formula without "=", s: style index
   br = a page break after that row / column. */
(function (root) {
  'use strict';
  const M = {};
  const FUNCS = {};

  M.colName = i => { let s = ''; i++; while (i) { s = String.fromCharCode(65 + (i - 1) % 26) + s; i = Math.floor((i - 1) / 26); } return s; };
  M.colIndex = s => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  M.clone = x => JSON.parse(JSON.stringify(x));
  M.cell = (sh, r, c) => (sh.rows[r] && sh.rows[r].cells[c]) || null;
  M.ensure = (sh, r, c) => sh.rows[r].cells[c] || (sh.rows[r].cells[c] = { v: null, s: 0 });
  M.mergeAt = (sh, r, c) => sh.merges.find(m => r >= m[0] && r <= m[2] && c >= m[1] && c <= m[3]) || null;
  M.styleId = (book, st) => {
    const k = JSON.stringify(st);
    let i = book.styles.findIndex(x => JSON.stringify(x) === k);
    if (i < 0) i = book.styles.push(st) - 1;
    return i;
  };

  /* ---------- formulas ---------- */
  const err = code => { const e = new Error(code); e.xl = code; return e; };
  function tokenize(src) {
    const re = /\s*(?:("(?:[^"]|"")*")|(\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)|(\$?[A-Za-z]{1,3}\$?\d+(?![A-Za-z0-9_(!]))|([A-Za-z_][A-Za-z0-9_.]*)|(<=|>=|<>|[-+*\/^&=<>(),:%]))/y;
    const out = []; let pos = 0;
    src = src.trimEnd();
    while (pos < src.length) {
      re.lastIndex = pos;
      const m = re.exec(src);
      if (!m) throw err('#UNSUPPORTED');
      pos = re.lastIndex;
      if (m[1] != null) out.push({ t: 'str', v: m[1].slice(1, -1).replace(/""/g, '"') });
      else if (m[2] != null) out.push({ t: 'num', v: +m[2] });
      else if (m[3] != null) { const p = /([A-Z]+)(\d+)/i.exec(m[3].replace(/\$/g, '')); out.push({ t: 'ref', r: +p[2] - 1, c: M.colIndex(p[1]) }); }
      else if (m[4] != null) out.push({ t: 'name', v: m[4].toUpperCase() });
      else out.push({ t: 'op', v: m[5] });
    }
    return out;
  }
  const num = v => {
    if (v == null || v === '') return 0;
    if (typeof v === 'boolean') return +v;
    if (typeof v === 'number') return v;
    const n = Number(v); if (isNaN(n)) throw err('#VALUE!'); return n;
  };
  const scalar = v => (v && v.range ? (v.range.length === 1 ? v.range[0] : (() => { throw err('#VALUE!'); })()) : v);
  // Like Excel: text and blanks inside ranges are ignored by SUM/AVERAGE etc.
  const nums = args => { const o = []; args.forEach(a => { if (a && a.range) a.range.forEach(v => typeof v === 'number' && o.push(v)); else o.push(num(a)); }); return o; };
  FUNCS.SUM = a => nums(a).reduce((x, y) => x + y, 0);
  FUNCS.AVERAGE = a => { const n = nums(a); if (!n.length) throw err('#DIV/0!'); return n.reduce((x, y) => x + y, 0) / n.length; };
  FUNCS.MIN = a => { const n = nums(a); return n.length ? Math.min(...n) : 0; };
  FUNCS.MAX = a => { const n = nums(a); return n.length ? Math.max(...n) : 0; };
  FUNCS.COUNT = a => a.reduce((k, x) => k + (x && x.range ? x.range.filter(v => typeof v === 'number').length : typeof x === 'number' ? 1 : 0), 0);
  FUNCS.COUNTA = a => a.reduce((k, x) => k + (x && x.range ? x.range.filter(v => v != null).length : 1), 0);
  FUNCS.ABS = a => Math.abs(num(scalar(a[0])));
  FUNCS.ROUND = a => { const p = 10 ** num(scalar(a[1])), x = num(scalar(a[0])); return Math.sign(x) * Math.round(Math.abs(x) * p + 1e-9) / p; };

  FUNCS.MID = a => { const s = scalar(a[0]); return String(s ?? '').substr(num(scalar(a[1])) - 1, num(scalar(a[2]))); };
  FUNCS.TODAY = () => { const d = new Date(); return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 864e5 + 25569; };
  FUNCS.EDATE = a => { // the same day some months later, or the last day of a shorter month
    const d = new Date((Math.floor(num(scalar(a[0]))) - 25569) * 864e5), m = d.getUTCMonth() + Math.trunc(num(scalar(a[1]))), last = new Date(Date.UTC(d.getUTCFullYear(), m + 1, 0)).getUTCDate();
    return Date.UTC(d.getUTCFullYear(), m, Math.min(d.getUTCDate(), last)) / 864e5 + 25569;
  };

  M.calculator = function (sh) {
    const memo = new Map(), busy = new Set();
    function value(r, c) {
      const cell = M.cell(sh, r, c);
      if (!cell) return null;
      if (cell.f == null) return cell.v;
      const k = r + ',' + c;
      if (memo.has(k)) return memo.get(k);
      if (busy.has(k)) return { error: '#CIRC!' };
      busy.add(k);
      let v;
      try { v = scalar(evaluate(cell.f)); if (v == null) v = 0; }
      // Anything outside the supported functions keeps the last value Excel saved.
      catch (e) { v = e.xl === '#UNSUPPORTED' ? cell.v : { error: e.xl || '#ERROR!' }; }
      busy.delete(k); memo.set(k, v);
      return v;
    }
    const read = (r, c) => { const v = value(r, c); if (v && v.error) throw err(v.error); return v; };
    function evaluate(src) {
      const t = tokenize(src); let i = 0;
      const is = v => t[i] && t[i].t === 'op' && t[i].v === v;
      const need = v => { if (!is(v)) throw err('#ERROR!'); i++; };
      // `run` is false while skipping the branch of IF/IFERROR that is not taken.
      function cmp(run) {
        let a = cat(run);
        while (t[i] && t[i].t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(t[i].v)) {
          const o = t[i++].v; let b = cat(run); if (!run) continue;
          a = scalar(a); b = scalar(b);
          if (a == null) a = typeof b === 'string' ? '' : 0; if (b == null) b = typeof a === 'string' ? '' : 0;
          a = o === '=' ? a === b : o === '<>' ? a !== b : o === '<' ? a < b : o === '>' ? a > b : o === '<=' ? a <= b : a >= b;
        }
        return a;
      }
      function cat(run) { let a = add(run); while (is('&')) { i++; const b = add(run); if (run) a = String(scalar(a) ?? '') + String(scalar(b) ?? ''); } return a; }
      function add(run) { let a = mul(run); while (is('+') || is('-')) { const o = t[i++].v, b = mul(run); if (run) a = o === '+' ? num(scalar(a)) + num(scalar(b)) : num(scalar(a)) - num(scalar(b)); } return a; }
      function mul(run) {
        let a = pow(run);
        while (is('*') || is('/')) { const o = t[i++].v, b = pow(run); if (!run) continue; const x = num(scalar(a)), y = num(scalar(b)); if (o === '/' && y === 0) throw err('#DIV/0!'); a = o === '*' ? x * y : x / y; }
        return a;
      }
      function pow(run) { let a = unary(run); while (is('^')) { i++; const b = unary(run); if (run) a = num(scalar(a)) ** num(scalar(b)); } return a; }
      function unary(run) {
        if (is('-')) { i++; const v = unary(run); return run ? -num(scalar(v)) : 0; }
        if (is('+')) { i++; return unary(run); }
        let v = atom(run); while (is('%')) { i++; if (run) v = num(scalar(v)) / 100; } return v;
      }
      function atom(run) {
        const k = t[i++]; if (!k) throw err('#ERROR!');
        if (k.t === 'num' || k.t === 'str') return k.v;
        if (k.t === 'op' && k.v === '(') { const v = cmp(run); need(')'); return v; }
        if (k.t === 'ref') {
          if (!is(':')) return run ? read(k.r, k.c) : 0;
          i++; const e = t[i++]; if (!e || e.t !== 'ref') throw err('#ERROR!');
          const out = []; if (run) for (let r = Math.min(k.r, e.r); r <= Math.max(k.r, e.r); r++) for (let c = Math.min(k.c, e.c); c <= Math.max(k.c, e.c); c++) out.push(read(r, c));
          return { range: out };
        }
        if (k.t === 'name') {
          if (k.v === 'TRUE' || k.v === 'FALSE') return k.v === 'TRUE';
          need('(');
          if (k.v === 'IF') {
            const q = scalar(cmp(run)); let a = true, b = false;
            const yes = typeof q === 'string' ? (() => { throw err('#VALUE!'); })() : !!q;
            if (is(',')) { i++; a = cmp(run && yes); } if (is(',')) { i++; b = cmp(run && !yes); }
            need(')'); return yes ? a : b;
          }
          if (k.v === 'IFERROR') {
            const at = i; let a, bad = false;
            try { a = scalar(cmp(run)); } catch (e) { if (e.xl === '#UNSUPPORTED') throw e; bad = true; i = at; cmp(false); }
            need(','); const b = cmp(run && bad); need(')'); return bad ? b : a;
          }
          if (!FUNCS[k.v]) throw err('#UNSUPPORTED');
          const args = []; if (!is(')')) { args.push(cmp(run)); while (is(',')) { i++; args.push(cmp(run)); } }
          need(')'); return run ? FUNCS[k.v](args) : 0;
        }
        throw err('#ERROR!');
      }
      const v = cmp(true); if (i < t.length) throw err('#ERROR!'); return v;
    }
    return value;
  };

  // Rewrites the references of a formula. fn(axis 'r'|'c', start, end, isRange) -> [start,end] or null (deleted).
  function mapRefs(f, fn) {
    return f.split(/("(?:[^"]|"")*")/).map((part, i) => i % 2 ? part :
      part.replace(/(?<![A-Za-z0-9_.!'\]$])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(!])/g,
        (_, d1, c1, d2, r1, d3, c2, d4, r2) => {
          const range = c2 != null, C1 = M.colIndex(c1), R1 = +r1 - 1;
          const c = fn('c', C1, range ? M.colIndex(c2) : C1, range), r = fn('r', R1, range ? +r2 - 1 : R1, range);
          if (!c || !r) return '#REF!';
          return d1 + M.colName(c[0]) + d2 + (r[0] + 1) + (range ? ':' + d3 + M.colName(c[1]) + d4 + (r[1] + 1) : '');
        })).join('');
  }
  M.moveFormula = (f, dr, dc) => mapRefs(f, (ax, a, b) => { const d = ax === 'r' ? dr : dc; return a + d < 0 ? null : [a + d, b + d]; });
  const eachFormula = (sh, fn) => sh.rows.forEach((row, r) => row.cells.forEach((c, i) => { if (c && c.f != null) c.f = fn(c.f, r, i); }));

  // Where an interval lands when a line is inserted at p, next to reference line `ref`.
  // Groups containing the reference line grow; a total's range also grows when the line is added at its end.
  function growSpan(a, b, p, ref, touchEnd) {
    if (b > a && ((ref >= a && ref <= b) || (touchEnd && p === b + 1))) return [a, b + 1];
    if (a >= p) return [a + 1, b + 1];
    if (b >= p) return [a, b + 1];
    return [a, b];
  }
  const cutSpan = (a, b, p) => a === p && b === p ? null : [a > p ? a - 1 : a, b >= p ? b - 1 : b];

  /* ---------- rows and columns ---------- */
  function insertLine(sh, axis, ref, after) {
    const row = axis === 'r', p = ref + (after ? 1 : 0), o = row ? 0 : 1, joined = [];
    // A merged block's text lives in its first cell; remember it in case that cell moves.
    const heads = sh.merges.map(m => M.cell(sh, m[0], m[1]));
    const old = sh.merges.map(m => [m[0], m[1]]);
    const source = row ? sh.rows[ref].cells.map(c => c && { ...c }) : null;
    eachFormula(sh, f => mapRefs(f, (ax, a, b, range) => ax === axis ? growSpan(a, b, p, ref, range) : [a, b]));
    if (row) {
      const src = sh.rows[ref];
      const cells = source.map((c, i) => {
        if (!c) return null;
        const n = { v: null, s: c.s };
        if (c.f != null) { // copy formulas that only look along their own row (Total, Avg)
          let own = true; mapRefs(c.f, (ax, a, b) => { if (ax === 'r' && (a !== ref || b !== ref)) own = false; return [a, b]; });
          if (own) n.f = M.moveFormula(c.f, p - ref, 0);
        }
        return n;
      });
      sh.rows.splice(p, 0, { h: src.h, cells });
      // A column whose heading spans several columns (G8D STATUS) keeps its cells joined in the new row too.
      if (ref >= sh.titleRows) sh.merges.filter(m => m[0] === ref && m[2] === ref && sh.merges.some(t => t[2] < sh.titleRows && t[2] === sh.titleRows - 1 && t[1] === m[1] && t[3] === m[3])).forEach(m => joined.push([p, m[1], p, m[3]]));
      if (after && src.br) { delete src.br; sh.rows[p].br = true; }
      if (p < sh.titleRows) sh.titleRows++;
    } else {
      const src = sh.cols[ref];
      sh.rows.forEach(r => { const c = r.cells[ref]; while (r.cells.length < sh.cols.length) r.cells.push(null); r.cells.splice(p, 0, c ? { v: null, s: c.s } : null); });
      sh.cols.splice(p, 0, { w: src.w });
      if (after && src.br) { delete src.br; sh.cols[p].br = true; }
      if (p < sh.titleCols) sh.titleCols++;
    }
    sh.merges.forEach((m, i) => {
      [m[o], m[o + 2]] = growSpan(m[o], m[o + 2], p, ref, false);
      const h = heads[i]; if (!h) return;
      const at = [old[i][0], old[i][1]]; if (at[o] >= p) at[o]++;
      if (at[0] !== m[0] || at[1] !== m[1]) { sh.rows[at[0]].cells[at[1]] = { v: null, s: h.s }; sh.rows[m[0]].cells[m[1]] = h; }
    });
    sh.merges.push(...joined);
    const k = row ? 'r' : 'c'; sh.images.forEach(g => { if (g[k] >= p) g[k]++; });
  }
  function deleteLine(sh, axis, p) {
    const row = axis === 'r', o = row ? 0 : 1;
    sh.merges = sh.merges.filter(m => {
      if (m[o] === p && m[o + 2] > p) { // keep the merged text when its first line goes
        const h = M.cell(sh, m[0], m[1]);
        if (h) sh.rows[m[0] + (row ? 1 : 0)].cells[m[1] + (row ? 0 : 1)] = h;
      }
      const n = cutSpan(m[o], m[o + 2], p); if (!n) return false;
      [m[o], m[o + 2]] = n; return m[0] !== m[2] || m[1] !== m[3];
    });
    if (row) {
      if (sh.rows[p].br && p > 0) sh.rows[p - 1].br = true;
      sh.rows.splice(p, 1); if (p < sh.titleRows) sh.titleRows--;
    } else {
      if (sh.cols[p].br && p > 0) sh.cols[p - 1].br = true;
      sh.cols.splice(p, 1); sh.rows.forEach(r => r.cells.splice(p, 1)); if (p < sh.titleCols) sh.titleCols--;
    }
    eachFormula(sh, f => mapRefs(f, (ax, a, b) => ax === axis ? cutSpan(a, b, p) : [a, b]));
    const k = row ? 'r' : 'c';
    if (!row || p >= sh.titleRows) sh.images = sh.images.filter(g => g[k] !== p || g.r < sh.titleRows); // a photo goes with its row or column
    sh.images.forEach(g => { if (g[k] > p) g[k]--; });
  }
  M.insert = (sh, axis, from, to, after) => { for (let i = from; i <= to; i++) insertLine(sh, axis, after ? to : from, after); };
  M.remove = (sh, axis, from, to) => { for (let i = to; i >= from; i--) deleteLine(sh, axis, i); };
  M.merge = (sh, r1, c1, r2, c2) => {
    M.unmerge(sh, r1, c1, r2, c2);
    let keep = null;
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const x = M.cell(sh, r, c); if (!x || (x.v == null && x.f == null)) continue;
      if (!keep) keep = { v: x.v, f: x.f }; x.v = null; delete x.f;
    }
    if (keep) { const h = M.ensure(sh, r1, c1); h.v = keep.v; if (keep.f != null) h.f = keep.f; }
    sh.merges.push([r1, c1, r2, c2]);
    const pics = M.photosIn(sh, r1, c1, r2, c2); // a merged cell keeps its first photo
    if (pics.length) { sh.images = sh.images.filter(g => g === pics[0] || !pics.includes(g)); pics[0].r = r1; pics[0].c = c1; }
  };
  // Photos sit in the entry rows; the logo sits in the title rows.
  M.photosIn = (sh, r1, c1, r2, c2) => sh.images.filter(g => g.r >= sh.titleRows && g.r >= r1 && g.r <= r2 && g.c >= c1 && g.c <= c2);
  // What a column was called in the format. Users may rename it (n keeps the first name); its photos, marks and colours still work.
  const nameOf = x => { const t = x && (x.n ?? x.v); return typeof t === 'string' ? t : ''; };
  // The column headed IMAGE, or -1.
  M.imageCol = sh => sh.cols.findIndex((k, c) => sh.rows.slice(0, sh.titleRows).some(r => /^\s*(image|photo)s?\s*$/i.test(nameOf(r.cells[c]))));
  // Photos added here are always centred in their cell and as large as it allows, also after the cell is resized.
  M.fitPhotos = sh => sh.images.forEach(g => {
    if (!g.fit) return;
    const m = M.mergeAt(sh, g.r, g.c) || [g.r, g.c, g.r, g.c], x = M.cell(sh, m[0], m[1]); let w = 0, h = x && x.k === 1 ? -18 : 0; // words at the bottom of the box stay free
    for (let c = m[1]; c <= m[3]; c++) w += M.colPx(sh.cols[c].w);
    for (let r = m[0]; r <= m[2]; r++) h += sh.rows[r].h * 96 / 72;
    const z = Math.min((w - 8) / g.fit[0], (h - 8) / g.fit[1]);
    g.w = Math.max(4, Math.round(g.fit[0] * z)); g.h = Math.max(4, Math.round(g.fit[1] * z)); g.co = Math.max(0, (w - g.w) / 2); g.ro = Math.max(0, (h - g.h) / 2);
  });
  M.unmerge = (sh, r1, c1, r2, c2) => { sh.merges = sh.merges.filter(m => m[0] > r2 || m[2] < r1 || m[1] > c2 || m[3] < c1); };

  // Corrects the original Action Plan sheet: "APPROVED BY" sat in a column that is hidden in Excel, and a stray "e" was left below it.
  M.fixActionPlan = function (book) {
    // Two headings were misspelt in the source files; saved work and opened files may still have them.
    const SPELL = { 'DIVIVSON': 'DIVISION', 'POKA YOKA DESCRIPTION': 'POKA YOKE DESCRIPTION' };
    book.sheets.forEach(s => s.rows.slice(0, 5).forEach(r => r.cells.forEach(c => { if (c && Object.hasOwn(SPELL, c.v)) c.v = SPELL[c.v]; })));
    const sh = book.sheets.find(s => s.name.trim() === 'AS(APR -AUG) - Action Plan'); if (!sh) return book;
    sh.rows.forEach((row, r) => row.cells.forEach((x, c) => {
      if (!x || typeof x.v !== 'string') return;
      if (x.v === 'e' && r > sh.titleRows && row.cells.every((y, i) => i === c || !y || (y.v == null && y.f == null))) x.v = null;
      if (/^APPROVED BY/i.test(x.v || '') && sh.cols[c].hidden) {
        let to = c; while (to < sh.cols.length && sh.cols[to].hidden) to++;
        const y = row.cells[to]; if (to === sh.cols.length || (y && (y.v != null || y.f != null))) return;
        row.cells[to] = { v: x.v, s: x.s }; x.v = null;
      }
    }));
    return book;
  };

  // The fixed format. k = 1: the whole text is fixed.
  // k = 3: a column name. Users may change it (a new year, other months), but its row and column stay part of the format.
  // k = 2: only the label p is fixed and the user fills in what follows it, e.g. "PREPARED BY : ____" or "Updated on: ____".
  // Runs once per sheet, so the heading of a column added later can still be typed.
  M.isSignature = x => !!x && typeof x.v === 'string' && /^\s*(PREPARED|APPROVED)\s+BY/i.test(x.v);
  // Internal audit checklist: the lines above the table that the auditor fills in, and its last column, where "NC" stands out in red.
  const AUDIT = /^\s*(PROCESS\s*:|AUDITOR NAME\s*:|AUDITEE NAME\s*:|SIGN\s*:|REFERENCE DOCUMENTS\s*:|IQA NO\.?(?:\s*:)?|DATE\b(?:\s*:)?)/i;
  const heading = (sh, re) => sh.titleRows ? sh.rows[sh.titleRows - 1].cells.findIndex(x => re.test(nameOf(x))) : -1;
  M.isChecklist = sh => heading(sh, /^\s*Quality System Requirement\s*$/i) >= 0;
  M.verdictCol = sh => heading(sh, /^\s*OK\s*\/\s*NC\s*$/i);
  // Names of the rows of a year table: "Quarter -1" and its first month.
  M.isPeriod = x => !!x && typeof x.v === 'string' && /^\s*(Quarter\s*-\s*\d|JAN'\d*)\s*$/i.test(x.v);
  // Customer names, which users may change: the rows of a trend page with several customers and the headings of the "CUSTOMER PPM" year table.
  M.isCustomer = function (sh, r, c) {
    const ch = sh.chart; if (ch) return !!ch.across && ch.series.length > 2 && c === M.nameCol(ch) && r > ch.cat && r < Math.max(...ch.series.map(s => s.c));
    const t = sh.titleRows === 5 && r === 3 && c > 1 && M.cell(sh, 2, 0); return !!t && /^\s*CUSTOMER PPM/i.test(t.v);
  };
  // Column names: the last of the title rows, or any later row that starts with S.No / SL.NO.
  // With two heading rows, names joined down into the last title row start in the row above it.
  const isHead = (sh, i) => {
    const T = sh.titleRows, a = sh.rows[i].cells[0];
    return i === T - 1 || i === T - 2 && sh.merges.some(m => m[0] === T - 2 && m[2] === T - 1) || !!a && typeof a.v === 'string' && /^sl?\.?\s*no\.?$/i.test(a.v.trim());
  };
  // Column names can be changed by the user, also in work saved while they were still fixed.
  const openNames = sh => sh.rows.forEach((row, r) => {
    const ch = sh.chart; if (ch ? !(ch.across && r === ch.cat) : !isHead(sh, r)) return;
    row.cells.forEach((x, c) => { if (!x || x.k !== 1 || x.f != null || M.isSignature(x) || ch && c > M.nameCol(ch)) return; x.k = 3; if (typeof x.v === 'string') x.n = x.v; });
  });
  M.lockFormat = function (book) {
    if (M.prepareTrend) M.prepareTrend(book);
    book.sheets.forEach(sh => {
      sh.rows.forEach((row, r) => row.cells.forEach((x, c) => { if (x && x.k && M.isCustomer(sh, r, c)) delete x.k; })); // fixed in earlier saved work
      if (sh.locked === 3) return;
      const earlier = sh.locked; // work saved while some of today's fill-in lines were still fixed text
      sh.locked = 3;
      const side = M.sideways && M.sideways(book, sh); // months from left to right: their row, the names in front and the totals belong to the format
      if (side) sh.rows.forEach((row, r) => { if (r >= side.cat) row.cells.forEach((x, c) => { if (!x || x.v == null && x.f == null && (r !== side.cat || c < side.across.from || c > side.across.to)) return; if (r === side.cat) x.k = 3; else if (c <= M.nameCol(side) || /^IF\(COUNT\(.*SUM\(|^SUM\(/.test(x.f || '')) x.k = 1; }); });
      sh.rows.forEach((r, i) => {
        const signed = r.cells.some(M.isSignature); // the legend beside the signatures is fixed too
        const head = isHead(sh, i);
        r.cells.forEach((x, c) => {
          if (x && i >= sh.titleRows && M.isClosing && M.isClosing(x, c) && M.isChartData(book, sh)) x.k = 1;
          if (!x || x.v == null || x.f != null && x.k || side && x.k || M.isCustomer(sh, i, c)) return;
          const label = typeof x.v === 'string' && /^\s*((?:PREPARED|APPROVED)\s+BY\s*:|Updated on:|ABSENTEEISM TRACK FOR THE YEAR\s*-|HOUSE KEEPING LEVELS FOR THE YEAR\s*-|(?:EXPORT PRODUCTS|SALES TURN OVER)\s+FOR(?=\s*(?:\d|$))|CUSTOMER PPM\s*-|JAN'(?=\d*\s*$)|CALIBRATION SCHEDULE FOR\s*:|Customer\s*:|Format No\.?\s*:|Rev No\.?\s*:|Rev Date\s*:)/i.exec(x.v);
          if (earlier) {
            if (!label || x.k === 2) return;
            if (x.k === 1) x.v = label[1]; // a fixed name from the example; users enter their own
            if (/^(Format No\.: F\/MR\/03|Rev No\.: 00|Rev Date: 18\.10\.2017)$/.test(x.v.trim())) x.v = label[1]; // the example's values
          }
          const entry = i < sh.titleRows - 1 && typeof x.v === 'string' && M.isChecklist(sh) && AUDIT.exec(x.v);
          if (entry) { x.k = 2; x.p = entry[1]; } else if (label) { x.k = 2; x.p = label[1]; } else if (head || signed || M.isPeriod(x) && /^\s*Q/i.test(x.v)) x.k = 1; else if (sh.chart) M.lockTrend(sh, x, i, c);
          else if (x === r.cells.find(y => y && y.v != null) && i >= sh.titleRows && /^\s*(AVERAGE|TOTAL)\s*$/i.test(x.v) && M.isChartData && M.isChartData(book, sh)) x.k = 1;
        });
      });
    });
    book.sheets.forEach(openNames);
    return book;
  };
  // Calibration schedule. Under a heading "P" (plan) or "A" (actual) a month is marked by colouring its cell.
  M.MARK = { P: 'FFFFFF00', A: 'FF00B050' };
  M.markOf = (sh, c) => { const x = sh.titleRows && M.cell(sh, sh.titleRows - 1, c), t = nameOf(x).trim(); return M.MARK[t] || ''; };
  // Days left until a due date (a formula ending in "-TODAY()"): red below 5, amber below 10, otherwise green.
  M.DAYS = [[5, 'FFFFC7CE', 'FF9C0006'], [10, 'FFFFEB9C', 'FF9C6500'], [Infinity, 'FFC6EFCE', 'FF006100']];
  M.isDays = x => !!x && x.f != null && /-\s*TODAY\(\)/i.test(x.f);

  M.hasLocked = (sh, r1, c1, r2, c2) => { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) { const x = M.cell(sh, r, c); if (x && x.k) return true; } return false; };

  // Blocks to merge so that each row ('r') or each column ('c') of the area is joined on its own.
  // Locked cells, and merged blocks that reach into other rows/columns, are left alone.
  M.mergeRuns = function (sh, axis, r1, c1, r2, c2) {
    const row = axis === 'r', out = [], [la, lb, ca, cb] = row ? [r1, r2, c1, c2] : [c1, c2, r1, r2];
    for (let line = la; line <= lb; line++) {
      let start = null;
      const end = to => { if (start != null && to > start) out.push(row ? [line, start, line, to] : [start, line, to, line]); start = null; };
      for (let i = ca; i <= cb; i++) {
        const r = row ? line : i, c = row ? i : line, m = M.mergeAt(sh, r, c), x = M.cell(sh, r, c);
        if ((x && x.k) || (m && (row ? m[0] !== m[2] || m[1] < c1 || m[3] > c2 : m[1] !== m[3] || m[0] < r1 || m[2] > r2))) end(i - 1);
        else if (start == null) start = i;
      }
      end(cb);
    }
    return out;
  };

  /* ---------- page layout ---------- */
  M.colPx = w => Math.trunc(w * 7 + 5);
  M.PAPER = { 9: [595.3, 841.9], 8: [841.9, 1190.6] }; // A4, A3 in points
  // Work saved by earlier versions still holds the page breaks that came with the example workbook.
  // They are recognised by their place, counted from the top or from the bottom in case rows were added.
  M.dropExampleBreaks = function (book) {
    [['MOP Format', 20, 45], ['AS(APR -AUG)', 19, 42]].forEach(([name, at, rows]) => {
      const sh = book.sheets.find(s => s.name.trim() === name); if (!sh) return;
      [at, sh.rows.length - rows + at].forEach(i => { if (sh.rows[i]) delete sh.rows[i].br; });
    });
    return book;
  };
  // Page sections made by the breaks, and the print scale at which each section fits one page.
  M.pages = function (sh) {
    const cut = (list, size) => { const o = []; let s = 0, n = 0; list.forEach((x, i) => { n += size(x); if (x.br && i < list.length - 1) { o.push({ from: s, to: i, size: n }); s = i + 1; n = 0; } }); o.push({ from: s, to: list.length - 1, size: n }); return o; };
    const [R, C] = sh.print || [sh.rows.length, sh.cols.length], rs = cut(sh.rows.slice(0, R), r => r.h), cs = cut(sh.cols.slice(0, C), c => c.hidden ? 0 : M.colPx(c.w) * 0.75);
    const head = sh.rows.slice(0, sh.titleRows).reduce((n, r) => n + r.h, 0);
    const side = cs.length > 1 ? sh.cols.slice(0, sh.titleCols).reduce((n, c) => n + (c.hidden ? 0 : M.colPx(c.w) * 0.75), 0) : 0;
    let [pw, ph] = M.PAPER[sh.paper] || M.PAPER[9]; if (sh.landscape) [pw, ph] = [ph, pw];
    const mg = sh.margins, W = pw - (mg.left + mg.right) * 72, H = ph - (mg.top + mg.bottom) * 72;
    const w = Math.max(...cs.map((c, i) => c.size + (i ? side : 0)), 1), h = Math.max(...rs.map((r, i) => r.size + (i ? head : 0)), 1);
    // 4% slack: Excel's printer metrics differ slightly from its screen metrics.
    const fit = Math.floor(Math.min(1, W / w, H / h) * 96);
    // Only the user's breaks start a new page, so a long section is shrunk to fit. 10% is the smallest Excel allows.
    const scale = Math.max(10, fit);
    return { rows: rs, cols: cs, count: rs.length * cs.length, scale, overflow: scale > fit };
  };

  /* ---------- number formats ---------- */
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const bare = f => (f || 'General').split(';')[0].replace(/\[[^\]]*\]|"[^"]*"|_.|\*.|\\/g, '');
  M.isDateFmt = f => f && !/general/i.test(f) && /[dmyhs]/i.test(bare(f));
  M.serial = (y, m, d) => Date.UTC(y, m, d) / 864e5 + 25569;
  function dateText(v, f) {
    const d = new Date(Math.round((v - 25569) * 86400) * 1000), p = n => String(n).padStart(2, '0'), pm = /am\/pm/i.test(f);
    let hour = false;
    return f.replace(/am\/pm|y+|m+|d+|h+|s+/gi, t => {
      const k = t[0].toLowerCase(), n = t.length;
      if (k === 'a') return d.getUTCHours() < 12 ? 'AM' : 'PM';
      if (k === 'y') return n > 2 ? d.getUTCFullYear() : p(d.getUTCFullYear() % 100);
      if (k === 'd') return n > 2 ? ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][d.getUTCDay()] : n > 1 ? p(d.getUTCDate()) : d.getUTCDate();
      if (k === 'h') { hour = true; const h = pm ? d.getUTCHours() % 12 || 12 : d.getUTCHours(); return n > 1 ? p(h) : h; }
      if (k === 's') return p(d.getUTCSeconds());
      if (hour) { hour = false; return p(d.getUTCMinutes()); }
      return n > 2 ? MON[d.getUTCMonth()] : n > 1 ? p(d.getUTCMonth() + 1) : d.getUTCMonth() + 1;
    });
  }
  M.format = function (v, fmt) {
    if (v == null) return '';
    if (v.error) return v.error;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v !== 'number') return String(v);
    const f = bare(fmt);
    if (/general|@/i.test(f) || !f) return String(+v.toPrecision(10));
    if (M.isDateFmt(fmt)) return dateText(v, f);
    const m = /[#0?][#0?,]*(?:\.([#0?]*))?/.exec(f); if (!m) return String(v);
    const pct = f.includes('%'), dec = m[1] || '';
    const n = (pct ? v * 100 : v).toLocaleString('en-US', { useGrouping: m[0].includes(','), minimumFractionDigits: (dec.match(/0/g) || []).length, maximumFractionDigits: dec.length });
    return f.slice(0, m.index) + n + f.slice(m.index + m[0].length);
  };
  // Text typed by the user -> { v } or { f }
  M.parse = function (text, fmt) {
    const t = text.trim();
    if (t === '') return { v: null };
    if (fmt === '@') return { v: text }; // text cells keep codes such as 00 or 2-037 exactly as typed
    if (t[0] === '=' && t.length > 1) return { f: t.slice(1) };
    if (M.isDateFmt(fmt)) {
      let m;
      if (/h/i.test(fmt) && (m = /^(\d{1,2}):(\d{2})$/.exec(t))) return { v: (+m[1] * 60 + +m[2]) / 1440 };
      const yr = y => +y < 100 ? 2000 + +y : +y, mon = s => MON.findIndex(x => x.toLowerCase() === s.slice(0, 3).toLowerCase());
      if ((m = /^([A-Za-z]{3,9})[-\s\/']+(\d{4}|\d{2})$/.exec(t)) && mon(m[1]) >= 0) return { v: M.serial(yr(m[2]), mon(m[1]), 1) };
      if ((m = /^(\d{1,2})[-\s\/]([A-Za-z]{3,9})[-\s\/](\d{4}|\d{2})$/.exec(t)) && mon(m[2]) >= 0) return { v: M.serial(yr(m[3]), mon(m[2]), +m[1]) };
      if ((m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4}|\d{2})$/.exec(t)) && +m[2] <= 12) return { v: M.serial(yr(m[3]), +m[2] - 1, +m[1]) };
      return { v: text };
    }
    const pct = /%$/.test(t), n = t.replace(/%$/, '').trim();
    if (/^[-+]?(\d[\d,]*\.?\d*|\.\d+)$/.test(n) && !/,(?!\d)/.test(n)) {
      const x = +n.replace(/,/g, '');
      // This workbook writes percentages as whole numbers (95, not 0.95) unless the cell has a % format.
      return { v: bare(fmt).includes('%') ? x / 100 : x, pct };
    }
    return { v: text };
  };
  M.editText = function (cell, fmt) {
    if (!cell) return '';
    if (cell.f != null) return '=' + cell.f;
    if (typeof cell.v !== 'number') return cell.v == null ? '' : String(cell.v);
    if (M.isDateFmt(fmt)) return M.format(cell.v, fmt);
    return bare(fmt).includes('%') ? String(+(cell.v * 100).toPrecision(12)) : String(cell.v);
  };
  root.MOP = M;
})(typeof window !== 'undefined' ? window : globalThis);
