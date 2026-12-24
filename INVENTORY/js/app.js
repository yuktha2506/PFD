(function () {
  const KEY = 'rm-inventory-v2';
  const { fmt, empty, blank, noEntries } = Calc;
  const $ = s => document.querySelector(s);
  const clone = o => JSON.parse(JSON.stringify(o));
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
  const today = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };

  // Empty form: nothing is filled in until the user types it
  const times = (k, f) => Array.from({ length: k }, f);
  const plateRow = k => ({ desc: '', size: '', t: null, w: null, l: null, stock: null, availQty: null, bom: times(k, () => null), sheets: null });
  const sectionRow = k => ({ part: '', desc: '', len: null, kgm: null, m: times(k, () => null), round: null, stock: null, extra: null, remark: '', ref: null });
  const model = () => ({ name: '', req: null, produced: null, priority: '' });
  const machine = () => ({ name: '' });
  const line = () => ({ from: '', to: '', purpose: '', qty: null, vehicle: '', transporter: '', trips: null, rate: null, invoice: '', po: '' });
  const memo = () => ({ file: '', unit: '', ref: '', date: '', copy: '', prepared: '', checked: '', approved: '', director: '', lines: [line()] });
  const blankState = () => ({ version: 1, bomv: 3, plate: { file: '', unit: '', date: '', month: '', models: times(4, model), rows: times(10, () => plateRow(4)) },
    section: { file: '', unit: '', month: '', machines: times(4, machine), rows: times(10, () => sectionRow(4)) }, memos: [memo()], memo: 0 });

  // Each sheet, and each memo, has its own unit
  const sheetsOf = s => [s.plate, s.section, ...s.memos];
  // Older entries: up to bomv 1 a plate BOM number meant "kg for one machine"; up to bomv 2 RM Inventory
  // had a Build qty per machine. Both become formulas in the cells, so their results stay the same.
  function upgrade(s) {
    if (s.bomv !== 2 && s.bomv !== 3) s.plate.rows.forEach(r => { r.bom = r.bom.map(v => (typeof v === 'number' ? { k: v } : v)); });
    if (s.bomv !== 3) {
      const q = s.section.machines.map(m => m.qty);
      const serial = q.length > 1 && q.every((v, j) => v === j + 1);   // 1, 2, 3… typed as column numbers, not quantities
      s.section.rows.forEach(r => { r.m = r.m.map((v, j) => (typeof v !== 'number' || serial || blank(q[j]) || q[j] === 1 ? v : { q: q[j], k: v })); });
      s.section.machines.forEach(m => { delete m.qty; });
    }
    sheetsOf(s).forEach(d => { d.file ??= ''; });
    s.bomv = 3; return s;
  }

  const isObj = o => o && typeof o === 'object';
  const valid = s => !!(isObj(s) && isObj(s.plate) && Array.isArray(s.plate.models) && Array.isArray(s.plate.rows) && s.plate.rows.every(r => isObj(r) && Array.isArray(r.bom))
    && isObj(s.section) && Array.isArray(s.section.machines) && Array.isArray(s.section.rows) && s.section.rows.every(r => isObj(r) && Array.isArray(r.m))
    && Array.isArray(s.memos) && s.memos.length && s.memos.every(m => isObj(m) && Array.isArray(m.lines)) && s.memos[s.memo]);
  function load() { try { const s = JSON.parse(localStorage.getItem(KEY)); if (valid(s)) { if (noEntries(s.plate)) s.plate = { ...blankState().plate, unit: s.plate.unit, file: s.plate.file }; return relink(upgrade(s)); } } catch (e) { /* fall through to an empty form */ } return blankState(); }

  /* ---------- saved sheets: finished copies, kept apart from the drafts being typed ---------- */
  const SAVED = 'rm-inventory-saved';
  // Each sheet, and each trip memo, is stored as a file of its own: { id, at, type, bomv, data }
  const TYPES = { plate: 'RM Plate Plan', section: 'RM Inventory', memo: 'Trip Memo' };
  const strip = d => { const c = clone(d); delete c.savedId; return c; };
  const stateWith = (type, d, bomv) => ({ ...blankState(), bomv, ...(type === 'memo' ? { memos: [d] } : { [type]: d }) });
  const stateOf = r => stateWith(r.type, clone(r.data), r.bomv);
  // Read one stored entry. Earlier versions stored all three sheets as one entry; that becomes one file per filled sheet
  function readRec(r) {
    try {
      if (typeof r.id !== 'string' || !isObj(r.data) || (r.type && !TYPES[r.type])) return [];
      const s = r.type ? stateWith(r.type, clone(r.data), r.bomv) : { ...clone(r.data), memo: 0 }; if (!valid(s)) return [];
      upgrade(s);
      const file = (id, type, d) => ({ id, at: +r.at || 0, type, bomv: 3, data: strip(d) });
      if (r.type) return [file(r.id, r.type, r.type === 'memo' ? s.memos[0] : s[r.type])];
      return [file(r.id + '-plate', 'plate', s.plate), file(r.id + '-section', 'section', s.section), ...s.memos.map((m, i) => file(`${r.id}-memo-${i}`, 'memo', m))].filter(x => !noEntries(x.data));
    } catch (e) { return []; }
  }
  // A draft opened from such a three-sheet entry is linked to the separate files instead
  function relink(s) {
    const id = s.savedId; delete s.savedId; if (!id) return s;
    s.plate.savedId = id + '-plate'; s.section.savedId = id + '-section';
    const mine = saved.filter(r => r.type === 'memo' && r.id.startsWith(id + '-memo-'));
    s.memos.forEach(m => { const i = mine.findIndex(r => m.ref && r.data.ref === m.ref); if (i >= 0) m.savedId = mine.splice(i, 1)[0].id; });
    return s;
  }
  function loadSaved() { try { const a = JSON.parse(localStorage.getItem(SAVED)); return Array.isArray(a) ? a.flatMap(readRec) : []; } catch (e) { return []; } }
  function storeSaved(list) {
    try { localStorage.setItem(SAVED, JSON.stringify(list)); saved = list; return true; }
    catch (e) { alert('The browser has no space left, so this was not saved. Use More > Save backup file, then delete some old saved sheets.'); return false; }
  }

  let saved = loadSaved(), state = load(), viewing = null, kind = '',
    tab = ['plate', 'section', 'memo', 'saved'].includes(location.hash.slice(1)) ? location.hash.slice(1) : 'plate';

  function status(t, err) { $('#save').textContent = t; $('#save').classList.toggle('err', !!err); }
  function persist() {
    try { localStorage.setItem(KEY, JSON.stringify(state)); nameBox(); status('Draft kept automatically ' + new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })); }
    catch (e) { status('NOT SAVED – use More > Save backup file', true); }
  }

  /* ---------- building blocks ---------- */
  const at = path => path.split('.').reduce((o, k) => o[k], state);
  function setAt(path, v) { const k = path.split('.'), last = k.pop(); k.reduce((o, x) => o[x], state)[last] = v; }
  const text = (path, label, extra = '') => `<input data-p="${path}" value="${esc(at(path))}" aria-label="${esc(label)}" ${extra}>`;
  const numb = (path, label, ph) => `<input class="n" inputmode="decimal" autocomplete="off" data-n data-p="${path}" value="${esc(at(path))}" aria-label="${esc(label)}"${ph ? ` data-ph="${ph}"` : ''}>`;
  const unitField = sheet => `<label>Unit<select id="unit" data-p="${sheet}.unit"><option value="">Select unit</option>${Calc.UNITS.map(x => `<option${at(sheet + '.unit') === x ? ' selected' : ''}>${x}</option>`).join('')}</select></label>`;
  const tdT = (p, l, c = '') => `<td class="i ${c}">${text(p, l)}</td>`;
  const tdN = (p, l, ph) => `<td class="i">${numb(p, l, ph)}</td>`;
  const tdC = key => `<td class="c" data-c="${key}"></td>`;
  const del = (path, what) => `<button class="x" data-del="${path}" title="Remove ${esc(what)}" aria-label="Remove ${esc(what)}">×</button>`;
  const th = (t, c = '', x = '') => `<th class="${c}" ${x}>${t}</th>`;

  /* ---------- screens ---------- */
  const views = {
    plate: {
      fields: () => `${unitField('plate')}<label>Date${text('plate.date', 'Date', 'type="date"')}</label><label>Plan month${text('plate.month', 'Plan month', 'size="10"')}</label>`,
      html() {
        const p = state.plate, B = p.models.map((_, j) => j);
        return `<div class="totals"><div><b data-c="total"></b>Total requirement, kg</div><div><b data-c="weight"></b>To purchase after round-off, kg</div></div>
        <div class="wrap"><table><thead>
        <tr>${th('', 's0')}${th('Inventory stock board', 's1')}${th(esc(p.month) + ' plan', '', 'colspan="7" id="planHead"')}${th('BOM', '', `colspan="${B.length || 1}"`)}${th('Requirement', '', 'colspan="2"')}${th('Purchase', '', 'colspan="3"')}${th('')}</tr>
        <tr>${th('S.No', 's0')}${th('Description', 's1 desc')}${['Req sheet size', 'TK', 'W', 'L', 'Sheet wt', 'Available stock (kg)', 'Available sheet qty'].map(t => th(t)).join('')}
        ${B.map(j => th(text(`plate.models.${j}.name`, 'Machine name', `placeholder="Machine ${j + 1}"`))).join('') || th('–')}${['Sum of total (kg)', 'Sum of sheet qty', 'Balance req (kg)', 'Balance req sheet qty', 'Round off wt (kg)', ''].map(t => th(t)).join('')}</tr></thead><tbody>
        ${p.rows.map((r, i) => { const q = `plate.rows.${i}`; return `<tr><td class="s0">${i + 1}</td>${tdT(q + '.desc', `Description row ${i + 1}`, 's1')}<td class="i"><input data-size="${i}" value="${esc(blank(r.size) ? Calc.joinSize(r) : r.size)}" aria-label="Required sheet size" placeholder="T*W*L" style="min-width:125px"></td>
          ${tdN(q + '.t', 'Thickness')}${tdN(q + '.w', 'Width')}${tdN(q + '.l', 'Length')}${tdC(`${i}.wt`)}${tdN(q + '.stock', 'Available stock kg')}${tdN(q + '.availQty', 'Available sheet quantity')}
          ${B.map(j => `<td class="i"><input class="n" autocomplete="off" data-bom="${i}.${j}" aria-label="${esc('BOM ' + p.models[j].name)}"></td>`).join('') || '<td></td>'}${['total', 'sheetQty', 'bal'].map(x => tdC(`${i}.${x}`)).join('')}${tdN(q + '.sheets', 'Balance sheet quantity', `${i}.auto`)}${tdC(`${i}.weight`)}<td>${del(q, 'row ' + (i + 1))}</td></tr>`; }).join('')}
        </tbody><tfoot><tr><td class="s0"></td><td class="s1">Total wt in kgs</td><td colspan="7"></td>${B.map(j => `<td class="c" data-c="bom.${j}"></td>`).join('') || '<td></td>'}<td class="c" data-c="total"></td><td colspan="3"></td><td class="c" data-c="weight"></td><td></td></tr></tfoot></table></div>
        <div class="under"><button data-add="plate.rows">Add plate</button></div>
        <h2>Summary – machines to build</h2>
        <div class="wrap short"><table><thead><tr>${['Machine', 'Req', 'Produced', 'Balance req', 'Priority', ''].map(t => th(t)).join('')}</tr></thead><tbody>
        ${p.models.map((m, j) => { const q = `plate.models.${j}`; return `<tr>${`<td class="i">${text(q + '.name', 'Machine name', `placeholder="Machine ${j + 1}"`)}</td>`}${tdN(q + '.req', 'Required')}${tdN(q + '.produced', 'Produced')}${tdC('balance.' + j)}${tdT(q + '.priority', 'Priority')}<td>${del(q, 'machine ' + m.name)}</td></tr>`; }).join('')}
        </tbody></table></div><div class="under"><button data-add="plate.models">Add machine</button></div>`;
      },
      calc() {
        const k = Calc.plate(state.plate), o = { total: fmt(k.total), weight: fmt(k.weight, 1) };
        k.bom.forEach((v, j) => o['bom.' + j] = fmt(v)); k.balance.forEach((v, j) => { if (!empty(state.plate.models[j])) o['balance.' + j] = fmt(v); });
        k.rows.forEach((r, i) => { const d = { wt: 1, total: 0, sheetQty: 1, bal: 0, auto: 1, weight: 1 };
          if (empty(state.plate.rows[i])) return; for (const x in d) o[`${i}.${x}`] = fmt(r[x], d[x]);
          if (!r.total) o[`${i}.total`] = ''; });   // the sample hides zeros here
        return { o, warn: {} };
      }
    },
    section: {
      fields: () => `${unitField('section')}<label>Month${text('section.month', 'Month', 'size="10"')}</label>`,
      html() {
        const s = state.section, B = s.machines.map((_, j) => j);
        return `<div class="totals"><div><b data-c="kgs"></b>Required, kg</div><div><b data-c="weight"></b>Round off weight, kg</div><div><b data-c="stock"></b>Stock, kg</div><div><b data-c="bal"></b>Balance to purchase, kg</div></div>
        <div class="wrap"><table><thead>
        <tr>${th('S.No', 's0')}${th('Part no', 's1 part')}${th('Description', 's2 desc')}${['Std length', 'Kg/mtr'].map(t => th(t)).join('')}${B.map(j => th(text(`section.machines.${j}.name`, 'Machine name', `placeholder="Machine ${j + 1}"`) + del(`section.machines.${j}`, 'machine ' + s.machines[j].name))).join('')}
        ${['Total mtrs', 'Required kgs', 'Round off mtr', 'Round off weight', 'Stock (kg)', 'Balance (kg)', 'Extra (kg)', 'Balance + extra', 'Remark', 'Ref', ''].map(t => th(t)).join('')}</tr></thead><tbody>
        ${s.rows.map((r, i) => { const q = `section.rows.${i}`; return `<tr><td class="s0">${i + 1}</td>${tdT(q + '.part', 'Part number', 's1 part')}${tdT(q + '.desc', `Description row ${i + 1}`, 's2')}${tdN(q + '.len', 'Standard length')}${tdN(q + '.kgm', 'Kg per metre')}
          ${B.map(j => `<td class="i"><input class="n" autocomplete="off" data-mtr="${i}.${j}" aria-label="${esc('Metres ' + s.machines[j].name)}"></td>`).join('')}${tdC(`${i}.mtrs`)}${tdC(`${i}.kgs`)}${tdN(q + '.round', 'Round off metres')}${tdC(`${i}.weight`)}${tdN(q + '.stock', 'Stock kg')}${tdC(`${i}.bal`)}${tdN(q + '.extra', 'Extra kg')}${tdC(`${i}.final`)}
          <td class="i" style="min-width:140px">${text(q + '.remark', 'Remark')}</td>${tdN(q + '.ref', 'Ref')}<td>${del(q, 'row ' + (i + 1))}</td></tr>`; }).join('')}
        </tbody><tfoot><tr><td class="s0"></td><td class="s1" colspan="2">Total</td><td colspan="2"></td>${B.map(j => `<td class="c" data-c="m.${j}"></td>`).join('')}${['mtrs', 'kgs', 'round', 'weight', 'stock', 'bal'].map(x => `<td class="c" data-c="${x}"></td>`).join('')}<td></td><td class="c" data-c="final"></td><td colspan="3"></td></tr></tfoot></table></div>
        <div class="under"><button data-add="section.rows">Add item</button><button data-add="section.machines">Add machine</button></div>`;
      },
      calc() {
        const k = Calc.section(state.section), o = {}, warn = {};
        ['mtrs', 'kgs', 'round', 'weight', 'stock', 'bal', 'final'].forEach(x => o[x] = fmt(k[x], 1)); k.m.forEach((v, j) => o['m.' + j] = fmt(v, 2));
        k.rows.forEach((r, i) => { if (empty(state.section.rows[i])) return; ['mtrs', 'kgs', 'weight', 'bal', 'final'].forEach(x => o[`${i}.${x}`] = fmt(r[x], 2)); warn[`section.rows.${i}.round`] = r.short; });
        return { o, warn };
      }
    },
    memo: {
      fields() {
        const q = `memos.${state.memo}`;
        const ic = n => `<svg class="ic" aria-hidden="true"><use href="#i-${n}"/></svg>`;
        return `${unitField(q)}<label>Ref. No<span class="pre"><span id="prefix">${Calc.refPrefix(at(q).unit)}</span>${text(q + '.ref', 'Reference number', 'size="17"')}</span></label><label>Date${text(q + '.date', 'Date', 'type="date"')}</label><label>Copy marked${text(q + '.copy', 'Copy marking', 'size="16" placeholder="e.g. Original"')}</label>
          <div class="memos"><label>Open memos<select id="pick">${state.memos.map((m, i) => `<option value="${i}"${i === state.memo ? ' selected' : ''}>${esc(m.ref || '(no ref)')} · ${esc(Calc.date(m.date))}</option>`).join('')}</select></label>
          <button data-act="memo-new" aria-label="New memo">${ic('new')}New</button><button data-act="memo-copy" aria-label="Copy this memo">${ic('copy')}Copy</button><button class="danger" data-act="memo-del" aria-label="Delete memo">${ic('bin')}Delete</button></div>`;
      },
      html() {
        const q = `memos.${state.memo}`, m = state.memos[state.memo], nums = ['qty', 'trips', 'rate'];
        return `<div class="wrap short"><table><thead><tr>${th('#', 's0')}${Exporter.MEMO.map(c => th(c[1], '', `style="min-width:${c[2] * 6 + 20}px"`)).join('')}${th('')}</tr></thead><tbody>
        ${m.lines.map((l, i) => `<tr><td class="s0">${i + 1}</td>${Exporter.MEMO.map(c => (nums.includes(c[0]) ? tdN : tdT)(`${q}.lines.${i}.${c[0]}`, c[1])).join('')}<td>${del(`${q}.lines.${i}`, 'trip ' + (i + 1))}</td></tr>`).join('')}
        </tbody></table></div><div class="under"><button data-add="${q}.lines">Add trip</button></div>
        <div class="sign">${Exporter.SIGN.map(([t, f]) => `<label>${t.replace(':', '')}${text(`${q}.${f}`, t)}</label>`).join('')}</div>`;
      },
      calc: () => ({ o: {}, warn: {} })
    }
  };

  views.saved = {
    fields: () => (saved.length ? `<label>Sheet<select id="kind"><option value="">All</option>${Object.entries(TYPES).map(([k, t]) => `<option value="${k}"${k === kind ? ' selected' : ''}>${t}</option>`).join('')}</select></label><label>Find<input id="find" type="search" placeholder="File name, unit, month…" size="24"></label>` : ''),
    html() {
      if (!saved.length) return '<p class="none">Nothing saved yet.</p>';
      const btn = (act, t, r, c = '') => `<button class="${c}" data-act="${act}" data-id="${esc(r.id)}" aria-label="${esc(t + ' ' + nameOf(r))}">${t}</button>`;
      // One list per sheet, newest first
      const list = type => [...saved].filter(r => r.type === type).sort((a, b) => b.at - a.at);
      const table = (type, a) => `<div class="wrap saved"><table><thead><tr>${['File name', 'Unit', type === 'memo' ? 'Ref. No' : 'Month', 'Last saved', 'Options'].map(t => th(t)).join('')}</tr></thead><tbody>
        ${a.map(r => `<tr data-row="${type}"><td><input data-name="${esc(r.id)}" value="${esc(nameOf(r))}" maxlength="100" autocomplete="off" spellcheck="false" aria-label="File name"></td><td>${esc(r.data.unit || '–')}</td><td>${esc((type === 'memo' ? r.data.ref : r.data.month) || '–')}</td>
          <td>${esc(new Date(r.at).toLocaleString('en-IN', { dateStyle: 'medium', timeStyle: 'short' }))}</td>
          <td class="act">${btn('s-view', 'View', r)}${btn('s-edit', 'Edit', r)}${btn('s-xlsx', 'Download Excel', r)}${btn('s-html', 'Download HTML', r)}${btn('s-del', 'Delete', r, 'danger')}</td></tr>`).join('')}
        </tbody></table></div>`;
      return Object.entries(TYPES).map(([type, t]) => { const a = list(type); return `<section class="kind" data-kind="${type}"><h2>${t}<span>${a.length}</span></h2>${a.length ? table(type, a) : '<p class="hint">Nothing saved yet.</p>'}</section>`; }).join('')
        + '<p class="hint" id="nomatch" hidden>Nothing saved matches.</p>';
    },
    calc: () => ({ o: {}, warn: {} })
  };
  function filterRows() {
    if (!$('#find')) return;
    const q = $('#find').value.toLowerCase().split(/\s+/).filter(Boolean); let hits = 0;
    document.querySelectorAll('[data-kind]').forEach(g => {
      let n = 0; const off = !!kind && g.dataset.kind !== kind;
      g.querySelectorAll('[data-row]').forEach(tr => {
        const t = [TYPES[g.dataset.kind], tr.querySelector('input').value, ...[...tr.cells].slice(1, 4).map(c => c.textContent)].join(' ').toLowerCase();
        tr.hidden = off || !q.every(w => t.includes(w)); n += !tr.hidden;
      });
      g.hidden = off || (q.length > 0 && !n); hits += n;     // while searching, only groups with a match stay
    });
    $('#nomatch').hidden = hits > 0 || !q.length;
  }
  const nameOf = r => Exporter.fileName(stateOf(r), r.type);
  const rec = b => saved.find(r => r.id === b.dataset.id);
  // The sheet on screen, and the saved file it came from
  const sheet = () => (tab === 'memo' ? state.memos[state.memo] : state[tab]);
  const linked = d => saved.find(r => r.id === d.savedId);
  const unsaved = d => { const r = linked(d); return !noEntries(d) && !(r && JSON.stringify(r.data) === JSON.stringify(strip(d))); };
  // Two saved files never get the same name: the second becomes "name (2)"
  function freeName(type, d, id) {
    const used = new Set(saved.filter(r => r.id !== id).map(r => nameOf(r).toLowerCase())), base = Exporter.fileName(stateWith(type, d, 3), type);
    if (!used.has(base.toLowerCase())) return d.file.trim() ? base : '';
    let k = 2; while (used.has(`${base} (${k})`.toLowerCase())) k++;
    return `${base} (${k})`;
  }
  function saveSheet(asNew) {
    const d = sheet();
    if (noEntries(d)) return alert(`${TYPES[tab]} is empty. Enter the details first, then save.`);
    saved = loadSaved();                                     // another browser tab may have added some
    const old = asNew ? null : linked(d), id = old ? old.id : Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    const data = strip(d); data.file = freeName(tab, data, id);
    const r = { id, at: Date.now(), type: tab, bomv: 3, data };
    if (!storeSaved(old ? saved.map(x => (x.id === id ? r : x)) : [...saved, r])) return;
    d.savedId = id; d.file = data.file; persist(); buttons(); status('Saved: ' + nameOf(r));
  }
  function rename(el) {
    saved = loadSaved(); const r = saved.find(x => x.id === el.dataset.name); if (!r) return render(true);
    const was = r.data.file; r.data.file = el.value; r.data.file = freeName(r.type, r.data, r.id);
    if (!storeSaved(saved)) return;
    sheetsOf(state).forEach(d => { if (d.savedId === r.id && d.file === was) d.file = r.data.file; });
    persist(); el.value = nameOf(r); status('Renamed: ' + nameOf(r));
  }
  function startNew() {
    if (unsaved(sheet()) && !confirm(`${TYPES[tab]} has entries that are not saved. Clear it and start new?`)) return;
    state[tab] = blankState()[tab]; persist(); render();
  }
  function editSaved(r) {
    const d = { ...clone(r.data), savedId: r.id };
    let i = r.type === 'memo' ? state.memos.findIndex(m => m.savedId === r.id) : -1;
    if (r.type === 'memo' && i < 0) { i = state.memos.findIndex(noEntries); if (i < 0) i = state.memos.length; }   // use a blank memo, else add one
    const now = r.type === 'memo' ? state.memos[i] : state[r.type];
    if (now && unsaved(now) && !confirm(`${TYPES[r.type]} has entries that are not saved. Replace them with “${nameOf(r)}”?`)) return;
    if (r.type === 'memo') { state.memos[i] = d; state.memo = i; } else state[r.type] = d;
    $('#viewer').close(); persist(); go(r.type);
  }
  function go(t) { tab = t; history.replaceState(null, '', '#' + t); render(); }
  function nameBox() {
    if (tab === 'saved') return; const el = $('#fname'), d = sheet();
    if (el.value !== d.file) el.value = d.file;
    el.placeholder = Exporter.autoName(state, tab);          // used when no name is typed
  }
  function buttons() {
    document.body.dataset.tab = tab; if (tab === 'saved') return;
    const on = !!linked(sheet()); nameBox();
    $('#saveBtn span').textContent = on ? 'Save changes' : 'Save'; $('#saveNew').hidden = !on;
  }

  // BOM cells show the result; the formula appears while the cell is being edited, as in Excel
  const bomAt = el => { const [i, j] = el.dataset.bom.split('.').map(Number); return { i, j, v: state.plate.rows[i].bom[j], req: state.plate.models[j].req }; };
  const bomEdit = el => { const { j, v } = bomAt(el); return isObj(v) ? `=${v.k}*V${j + 6}` : v ?? ''; };
  const bomShow = el => { const { v, req } = bomAt(el), x = +Calc.bomKg(v, req).toFixed(2); return x ? x.toLocaleString('en-IN') : ''; };
  function parseBom(t, j) {
    const m = /^=\s*(?:([\d.]+)\s*\*\s*\$?(?:V\$?(\d+)|REQ)|\$?(?:V\$?(\d+)|REQ)\s*\*\s*([\d.]+))\s*$/i.exec(t.trim());
    if (!m) return parse(t);
    const k = Number(m[1] || m[4]), row = m[2] || m[3];
    return isFinite(k) && (!row || +row === j + 6) ? { k } : NaN;
  }

  const mtrAt = el => { const [i, j] = el.dataset.mtr.split('.').map(Number); return { i, j, v: state.section.rows[i].m[j] }; };
  function parseMtr(t) {
    const m = /^=\s*([\d.]+)\s*\*\s*([\d.]+)\s*$/.exec(t.trim());
    if (!m) return parse(t);
    const q = Number(m[1]), k = Number(m[2]);
    return isFinite(q) && isFinite(k) ? { q, k } : NaN;
  }
  // The two kinds of cell that accept a number or a formula
  const isCell = el => !!el.dataset && ('bom' in el.dataset || 'mtr' in el.dataset);
  const cellEdit = el => { if (el.dataset.bom) return bomEdit(el); const { v } = mtrAt(el); return isObj(v) ? `=${v.q}*${v.k}` : v ?? ''; };
  const cellShow = el => { if (el.dataset.bom) return bomShow(el); const { v } = mtrAt(el); return blank(v) ? '' : Calc.metres(v).toLocaleString('en-IN', { maximumFractionDigits: 4 }); };
  function cellType(el) {
    const { i, j } = el.dataset.bom ? bomAt(el) : mtrAt(el), v = el.dataset.bom ? parseBom(el.value, j) : parseMtr(el.value), bad = Number.isNaN(v);
    el.classList.toggle('bad', bad); (el.dataset.bom ? state.plate.rows[i].bom : state.section.rows[i].m)[j] = bad ? null : v;
    recalc(); persist();
  }

  function recalc() {
    document.querySelectorAll('[data-bom],[data-mtr]').forEach(el => { if (el !== document.activeElement && !el.classList.contains('bad')) el.value = cellShow(el); });
    const { o, warn } = views[tab].calc();
    document.querySelectorAll('[data-c]').forEach(e => { const v = o[e.dataset.c] ?? ''; e.textContent = v; e.classList.toggle('neg', /^-/.test(v)); });
    document.querySelectorAll('[data-ph]').forEach(e => e.placeholder = o[e.dataset.ph] ?? '');
    for (const p in warn) document.querySelector(`[data-p="${p}"]`)?.classList.toggle('warn', warn[p]);
  }
  function render(keep) {
    const w = $('.wrap'), pos = keep && w ? [w.scrollLeft, w.scrollTop, $('#main').scrollTop] : null;
    document.querySelectorAll('[data-tab]').forEach(b => b.setAttribute('aria-selected', b.dataset.tab === tab));
    $('#fields').innerHTML = views[tab].fields(); $('#main').innerHTML = views[tab].html(); document.querySelectorAll('[data-size]').forEach(sizeBad); recalc(); buttons(); if (tab === 'saved') filterRows();
    if (pos) { $('.wrap').scrollLeft = pos[0]; $('.wrap').scrollTop = pos[1]; $('#main').scrollTop = pos[2]; }
  }

  /* ---------- editing ---------- */
  function parse(s) { const t = s.replace(/,/g, '').trim(); if (!t) return null; const v = Number(t); return isFinite(v) && v >= 0 ? v : NaN; }
  // Typing the size fills TK, W and L; each of those can then be typed over
  const sizeBad = el => { const bad = !!el.value.trim() && !Calc.parseSize(el.value); el.classList.toggle('bad', bad); el.title = bad ? 'Type thickness*width*length, for example 6*2000*6300. TK, W and L are not changed until then.' : ''; };
  function typeSize(el) {
    const i = +el.dataset.size, r = state.plate.rows[i], d = Calc.parseSize(el.value);
    r.size = el.value.trim();
    if (d) ['t', 'w', 'l'].forEach((k, j) => { r[k] = d[j]; const x = document.querySelector(`[data-p="plate.rows.${i}.${k}"]`); x.value = d[j]; x.classList.remove('bad'); });
    sizeBad(el); recalc(); persist();
  }
  function dimsChanged(p) {
    const m = /^plate\.rows\.(\d+)\.[twl]$/.exec(p); if (!m) return;
    const r = state.plate.rows[m[1]], el = document.querySelector(`[data-size="${m[1]}"]`);
    if (blank(r.size)) { el.value = Calc.joinSize(r); sizeBad(el); }     // a typed size stays as typed, like the sample
  }
  document.addEventListener('input', e => {
    if (e.target.id === 'fname') { sheet().file = e.target.value; return persist(); }
    if (e.target.id === 'find') return filterRows();
    if (isCell(e.target)) return cellType(e.target);
    if (e.target.dataset.size) return typeSize(e.target);
    const p = e.target.dataset.p; if (!p) return;
    let v = e.target.value;
    if ('n' in e.target.dataset) { v = parse(v); const bad = Number.isNaN(v); e.target.classList.toggle('bad', bad); e.target.title = bad ? 'Enter a number (0 or more). This cell is counted as blank.' : ''; if (bad) v = null; }
    setAt(p, v); dimsChanged(p); recalc(); persist();
    // A machine name is shown both above its BOM column and in the summary
    if (/^plate\.models\.\d+\.name$/.test(p)) document.querySelectorAll(`[data-p="${p}"]`).forEach(x => { if (x !== e.target) x.value = v; });
  });
  document.addEventListener('focusin', e => { const el = e.target; if (isCell(el) && !el.classList.contains('bad')) { el.value = cellEdit(el); el.select(); } });
  document.addEventListener('focusout', e => { const el = e.target; if (isCell(el) && el.isConnected && !el.classList.contains('bad')) el.value = cellShow(el); });
  document.addEventListener('change', e => {
    if (e.target.dataset.size && !e.target.value.trim()) e.target.value = Calc.joinSize(state.plate.rows[e.target.dataset.size]);   // left empty: show the size from TK, W, L
    if (e.target.id === 'kind') { kind = e.target.value; return filterRows(); }
    if (e.target.dataset.name) return rename(e.target);
    if (e.target.id === 'pick') { state.memo = +e.target.value; persist(); render(); }
    else if (/^memos\.\d+\.(ref|date)$/.test(e.target.dataset.p || '')) $('#pick').options[state.memo].textContent = `${state.memos[state.memo].ref || '(no ref)'} · ${Calc.date(state.memos[state.memo].date)}`;
    else if (e.target.id === 'unit' && tab === 'memo') $('#prefix').textContent = Calc.refPrefix(e.target.value);
    else if (e.target.dataset.p === 'plate.month') $('#planHead').textContent = state.plate.month + ' plan';
  });
  // Enter / arrow keys move up and down a column, as in Excel
  document.addEventListener('keydown', e => {
    const td = e.target.closest?.('td.i'); if (!td || !['Enter', 'ArrowDown', 'ArrowUp'].includes(e.key)) return;
    const row = td.parentElement, next = e.key === 'ArrowUp' || (e.key === 'Enter' && e.shiftKey) ? row.previousElementSibling : row.nextElementSibling;
    e.preventDefault(); const i = next?.children[td.cellIndex]?.querySelector('input'); if (i) { i.focus(); i.select(); }
  });

  function add(path) {
    const p = state.plate, s = state.section;
    if (path === 'plate.rows') p.rows.push(plateRow(p.models.length));
    else if (path === 'plate.models') { p.models.push(model()); p.rows.forEach(r => r.bom.push(null)); }
    else if (path === 'section.rows') s.rows.push(sectionRow(s.machines.length));
    else if (path === 'section.machines') { s.machines.push(machine()); s.rows.forEach(r => r.m.push(null)); }
    else at(path).push(line());
    persist(); render(true);
    const last = path === 'plate.rows' || path === 'section.rows' ? `${path}.${at(path).length - 1}.desc` : `${path}.${at(path).length - 1}.${path.endsWith('lines') ? 'from' : 'name'}`;
    const el = document.querySelector(`[data-p="${last}"]`); el.scrollIntoView({ block: 'center' }); el.focus(); el.select();
  }
  function remove(path, what) {
    if (!confirm(`${what}? Its entries will be deleted.`)) return;
    const k = path.split('.'), i = +k.pop(), list = k.join('.');
    at(list).splice(i, 1);
    if (list === 'plate.models') state.plate.rows.forEach(r => r.bom.splice(i, 1));
    if (list === 'section.machines') state.section.rows.forEach(r => r.m.splice(i, 1));
    persist(); render(true);
  }
  // CANTER-26-27-067 -> CANTER-26-27-068, one past the highest open or saved number with the same prefix
  function nextRef() {
    const m = /^(.*?)(\d+)$/.exec(state.memos[state.memo].ref || ''); if (!m) return '';
    const top = Math.max(...[...state.memos, ...saved.filter(r => r.type === 'memo').map(r => r.data)].map(x => { const y = /^(.*?)(\d+)$/.exec(x.ref || ''); return y && y[1] === m[1] ? +y[2] : 0; }));
    return m[1] + String(top + 1).padStart(m[2].length, '0');
  }
  function newMemo(copy) {
    const base = copy ? clone(state.memos[state.memo]) : memo(); delete base.savedId;
    state.memos.push({ ...base, file: '', ref: nextRef(), date: '' }); state.memo = state.memos.length - 1; persist(); render();
  }

  const themeLabel = () => { $('#theme').textContent = document.documentElement.dataset.theme === 'dark' ? 'Light theme' : 'Dark theme'; };
  const actions = {
    save: () => saveSheet(false), 'save-new': () => saveSheet(true), 'new-set': startNew,
    's-view'(b) { const r = viewing = rec(b); $('#viewTitle').textContent = nameOf(r); $('#viewFrame').srcdoc = Exporter.html(stateOf(r), r.type); $('#viewer').showModal(); },
    's-edit': b => editSaved(rec(b)), 'view-edit': () => editSaved(viewing), 'view-close': () => $('#viewer').close(),
    's-xlsx': b => Exporter.xlsx(stateOf(rec(b)), rec(b).type),
    's-html': b => Exporter.saveHtml(stateOf(rec(b)), rec(b).type),
    's-del'(b) { const r = rec(b); if (confirm(`Delete “${nameOf(r)}” from Saved Sheets? This cannot be undone.`) && storeSaved(loadSaved().filter(x => x.id !== r.id))) render(); },
    theme() {
      const t = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
      document.documentElement.dataset.theme = t; themeLabel();
      try { localStorage.setItem('rm-inventory-theme', t); } catch (e) { /* applies until the page is closed */ }
    },
    pdf: () => Exporter.pdf(state, tab), xlsx: () => Exporter.xlsx(state, tab),
    backup: () => Exporter.save(new Blob([JSON.stringify({ ...state, saved }, null, 1)], { type: 'application/json' }), `RM_INVENTORY_backup_${today()}.json`),
    restore: () => $('#file').click(),
    clear() { if (confirm('Clear every entry on the three entry tabs, including all open memos? Saved Sheets are kept.')) { state = blankState(); persist(); render(); } },
    sample() { if (confirm('Replace the entries on the three entry tabs, including all open memos, with the data from the original Excel sheet? Saved Sheets are kept.')) { state = upgrade(clone(SEED)); persist(); render(); } },
    'memo-new': () => newMemo(false), 'memo-copy': () => newMemo(true),
    'memo-del'() {
      if (!confirm(`Delete memo ${state.memos[state.memo].ref || '(no ref)'}?`)) return;
      if (state.memos.length === 1) newMemo(false), state.memos.shift(); else state.memos.splice(state.memo, 1);
      state.memo = state.memos.length - 1; persist(); render();
    }
  };
  document.addEventListener('click', async e => {
    const b = e.target.closest('button'), menu = $('.menu');
    if (!e.target.closest('.menu') || b) menu.open = false;
    if (!b) return;
    if (b.dataset.tab) go(b.dataset.tab);
    else if (b.dataset.add) add(b.dataset.add);
    else if (b.dataset.del) remove(b.dataset.del, b.title);
    else if (b.dataset.act) {
      b.disabled = true;
      try { await actions[b.dataset.act](b); } catch (err) { console.error(err); alert('That did not work: ' + err.message); }
      b.disabled = false;
    }
  });
  $('#file').addEventListener('change', async e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    let s; try { s = JSON.parse(await f.text()); } catch (err) { /* reported below */ }
    if (!valid(s)) return alert('This is not a backup file from this website.');
    const list = Array.isArray(s.saved) ? s.saved.flatMap(readRec) : null; delete s.saved;    // older backups have no saved sheets
    if (!confirm(list ? `Replace all entries and Saved Sheets with this backup (${list.length} saved)?` : 'Replace all entries with this backup? Saved Sheets are kept.')) return;
    if (list && !storeSaved(list)) return;
    state = relink(upgrade(s)); persist(); render();
  });
  // Keep two open tabs in step so one does not overwrite the other
  window.addEventListener('storage', e => { if (e.key === KEY && e.newValue) { state = load(); render(true); }
    if (e.key === SAVED) { saved = loadSaved(); if (tab === 'saved') render(true); else buttons(); } });

  themeLabel(); render(); status('Drafts are kept automatically');
})();
