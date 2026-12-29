(function (root) {
  "use strict";

  const T = root.TEMPLATE;

  const DEFAULTS = {
    doc: null, // the website's data, see "document" below
    steps: [], // without doc: blank workbook with this many steps [{pfmeaRows}]
    pfdMainHeight: 110,
    pfdMoveHeight: 32,
    pfmeaRowHeight: 48,
    cpRowHeight: 30,
    inputColor: "none", // "none" (white), "red" (as in the format) or "yellow"
    protect: true, // sheets protected (no password): the format's fixed parts are locked and only the
                   // input cells can be typed in; the PFD symbols and arrows can still be moved.
                   // Excel turns off Merge & Center (and inserting rows etc.) on a protected sheet.
  };

  // ---------------------------------------------------------------- helpers
  const esc = (s) =>
    String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

  function colNum(c) {
    let n = 0;
    for (const ch of c) n = n * 26 + ch.charCodeAt(0) - 64;
    return n;
  }
  function colName(n) {
    let s = "";
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }
  const colRange = (a, b) => {
    const out = [];
    for (let i = colNum(a); i <= colNum(b); i++) out.push(colName(i));
    return out;
  };
  function parseRef(ref) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref);
    return { c: m[1], r: +m[2] };
  }

  // ------------------------------------------------------------ style book
  class StyleBook {
    constructor(xml, inputColor) {
      // Input cells: the format's own red fills, light yellow, or no fill.
      const parts = xml.split("__INPUTFILL__");
      const fillFor = (i) =>
        inputColor === "yellow"
          ? '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>'
          : inputColor === "none"
          ? '<fill><patternFill patternType="none"/></fill>'
          : T.redFills[Math.min(i, T.redFills.length - 1)];
      this.xml = parts.reduce((acc, part, i) => (i === 0 ? part : acc + fillFor(i - 1) + part), "");
      const xfBlock = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(this.xml)[1];
      this.xfs = xfBlock.match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g);
      const bBlock = /<borders[^>]*>([\s\S]*?)<\/borders>/.exec(this.xml)[1];
      this.borders = bBlock.match(/<border\b[^>]*?(?:\/>|>[\s\S]*?<\/border>)/g);
      this.newXfs = [];
      this.newBorders = [];
      this.cache = new Map();
      this.borderCache = new Map();
    }
    border(b) {
      const key = ["l", "r", "t", "b"].map((k) => b[k] || "").join("|");
      if (this.borderCache.has(key)) return this.borderCache.get(key);
      const side = (tag, st) =>
        st ? `<${tag} style="${st}"><color indexed="64"/></${tag}>` : `<${tag}/>`;
      const xml =
        "<border>" + side("left", b.l) + side("right", b.r) + side("top", b.t) + side("bottom", b.b) + "<diagonal/></border>";
      const id = this.borders.length + this.newBorders.length;
      this.newBorders.push(xml);
      this.borderCache.set(key, id);
      return id;
    }
    // A copy of template style `base` with the given borders, General number format.
    derive(base, b, opts = {}) {
      const key = base + "#" + JSON.stringify(b) + "#" + JSON.stringify(opts);
      if (this.cache.has(key)) return this.cache.get(key);
      let xf = this.xfs[base];
      const set = (attr, val) => {
        const re = new RegExp("\\s" + attr + '="[^"]*"');
        xf = re.test(xf) ? xf.replace(re, ` ${attr}="${val}"`) : xf.replace(/^<xf\b/, `<xf ${attr}="${val}"`);
      };
      set("borderId", this.border(b));
      set("applyBorder", "1");
      set("numFmtId", opts.numFmt || 0);
      if (opts.noFill) {
        set("fillId", 0);
      }
      if (opts.font !== undefined) {
        set("fontId", opts.font);
        set("applyFont", "1");
      }
      if (opts.vertical) xf = xf.replace(/vertical="[^"]*"/, `vertical="${opts.vertical}"`);
      if (opts.horizontal) xf = xf.replace(/horizontal="[^"]*"/, `horizontal="${opts.horizontal}"`);
      if (opts.rotation !== undefined) xf = xf.replace(/\stextRotation="[^"]*"/, opts.rotation ? ` textRotation="${opts.rotation}"` : "");
      const id = this.xfs.length + this.newXfs.length;
      this.newXfs.push(xf);
      this.cache.set(key, id);
      return id;
    }
    // Style `s` with the orange fill of the format (fill 7, as in the Amendment History header):
    // a selected Control Plan stage. Text centred.
    highlight(s) {
      return this.withFill(s, 7, true);
    }
    // A solid fill of colour `rgb` (e.g. "FFFFFF00"), added to the style sheet once.
    solidFill(rgb) {
      const key = "fill#" + rgb;
      if (this.cache.has(key)) return this.cache.get(key);
      this.newFills = this.newFills || [];
      const fills = /<fills count="(\d+)">/.exec(this.xml);
      const id = +fills[1] + this.newFills.length;
      this.newFills.push(`<fill><patternFill patternType="solid"><fgColor rgb="${rgb}"/><bgColor indexed="64"/></patternFill></fill>`);
      this.cache.set(key, id);
      return id;
    }
    // Style `s` with fill `fillId` (and text centred if `center`).
    withFill(s, fillId, center) {
      const key = s + "#fill" + fillId + (center ? "c" : "");
      if (this.cache.has(key)) return this.cache.get(key);
      let xf = s < this.xfs.length ? this.xfs[s] : this.newXfs[s - this.xfs.length];
      xf = xf.replace(/\sfillId="[^"]*"/, ` fillId="${fillId}"`);
      if (!/applyFill=/.test(xf)) xf = xf.replace(/^<xf\b/, '<xf applyFill="1"');
      if (center)
        xf = /horizontal="/.test(xf) ? xf.replace(/horizontal="[^"]*"/, 'horizontal="center"') : xf.replace(/<alignment\b/, '<alignment horizontal="center"');
      const id = this.xfs.length + this.newXfs.length;
      this.newXfs.push(xf);
      this.cache.set(key, id);
      return id;
    }
    // Style `s` with its cell locked (protected sheet) or open for typing.
    protect(s, open) {
      const key = s + (open ? "#open" : "#locked");
      if (this.cache.has(key)) return this.cache.get(key);
      let xf = s < this.xfs.length ? this.xfs[s] : this.newXfs[s - this.xfs.length];
      const isOpen = /<protection\b[^>]*locked="0"/.test(xf);
      let id = s;
      if (isOpen !== open) {
        xf = xf.replace(/<protection\b[^>]*\/>/, "").replace(/\sapplyProtection="[^"]*"/, "");
        if (open) {
          xf = xf.replace(/^<xf\b/, '<xf applyProtection="1"');
          xf = /\/>$/.test(xf) ? xf.replace(/\/>$/, '><protection locked="0"/></xf>') : xf.replace(/<\/xf>$/, '<protection locked="0"/></xf>');
        }
        id = this.xfs.length + this.newXfs.length;
        this.newXfs.push(xf);
      }
      this.cache.set(key, id);
      return id;
    }
    render() {
      let xml = this.xml;
      if (this.newFills && this.newFills.length)
        xml = xml.replace(/<fills count="(\d+)">([\s\S]*?)<\/fills>/, (m, n, inner) =>
          `<fills count="${+n + this.newFills.length}">${inner}${this.newFills.join("")}</fills>`);
      xml = xml.replace(/<borders count="\d+">([\s\S]*?)<\/borders>/, (m, inner) =>
        `<borders count="${this.borders.length + this.newBorders.length}">${inner}${this.newBorders.join("")}</borders>`
      );
      xml = xml.replace(/<cellXfs count="\d+">([\s\S]*?)<\/cellXfs>/, (m, inner) =>
        `<cellXfs count="${this.xfs.length + this.newXfs.length}">${inner}${this.newXfs.join("")}</cellXfs>`
      );
      return xml;
    }
  }

  // ------------------------------------------------------------ sheet model
  class Sheet {
    constructor(key) {
      this.key = key;
      this.tpl = T.sheets[key];
      this.rows = new Map(); // r -> {ht, cells: Map(col -> xml-producing obj)}
      this.merges = [];
      this.validations = [];
      this.rowBreaks = []; // manual page breaks after these rows
      this.inputs = new Set(); // cells the user types in; every other cell is locked
    }
    // Mark cells c1..c2 x r1..r2 as user input (unlocked on the protected sheet).
    input(c1, r1, c2 = c1, r2 = r1) {
      for (let r = r1; r <= r2; r++) for (const c of colRange(c1, c2)) this.inputs.add(c + r);
    }
    row(r) {
      if (!this.rows.has(r)) this.rows.set(r, { ht: null, cells: new Map() });
      return this.rows.get(r);
    }
    height(r, ht) {
      this.row(r).ht = ht;
    }
    // value: undefined/null | {str} | {num} | {f} | {is} (raw inline xml) | {n} (raw number)
    set(c, r, s, value) {
      this.row(r).cells.set(c, { s, value: value || null });
    }
    merge(c1, r1, c2, r2) {
      if (c1 === c2 && r1 === r2) return;
      this.merges.push(`${c1}${r1}:${c2}${r2}`);
    }
    // Copy a row of the format to row `r` (styles + fixed text).
    copyRow(srcRow, r, ht) {
      const src = this.tpl.rows[srcRow];
      if (!src) throw new Error(`Template row ${srcRow} missing for ${this.key}`);
      this.height(r, ht !== undefined ? ht : src.ht);
      for (const [c, s, v] of src.cells) this.set(c, r, s, v);
    }
    // Copy format merges that lie completely inside rows [r1, r2], shifted by `offset`.
    copyMerges(r1, r2, offset = 0) {
      for (const ref of this.tpl.merges) {
        const [a, b] = ref.split(":").map(parseRef);
        if (a.r >= r1 && b.r <= r2) this.merge(a.c, a.r + offset, b.c, b.r + offset);
      }
    }
    cellXml(c, r, cell, st) {
      const ref = c + r;
      const v = cell.value;
      cell = { s: st.protect(cell.s, this.inputs.has(ref)), value: v };
      if (!v) return `<c r="${ref}" s="${cell.s}"/>`;
      if (v.f !== undefined) return `<c r="${ref}" s="${cell.s}"><f>${esc(v.f)}</f></c>`;
      if (v.num !== undefined) return `<c r="${ref}" s="${cell.s}"><v>${v.num}</v></c>`;
      if (v.n !== undefined) return `<c r="${ref}" s="${cell.s}"><v>${v.n}</v></c>`;
      if (v.is !== undefined) return `<c r="${ref}" s="${cell.s}" t="inlineStr"><is>${v.is}</is></c>`;
      if (v.str !== undefined)
        return `<c r="${ref}" s="${cell.s}" t="inlineStr"><is><t xml:space="preserve">${esc(v.str)}</t></is></c>`;
      return `<c r="${ref}" s="${cell.s}"/>`;
    }
    render(opts) {
      const rowNums = [...this.rows.keys()].sort((a, b) => a - b);
      let data = "";
      for (const r of rowNums) {
        const row = this.rows.get(r);
        const cols = [...row.cells.keys()].sort((a, b) => colNum(a) - colNum(b));
        const ht = row.ht ? ` ht="${row.ht}" customHeight="1"` : "";
        data += `<row r="${r}"${ht}>` + cols.map((c) => this.cellXml(c, r, row.cells.get(c), opts.st)).join("") + "</row>";
      }
      let tail = this.tpl.tail.replace(/<headerFooter\b[^>]*\/>|<headerFooter\b[\s\S]*?<\/headerFooter>/, "");
      // Page numbers "Page 1 of n", "Page 2 of n", ... (n = &N, the pages printed). The Control
      // Plan shows its page number in cell P1 instead of the header on its first page.
      const hdr = `<oddHeader>&amp;RPage &amp;P of ${opts.pageNo || "&amp;N"}</oddHeader>`;
      const hf = opts.firstPageInCell
        ? `<headerFooter differentFirst="1">${hdr}<firstHeader></firstHeader></headerFooter>`
        : `<headerFooter>${hdr}</headerFooter>`;
      // Fit to page width only, so long sheets continue on further pages.
      tail = tail.replace(/<pageSetup\b([^>]*?)\/>/, (m, a) =>
        (/fitToHeight=/.test(a) ? m : `<pageSetup${a} fitToHeight="0"/>`) + hf
      );
      if (this.rowBreaks.length) {
        // after the header/footer, before any column breaks
        const rb = `<rowBreaks count="${this.rowBreaks.length}" manualBreakCount="${this.rowBreaks.length}">` +
          this.rowBreaks.map((r) => `<brk id="${r}" max="16383" man="1"/>`).join("") + "</rowBreaks>";
        tail = /<colBreaks/.test(tail) ? tail.replace("<colBreaks", () => rb + "<colBreaks") : tail + rb;
      }
      const merges = this.merges.length
        ? `<mergeCells count="${this.merges.length}">` + this.merges.map((m) => `<mergeCell ref="${m}"/>`).join("") + "</mergeCells>"
        : "";
      const dv = this.validations.length
        ? `<dataValidations count="${this.validations.length}">${this.validations.join("")}</dataValidations>`
        : "";
      // Same view and zoom as the format (the PFMEA opens in Page Break Preview).
      const view = Object.assign({ zoomScale: String(opts.zoom), zoomScaleNormal: String(opts.zoom) }, this.tpl.view || {});
      const order = ["view", "zoomScale", "zoomScaleNormal", "zoomScaleSheetLayoutView", "zoomScalePageLayoutView"];
      const viewAttrs = order.filter((k) => view[k]).map((k) => ` ${k}="${view[k]}"`).join("");
      return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac" ' +
        'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">' +
        '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
        `<sheetViews><sheetView showGridLines="0"${opts.selected ? ' tabSelected="1"' : ""}${viewAttrs} workbookViewId="0"/></sheetViews>` +
        this.tpl.format +
        // Control Plan: the format's column styles have left/right borders, which drew lines down
        // every empty row below the sheet; empty rows use the same style without borders (10).
        (this.key === "cp" ? this.tpl.cols.replace(/style="2[0-5]"/g, 'style="10"') : this.tpl.cols) +
        `<sheetData>${data}</sheetData>` +
        // Optionally protected without a password (Review > Unprotect Sheet): only the input cells
        // can be typed in; row heights and column widths can still be changed. Unprotected, everything
        // can be edited and merged in Excel.
        (opts.protect ? '<sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0"/>' : "") +
        merges +
        dv +
        tail +
        '<drawing r:id="rId1"/>' +
        "</worksheet>"
      );
    }
  }

  // Thin box with optional overrides, e.g. box({l:"medium"}).
  const box = (o = {}) => Object.assign({ l: "thin", r: "thin", t: "thin", b: "thin" }, o);

  // Control Plan columns the user can merge over several rows (the website's "Merge" tools)
  // (sl: only from the PFMEA's merged SL cells, "SL merges in the Control Plan too")
  const CP_MERGE_COLS = { sl: "E", productChar: "F", cls: "G", spec: "H", method: "I", lc: "J", size: "K", freq: "L", poka: "M", control: "N", resp: "O" };
  // PFMEA columns that can be merged over several rows of a process (all of them)
  const FMEA_MERGE_COLS = { sl: "C", fn: "D", mode: "E", effect: "F", sev: "G", cls: "H", cause: "I", occ: "J", prevention: "K",
    detection: "L", det: "M", rpn: "N", action: "O", resp: "P", taken: "Q", s: "R", o: "S", d: "T", rpn2: "U" };
  // a process's valid merges: known column, 0 <= a < b < number of rows, no overlaps in a column
  // (PFMEA: not over a page break either)
  function cpMerges(proc, k, cols = CP_MERGE_COLS, rows = null) {
    const out = [];
    (Array.isArray(proc.merges) ? proc.merges : []).forEach((m) => {
      if (!m || !cols[m.f]) return;
      const a = Math.max(0, Math.floor(+m.a)), b = Math.min(k - 1, Math.floor(+m.b));
      if (!(b > a)) return;
      if (rows && rows.slice(a + 1, b + 1).some((row) => row && row.newPage)) return;
      if (out.some((o) => o.f === m.f && a <= o.b && b >= o.a)) return;
      out.push({ f: m.f, a, b });
    });
    return out;
  }

  // Style every cell of a merged block so its outline draws correctly, then merge.
  function block(sh, c1, r1, c2, r2, s, value, input = true) {
    for (let r = r1; r <= r2; r++) for (const c of colRange(c1, c2)) sh.set(c, r, s, null);
    if (value) sh.set(c1, r1, s, value);
    sh.merge(c1, r1, c2, r2);
    if (input) sh.input(c1, r1, c2, r2);
  }


  // ------------------------------------------------------------ document
  // The website's data (see index.html). Every field is optional.
  //   header: customer, partName, cusPartNo, microtechPartNo, coreTeam, enactmentDate,
  //           preparedBy, approvedBy, pfdNo, pfdRevNo, pfdRevDate,
  //           fmeaNo, keyContact, model, teamMembers, fmeaEnactmentDate
  //   steps:  [{no, desc, machine, variation, symbols[], moveTo, moveBy, moveSymbols[],
  //             productChar, processChar}]                                    (Process Flow)
  //   fmeaProcs: [{no, desc, fmeaNewPage, fmea:[{sl, newPage, fn, mode, effect, sev, cls, cause, occ,
  //             prevention, detection, det, action, resp, taken, s, o, d}]}]    (PFMEA)
  //   revisions:   [{no, date, details}]
  //   controlPlans:[{stageList:[{label, on}], keyContact, cpNo, coreTeam, controlledBy, supplier, note,
  //                  amendments:[{rev, desc, date, ecn}],
  //                  procs:[{no, desc, machine, reaction,
  //                          rows:[{productChar, cls, spec, method, lc, size, freq, poka, control, resp}],
  //                          merges:[{f, a, b}]}]}]   (rows a..b of field f (lc ... resp) are one merged cell
  //                                                    holding row a's entry)
  //                  (control method and responsibility per row too; older data had one "control" / "resp"
  //                  per process, still printed merged when no row has its own)
  //                  (sample size and frequency per row, not merged: the user merges in Excel if needed;
  //                  older data had one "sample" per process, still printed merged when no row has its own)
  // Each section has its own processes. (Older data had one shared "steps" list with
  // steps[].fmea and controlPlans[].steps[stepId]; that is still read.)
  const SYMBOL_COLS = { storage: 5, transport: 6, operation: 7, inspection: 8, opinsp: 9, delay: 10, rework: 11, rejection: 12 };

  function blankDoc(nSteps, nRows) {
    const steps = [];
    for (let i = 0; i < nSteps; i++) {
      steps.push({ id: "s" + i, fmea: Array.from({ length: nRows }, () => ({})) });
    }
    const cpSteps = {};
    steps.forEach((s) => (cpSteps[s.id] = { rows: Array.from({ length: nRows }, () => ({})) }));
    return { header: {}, steps, revisions: [{}, {}, {}, {}, {}], controlPlans: [{ steps: cpSteps, amendments: [{}, {}, {}, {}, {}, {}] }] };
  }

  const clean = (v) => (v === undefined || v === null ? "" : String(v).replace(/\r\n?/g, "\n").trim());
  const text = (v) => (clean(v) ? { str: clean(v) } : null);
  // Ratings are numbers in Excel; anything else is kept as text.
  const rating = (v) => {
    const s = clean(v);
    if (!s) return null;
    return /^\d+(\.\d+)?$/.test(s) ? { num: +s } : { str: s };
  };
  const stepNo = (step, i) => clean(step.no) || String((i + 1) * 10);
  // SL # of each PFMEA row: what was typed, else one more than the row before (1, 2, 3 ...).
  // Rows inside a merged SL cell (merges: [{f:"sl", a, b}]) share the number of the merge's first row.
  function slNumbers(rows, merges) {
    let n = 0;
    const out = [];
    const under = (j) => (merges || []).find((m) => m && m.f === "sl" && j > m.a && j <= m.b);
    rows.forEach((row, j) => {
      const m = under(j);
      out.push(m && out[m.a] != null ? out[m.a] : one(row));
    });
    return out;
    function one(row) {
      const t = clean(row.sl);
      if (t) {
        if (/^\d+$/.test(t)) n = +t;
        return t;
      }
      n += 1;
      return String(n);
    }
  }

  // Column widths from the format, for sizing rows to their text.
  function colWidths(tpl) {
    const w = {};
    const re = /<col\b([^>]*)\/?>/g;
    let m;
    while ((m = re.exec(tpl.cols))) {
      const a = m[1];
      const min = +/min="(\d+)"/.exec(a)[1], max = +/max="(\d+)"/.exec(a)[1];
      const wd = +(/width="([\d.]+)"/.exec(a) || [0, 8.43])[1];
      for (let c = min; c <= Math.min(max, 60); c++) w[colName(c)] = wd;
    }
    return (cols) => cols.reduce((s, c) => s + (w[c] || 8.43), 0);
  }
  // Lines a text needs in a column `width` wide (12 pt text, wrapped).
  function lines(v, width) {
    const s = clean(v);
    if (!s) return 0;
    const per = Math.max(4, Math.floor(width * 0.95) - 1);
    return s.split("\n").reduce((n, part) => n + Math.max(1, Math.ceil(part.length / per)), 0);
  }
  const LINE_PT = 16.5;
  const fitHeight = (min, nLines) => Math.max(min, Math.ceil(nLines * LINE_PT + 6));

  // Put a value in a template cell, keeping its style. `fixed`: a generated value
  // (locked); otherwise it is a user input cell.
  function put(sh, c, r, v, fixed) {
    const cell = sh.row(r).cells.get(c);
    sh.set(c, r, cell ? cell.s : 0, v);
    if (!fixed) sh.input(c, r);
  }

  // Header input cell: value + taller row when the text needs more lines.
  function putFit(sh, W, c, r, v, cols) {
    put(sh, c, r, v);
    if (!v || !v.str) return;
    const need = fitHeight(0, lines(v.str, W(cols)));
    if (need > (sh.row(r).ht || 15)) sh.height(r, need);
  }

  // ------------------------------------------------------- signature row
  // Optional "PREPARED BY / CHECKED BY / APPROVED BY" row at the end of a sheet.
  // groups: [[firstCol, lastCol] x 3]. Bold 12 pt Cambria (font 15 of the format).
  const SIGN_LABELS = ["PREPARED  BY:", "CHECKED BY:", "APPROVED BY :"];
  function signRow(sh, st, r, groups) {
    sh.height(r, 30);
    const left = groups[0][0], right = groups[groups.length - 1][1];
    groups.forEach(([c1, c2], g) => {
      const s = st.derive(284, box({ l: c1 === left ? "medium" : "thin", r: c2 === right ? "medium" : "thin", t: "medium", b: "medium" }),
        { font: 15, noFill: true, horizontal: "left", vertical: "center" });
      // inner cells of the block: only the top / bottom lines
      const inner = st.derive(284, { t: "medium", b: "medium", r: c2 === right ? "medium" : undefined }, { font: 15, noFill: true });
      for (const c of colRange(c1, c2)) sh.set(c, r, c === c1 ? s : c === c2 ? s : inner, null);
      sh.set(c1, r, s, { str: SIGN_LABELS[g] });
      sh.merge(c1, r, c2, r);
    });
  }

  // ------------------------------------------------------------------- PFD
  function buildPFD(st, cfg, D) {
    const sh = new Sheet("pfd");
    for (let r = 2; r <= 11; r++) sh.copyRow(r, r);
    sh.copyMerges(1, 11);
    const h = D.header;
    const W = colWidths(sh.tpl);
    const DE = ["D", "E"], P = ["P"];
    putFit(sh, W, "D", 4, text(h.customer), DE);
    putFit(sh, W, "D", 5, text(h.partName), DE);
    putFit(sh, W, "D", 6, text(h.cusPartNo), DE);
    putFit(sh, W, "D", 7, text(h.coreTeam), DE);
    putFit(sh, W, "D", 8, text(h.enactmentDate), DE);
    putFit(sh, W, "P", 4, text(h.pfdNo), P);
    putFit(sh, W, "P", 5, text(h.pfdRevNo), P);
    putFit(sh, W, "P", 6, text(h.pfdRevDate), P);
    putFit(sh, W, "P", 7, text(h.preparedBy), P);
    putFit(sh, W, "P", 8, text(h.approvedBy), P);
    sh.input("P", 2); // Document # / revision / revision date

    const n = D.steps.length;
    const symbolRows = []; // {row (1-based), ht, symbols}
    let r = 12;
    D.steps.forEach((step, i) => {
      const last = i === n - 1;
      const m = r, t = r + 1; // main row, transport ("Moving to ...") row
      const bot = last ? "medium" : "thin";
      const mainLines = Math.max(
        lines(step.desc, W(["C"])), lines(step.machine, W(["D"])), lines(step.variation, W(["E"])),
        lines(step.productChar, W(["N", "O"])), lines(step.processChar, W(["P"]))
      );
      const moveLines = Math.max(lines(step.moveTo, W(["C"])), lines(step.moveBy, W(["D"])));
      const hm = fitHeight(cfg.pfdMainHeight, mainLines);
      const ht = fitHeight(cfg.pfdMoveHeight, moveLines);
      sh.height(m, hm);
      sh.height(t, ht);

      block(sh, "B", m, "B", t, st.derive(437, box({ l: "medium", b: bot })), text(stepNo(step, i)));
      sh.set("C", m, st.derive(68, box()), text(step.desc));
      sh.set("C", t, st.derive(71, box({ b: bot })), text(step.moveTo));
      sh.set("D", m, st.derive(69, box()), text(step.machine));
      sh.set("D", t, st.derive(72, box({ b: bot })), text(step.moveBy));
      sh.set("E", m, st.derive(70, box()), text(step.variation));
      sh.set("E", t, st.derive(70, box({ b: bot })));
      sh.input("C", m, "E", t);
      for (const c of colRange("F", "M")) {
        sh.set(c, m, st.derive(88, box()));
        sh.set(c, t, st.derive(88, box({ b: bot })));
      }
      block(sh, "N", m, "O", t, st.derive(421, box({ b: bot })), text(step.productChar));
      block(sh, "P", m, "P", t, st.derive(402, box({ r: "medium", b: bot })), text(step.processChar));
      if (step.symbols && step.symbols.length) symbolRows.push({ row: m, ht: hm, symbols: step.symbols });
      if (step.moveSymbols && step.moveSymbols.length) symbolRows.push({ row: t, ht: ht, symbols: step.moveSymbols });
      r += 2;
    });
    if (h.signPfd !== false) {
      signRow(sh, st, r, [["B", "D"], ["E", "M"], ["N", "P"]]);
      r += 1;
    }
    return { sheet: sh, lastRow: r - 1, drawing: pfdDrawing(symbolRows, sheetGeometry(sh)) };
  }

  // Step symbols are the format's symbol legend (row 11), copied smaller into the step rows that use them.
  // The symbols are joined in flow order by connectors attached to them: when a symbol is moved in
  // Excel, the arrows into and out of it follow. A symbol of two shapes (Operation & Inspection) is
  // one group, so it moves as one.
  const SYMBOL_SCALE = 0.65;
  // Excel's connection sites (0-based) on each symbol's shape: [top, left, bottom, right].
  const SITES = { operation: [0, 2, 4, 6], rejection: [0, 2, 4, 6], rework: [0, 1, 3, 5] };
  const siteOf = (key, side) => (SITES[key] || [0, 1, 2, 3])[["top", "left", "bottom", "right"].indexOf(side)];

  // Positions on a sheet in EMU: x(col, off) / y(row, off) with 0-based column and row, as in drawings.
  function sheetGeometry(sh) {
    const fmt = (/<sheetFormatPr\b[^>]*>/.exec(sh.tpl.format) || [""])[0];
    const defH = +((/defaultRowHeight="([\d.]+)"/.exec(fmt) || [])[1] || 15);
    const defW = +((/defaultColWidth="([\d.]+)"/.exec(fmt) || [])[1] || 8.43);
    const widths = [];
    for (const m of sh.tpl.cols.matchAll(/<col\b([^>]*)\/?>/g)) {
      const at = m[1], min = +/min="(\d+)"/.exec(at)[1], max = Math.min(+/max="(\d+)"/.exec(at)[1], 100);
      const w = /hidden="1"/.test(at) ? 0 : +((/width="([\d.]+)"/.exec(at) || [])[1] || defW);
      for (let i = min; i <= max; i++) widths[i] = w;
    }
    const px = (w) => Math.trunc(((256 * w + Math.trunc(128 / 7)) / 256) * 7);
    const X = [0], Y = [0];
    return {
      x(col, off = 0) {
        while (X.length <= col) X.push(X[X.length - 1] + px(widths[X.length] != null ? widths[X.length] : defW) * 9525);
        return X[col] + off;
      },
      y(row, off = 0) {
        while (Y.length <= row) {
          const r = sh.rows.get(Y.length);
          Y.push(Y[Y.length - 1] + Math.round(((r && r.ht) || defH) * 12700));
        }
        return Y[row] + off;
      },
    };
  }

  // Operation & Inspection: one shape (the purple box with the green circle in it as a sharp radial fill), so that
  // in Excel the circle and the box can never be moved apart. OPINSP_RING: where the circle's edge is (0-100000).
  const OPINSP_RING = [69000, 71500];
  const opinspFill = () => `<a:gradFill flip="none" rotWithShape="1"><a:gsLst>` +
    `<a:gs pos="0"><a:srgbClr val="00B050"/></a:gs><a:gs pos="${OPINSP_RING[0]}"><a:srgbClr val="00B050"/></a:gs>` +
    `<a:gs pos="${OPINSP_RING[0] + 1}"><a:srgbClr val="000000"/></a:gs><a:gs pos="${OPINSP_RING[1]}"><a:srgbClr val="000000"/></a:gs>` +
    `<a:gs pos="${OPINSP_RING[1] + 1}"><a:srgbClr val="7030A0"/></a:gs><a:gs pos="100000"><a:srgbClr val="7030A0"/></a:gs>` +
    `</a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path><a:tileRect/></a:gradFill>`;
  function pfdDrawing(symbolRows, geo) {
    // The format's pictures (logo, symbol legend) are locked with the sheet.
    let xml = T.drawings.pfd.replace(/<xdr:clientData fLocksWithSheet="0"\/>/g, "<xdr:clientData/>");
    const legend = {}; // column -> [anchor xml]
    for (const a of xml.match(/<xdr:twoCellAnchor\b[\s\S]*?<\/xdr:twoCellAnchor>/g) || []) {
      const f = /<xdr:from><xdr:col>(\d+)<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>/.exec(a);
      if (f && +f[2] === 10 && +f[1] >= 5 && +f[1] <= 12) (legend[f[1]] = legend[f[1]] || []).push(a);
    }
    const num = (re, a) => +re.exec(a)[1];
    const box = (col, l, r, row, t, b) =>
      `<xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>${l}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${t}</xdr:rowOff></xdr:from>` +
      `<xdr:to><xdr:col>${col}</xdr:col><xdr:colOff>${r}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${b}</xdr:rowOff></xdr:to>`;
    let id = 1000;
    const shapes = [];
    const nodes = []; // placed symbols in flow order: {key, id, row0, col, x (colOff of centre), l, r, top, bottom, mid, ht}
    for (const { row, ht, symbols } of symbolRows) {
      const keys = [...new Set(symbols)].filter((k) => legend[SYMBOL_COLS[k]]).sort((a, b) => SYMBOL_COLS[a] - SYMBOL_COLS[b]);
      for (const key of keys) {
        const col = SYMBOL_COLS[key], row0 = row - 1;
        const parts = legend[col].map((a) => ({
          a, l: num(/<xdr:from><xdr:col>\d+<\/xdr:col><xdr:colOff>(\d+)/, a), r: num(/<xdr:to><xdr:col>\d+<\/xdr:col><xdr:colOff>(\d+)/, a),
          t: num(/<xdr:from>[\s\S]*?<xdr:rowOff>(\d+)<\/xdr:rowOff>/, a), b: num(/<xdr:to>[\s\S]*?<xdr:rowOff>(\d+)<\/xdr:rowOff>/, a),
        }));
        // smaller, about the centre of the main shape, and centred in the row
        const m0 = parts[0], cx = (m0.l + m0.r) / 2, cy = (m0.t + m0.b) / 2, mid = Math.round((ht * 12700) / 2);
        const sx = (v) => Math.round(cx + (v - cx) * SYMBOL_SCALE), sy = (v) => Math.round(mid + (v - cy) * SYMBOL_SCALE);
        let placed = parts.map((p) => ({ a: p.a, l: sx(p.l), r: sx(p.r), t: sy(p.t), b: sy(p.b) }));
        if (key === "opinsp") placed = placed.slice(0, 1);   // one shape: the box, its fill draws the circle
        const lift = Math.min(0, ...placed.map((p) => p.t)); // never above the row
        placed.forEach((p) => { p.t -= lift; p.b -= lift; });
        const objs = placed.map((p) => {
          id++;
          if (p === placed[0]) {
            nodes.push({ key, id, row0, col, x: Math.round((p.l + p.r) / 2), l: p.l, r: p.r, top: p.t, bottom: p.b, mid: Math.round((p.t + p.b) / 2), ht });
          }
          return /<\/xdr:to>([\s\S]*)<xdr:clientData/.exec(p.a)[1]
            .replace(/<a:extLst>[\s\S]*?<\/a:extLst>(?=<\/xdr:cNvPr>)/, "")
            .replace(/<xdr:cNvPr id="\d+" name="([^"]*)"/, `<xdr:cNvPr id="${id}" name="Step ${key} ${id}"`)
            .replace(/<a:off x="-?\d+" y="-?\d+"\/><a:ext cx="\d+" cy="\d+"\/>/,
              `<a:off x="${geo.x(col, p.l)}" y="${geo.y(row0, p.t)}"/><a:ext cx="${p.r - p.l}" cy="${p.b - p.t}"/>`)
            .replace(/(<\/a:prstGeom>)<a:solidFill>[\s\S]*?<\/a:solidFill>/, (m, g) => (key === "opinsp" ? g + opinspFill() : m));
        });
        if (objs.length === 1) {
          shapes.push(`<xdr:twoCellAnchor>${box(col, placed[0].l, placed[0].r, row0, placed[0].t, placed[0].b)}${objs[0]}<xdr:clientData fLocksWithSheet="0"/></xdr:twoCellAnchor>`);
        } else {
          const l = Math.min(...placed.map((p) => p.l)), r = Math.max(...placed.map((p) => p.r));
          const t = Math.min(...placed.map((p) => p.t)), b = Math.max(...placed.map((p) => p.b));
          const xf = `<a:off x="${geo.x(col, l)}" y="${geo.y(row0, t)}"/><a:ext cx="${r - l}" cy="${b - t}"/>`;
          id++;
          shapes.push(`<xdr:twoCellAnchor>${box(col, l, r, row0, t, b)}<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="Step ${key} group ${id}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
            `<xdr:grpSpPr><a:xfrm>${xf}${xf.replace("<a:off", "<a:chOff").replace("<a:ext", "<a:chExt")}</a:xfrm></xdr:grpSpPr>${objs.join("")}</xdr:grpSp>` +
            `<xdr:clientData fLocksWithSheet="0"/></xdr:twoCellAnchor>`);
        }
      }
    }

    // One connector from symbol a to symbol b along the points of a route, attached to both: it leaves a
    // at its bottom (the transport arrow at its tip) and comes into b at its top (the arrow at its left
    // side). Excel's elbow connectors start along their own width, so a route that starts downwards is
    // the connector turned by 90 degrees (and flipped). null if the route does not fit a connector.
    const connector = (a, b, pts) => {
      let P = pts.map((p) => ({ p, x: geo.x(p.col, p.co), y: geo.y(p.row, p.ro) }));
      P = P.filter((q, k) => !k || q.x !== P[k - 1].x || q.y !== P[k - 1].y);
      P = P.filter((q, k) => k === 0 || k === P.length - 1 ||
        !((P[k - 1].x === q.x && q.x === P[k + 1].x) || (P[k - 1].y === q.y && q.y === P[k + 1].y)));
      const segs = P.length - 1;
      if (segs < 1 || segs > 5) return null;
      if (P.some((q, k) => k && q.x !== P[k - 1].x && q.y !== P[k - 1].y)) return null; // not square
      const s = P[0], e = P[segs];
      const dx = e.x - s.x, dy = e.y - s.y, sgx = dx < 0 ? -1 : 1, sgy = dy < 0 ? -1 : 1;
      const turn = segs > 1 && P[1].x === s.x; // first leg downwards / upwards
      const U = (q) => (turn ? sgy * (q.y - s.y) : sgx * (q.x - s.x)), V = (q) => (turn ? sgx * (q.x - s.x) : sgy * (q.y - s.y));
      const w = Math.abs(turn ? dy : dx), h = Math.abs(turn ? dx : dy);
      const gd = [];
      if (segs >= 3) gd.push(["adj1", U(P[1]), w]);
      if (segs >= 4) gd.push(["adj2", V(P[2]), h]);
      if (segs === 5) gd.push(["adj3", U(P[3]), w]);
      if (gd.some(([, , d]) => !d)) return null;
      const prst = segs === 1 ? "straightConnector1" : "bentConnector" + segs;
      const flipH = turn ? sgy < 0 : sgx < 0, flipV = turn ? sgx > 0 : sgy < 0;
      const cx = (s.x + e.x) / 2, cy = (s.y + e.y) / 2;
      const [fx, tx] = s.x <= e.x ? [s, e] : [e, s], [fy, ty] = s.y <= e.y ? [s, e] : [e, s];
      id++;
      return `<xdr:twoCellAnchor><xdr:from><xdr:col>${fx.p.col}</xdr:col><xdr:colOff>${fx.p.co}</xdr:colOff><xdr:row>${fy.p.row}</xdr:row><xdr:rowOff>${fy.p.ro}</xdr:rowOff></xdr:from>` +
        `<xdr:to><xdr:col>${tx.p.col}</xdr:col><xdr:colOff>${tx.p.co}</xdr:colOff><xdr:row>${ty.p.row}</xdr:row><xdr:rowOff>${ty.p.ro}</xdr:rowOff></xdr:to>` +
        `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="Flow ${id}"/><xdr:cNvCxnSpPr>` +
        `<a:stCxn id="${a.id}" idx="${siteOf(a.key, a.key === "transport" ? "right" : "bottom")}"/>` +
        `<a:endCxn id="${b.id}" idx="${siteOf(b.key, b.key === "transport" ? "left" : "top")}"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr>` +
        `<xdr:spPr><a:xfrm${turn ? ' rot="5400000"' : ""}${flipH ? ' flipH="1"' : ""}${flipV ? ' flipV="1"' : ""}>` +
        `<a:off x="${Math.round(cx - w / 2)}" y="${Math.round(cy - h / 2)}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>` +
        `<a:prstGeom prst="${prst}"><a:avLst>${gd.map(([n, v, d]) => `<a:gd name="${n}" fmla="val ${Math.round((v / d) * 100000)}"/>`).join("")}</a:avLst></a:prstGeom>` +
        `<a:ln w="15875"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:tailEnd type="triangle" w="med" len="med"/></a:ln></xdr:spPr>` +
        `</xdr:cxnSp><xdr:clientData fLocksWithSheet="0"/></xdr:twoCellAnchor>`;
    };

    // Flow lines joining each symbol to the next one, with an arrow head at the end.
    // Points are (col, colOff, row, rowOff); a line is anchored from its top-left to bottom-right point.
    const line = (p1, p2, arrow) => {
      const before = (a, b) => a.row < b.row || (a.row === b.row && a.ro <= b.ro);
      const left = (a, b) => a.col < b.col || (a.col === b.col && a.co <= b.co);
      const from = { col: left(p1, p2) ? p1.col : p2.col, co: left(p1, p2) ? p1.co : p2.co, row: before(p1, p2) ? p1.row : p2.row, ro: before(p1, p2) ? p1.ro : p2.ro };
      const to = { col: left(p1, p2) ? p2.col : p1.col, co: left(p1, p2) ? p2.co : p1.co, row: before(p1, p2) ? p2.row : p1.row, ro: before(p1, p2) ? p2.ro : p1.ro };
      const flipH = !left(p1, p2) ? ' flipH="1"' : "";
      const flipV = !before(p1, p2) ? ' flipV="1"' : "";
      id++;
      return `<xdr:twoCellAnchor><xdr:from><xdr:col>${from.col}</xdr:col><xdr:colOff>${from.co}</xdr:colOff><xdr:row>${from.row}</xdr:row><xdr:rowOff>${from.ro}</xdr:rowOff></xdr:from>` +
        `<xdr:to><xdr:col>${to.col}</xdr:col><xdr:colOff>${to.co}</xdr:colOff><xdr:row>${to.row}</xdr:row><xdr:rowOff>${to.ro}</xdr:rowOff></xdr:to>` +
        `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="Flow ${id}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>` +
        `<xdr:spPr><a:xfrm${flipH}${flipV}><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>` +
        `<a:ln w="15875"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>${arrow ? '<a:tailEnd type="triangle" w="med" len="med"/>' : ""}</a:ln></xdr:spPr>` +
        `</xdr:cxnSp><xdr:clientData fLocksWithSheet="0"/></xdr:twoCellAnchor>`;
    };
    // A path is a list of points; the last segment gets the arrow head.
    const path = (pts) => pts.slice(1).forEach((p, k) => shapes.push(line(pts[k], p, k === pts.length - 2)));
    // one attached connector, or (if the route does not fit one) separate lines as before
    const link = (a, b, pts) => { const c = connector(a, b, pts); if (c) shapes.push(c); else path(pts); };
    // Symbol columns F..M are all the same width (6.71 = 47 px), so x = col * width + offset.
    const COL_W = 447675;
    const X = (p) => p.col * COL_W + p.co;
    const at = (col, co, row, ro) => ({ col, co, row, ro });
    for (let n = 1; n < nodes.length; n++) {
      const a = nodes[n - 1], b = nodes[n];
      // A line leaves a symbol at its bottom and comes into the next one at its top. The
      // transport arrow points right, so it is entered from its left side and left from its tip.
      const aT = a.key === "transport", bT = b.key === "transport";
      if (a.row0 === b.row0) {
        // two symbols in one row: down from the bottom of the first (or out of the arrow's tip),
        // across to the gap between them, then up over the second and down into its top
        // (or into the arrow's left side)
        const row = a.row0;
        const g = Math.round((X(at(a.col, a.r)) + X(at(b.col, b.l))) / 2);
        const gc = Math.floor(g / COL_W), gco = g - gc * COL_W;
        // kept close to the symbols, so it never shares a level with the lines between rows
        const yb = a.bottom + Math.round((a.ht * 12700 - a.bottom) * 0.3), ya = Math.round(b.top * 0.7);
        const pts = aT ? [at(a.col, a.r, row, a.mid), at(gc, gco, row, a.mid)]
          : [at(a.col, a.x, row, a.bottom), at(a.col, a.x, row, yb), at(gc, gco, row, yb)];
        if (bT) pts.push(at(gc, gco, row, b.mid), at(b.col, b.l, row, b.mid));
        else pts.push(at(gc, gco, row, ya), at(b.col, b.x, row, ya), at(b.col, b.x, row, b.top));
        link(a, b, pts.filter((p, k) => !k || p.col !== pts[k - 1].col || p.co !== pts[k - 1].co || p.ro !== pts[k - 1].ro));
        continue;
      }
      // where to turn across: in the larger free space, below this symbol or above the next
      const below = a.ht * 12700 - a.bottom, above = b.top;
      // (kept away from the symbols; a loop between two symbols in one row runs closer to them)
      const turn = below >= above ? { row: a.row0, ro: a.bottom + Math.round(below * 0.7) } : { row: b.row0, ro: Math.round(above * 0.3) };
      const pts = [];
      let cur;
      if (aT) {
        // out of the tip, a little to the right (into the next column)
        pts.push(at(a.col, a.r, a.row0, a.mid));
        cur = at(a.col + 1, 150000, a.row0, a.mid);
        const straight = !bT && X(at(b.col, b.x)) >= X(cur);
        if (straight) cur = at(b.col, b.x, a.row0, a.mid); // right until above the next symbol
        pts.push(cur);
      } else {
        cur = at(a.col, a.x, a.row0, a.bottom);
        pts.push(cur);
      }
      if (bT) {
        // come down to the left of the arrow, then go right into its left side
        const xl = at(b.col - 1, 300000);
        if (X(cur) <= X(xl) && !aT) {
          pts.push(at(cur.col, cur.co, b.row0, b.mid));
        } else {
          pts.push(at(cur.col, cur.co, turn.row, turn.ro), at(xl.col, xl.co, turn.row, turn.ro), at(xl.col, xl.co, b.row0, b.mid));
        }
        pts.push(at(b.col, b.l, b.row0, b.mid));
      } else {
        if (cur.col !== b.col || cur.co !== b.x) {
          pts.push(at(cur.col, cur.co, turn.row, turn.ro), at(b.col, b.x, turn.row, turn.ro));
        }
        pts.push(at(b.col, b.x, b.row0, b.top));
      }
      link(a, b, pts);
    }
    return xml.replace("</xdr:wsDr>", shapes.join("") + "</xdr:wsDr>");
  }

  // ----------------------------------------------------------------- PFMEA
  // As in the format's PFMEA sheet: the title block (rows 2-7) once at the top, the column headings
  // (rows 8-9) repeated at the top of every printed page (print titles), the processes one after
  // another with Excel starting a new page when one is full, each process's number and name one
  // merged cell next to its rows, and the revision history straight after the last row.
  // A new page is forced only where the website asks for one ("Starts a new page", or a process
  // continued on a new page).
  function buildPFMEA(st, cfg, D) {
    const sh = new Sheet("pfmea");
    for (let r = 1; r <= 9; r++) sh.copyRow(r, r);
    sh.copyMerges(1, 9);
    const h = D.header;
    const W = colWidths(sh.tpl);
    const CE = ["C", "D", "E"], RU = ["R", "S", "T", "U"];
    putFit(sh, W, "C", 4, text(h.keyContact), CE);
    putFit(sh, W, "H", 4, text(h.model), ["H", "I", "J"]);
    putFit(sh, W, "R", 4, text(h.fmeaNo), RU);
    putFit(sh, W, "C", 5, text(h.partName), CE);
    put(sh, "H", 5, text(clean(h.teamMembers) || h.coreTeam)); // spans rows 5-7
    putFit(sh, W, "R", 5, text(h.preparedBy), RU);
    putFit(sh, W, "C", 6, text(h.microtechPartNo), CE);
    putFit(sh, W, "R", 6, text(h.approvedBy), RU);
    putFit(sh, W, "C", 7, text(h.cusPartNo), CE);
    putFit(sh, W, "R", 7, text(clean(h.fmeaEnactmentDate) || h.enactmentDate), RU);
    sh.input("R", 2); // Document # / revision / revision date

    // column -> template base style (row 10 of the format)
    const base = { C: 126, D: 97, E: 127, F: 128, G: 129, H: 130, I: 131, J: 132, K: 133, L: 134,
      M: 135, N: 136, O: 137, P: 138, Q: 139, R: 140, S: 140, T: 140, U: 141 };
    const field = { D: "fn", E: "mode", F: "effect", H: "cls", I: "cause", K: "prevention", L: "detection",
      O: "action", P: "resp", Q: "taken" };
    const ratingField = { G: "sev", J: "occ", M: "det", R: "s", S: "o", T: "d" };

    let r = 10;
    const first = r;
    // The process number and name: one merged cell over all the process's rows (as in the format,
    // also across a page break; the PDF repeats it on each page).
    let group = null; // {key, title, first, total}
    const closeGroup = () => {
      if (!group) return;
      const last = r - 1;
      const need = fitHeight(0, lines(group.title, W(["B"])));
      if (need > group.total) sh.height(last, sh.row(last).ht + need - group.total);
      block(sh, "B", group.first, "B", last, st.derive(509, box({ l: "medium" })), text(group.title));
      group = null;
    };

    const procs = Array.isArray(D.fmeaProcs) && D.fmeaProcs.length ? D.fmeaProcs : D.steps;
    procs.forEach((step, i) => {
      const rows = step.fmea && step.fmea.length ? step.fmea : [{}];
      const merges = cpMerges(step, rows.length, FMEA_MERGE_COLS, rows);
      const sl = slNumbers(rows, merges);
      const r0 = r;   // the process's first row
      const inMerge = (f, j) => merges.some((m) => m.f === f && j > m.a && j <= m.b);
      // the cell a rating of row j is read from: the first row of its merged cell
      const at = (c, f, j) => { const m = merges.find((x) => x.f === f && j >= x.a && j <= x.b); return c + (r0 + (m ? m.a : j)); };
      // a process linked to a Process Flow step without a typed number gets that step's automatic number
      const k = step.stepId && D.fmeaProcs ? D.steps.findIndex((x) => x.id === step.stepId) : -1;
      const no = k >= 0 && !clean(step.no) ? stepNo(D.steps[k], k) : stepNo(step, i);
      const title = clean(step.desc) ? no + " - " + clean(step.desc) : no;
      // A process with the same number and name as the one before it (or with no number and
      // name and an SL that does not start at 1) is that process carried on: one merged cell.
      const key = (clean(step.no) + "|" + clean(step.desc)).toLowerCase();
      const firstSl = clean(rows[0] && rows[0].sl);
      const carriesOn = group && (key === group.key || (key === "|" && firstSl && firstSl !== "1"));
      if (!carriesOn) {
        closeGroup();
        group = { key, title, first: r, total: 0 };
      }
      rows.forEach((row, j) => {
        const rr = r;
        // a new page only where the website asks for one
        if (rr > first && ((j === 0 && step.fmeaNewPage === true) || (j > 0 && row.newPage))) sh.rowBreaks.push(rr - 1);
        let need = 0;
        for (const c of Object.keys(base)) {
          const s = st.derive(base[c], box({ r: c === "U" ? "medium" : "thin" }));
          let v = null;
          if (c === "C") v = rating(sl[j]);
          else if (c === "N") { const [g, jj, m] = [at("G", "sev", j), at("J", "occ", j), at("M", "det", j)]; v = { f: `IF(COUNT(${g},${jj},${m})=3,${g}*${jj}*${m},"")` }; }
          else if (c === "U") { const [a1, a2, a3] = [at("R", "s", j), at("S", "o", j), at("T", "d", j)]; v = { f: `IF(COUNT(${a1},${a2},${a3})=3,${a1}*${a2}*${a3},"")` }; }
          else if (field[c]) {
            v = text(row[field[c]]);
            if (!inMerge(field[c], j) && !merges.some((m) => m.f === field[c] && m.a === j)) need = Math.max(need, lines(row[field[c]], W([c])));
          } else if (ratingField[c]) v = rating(row[ratingField[c]]);
          sh.set(c, rr, s, v);
          if (c !== "N" && c !== "U") sh.input(c, rr);
        }
        const ht = fitHeight(cfg.pfmeaRowHeight, need);
        sh.height(rr, ht);
        group.total += ht;
        r++;
      });
      // cells merged by the user: the first row's cell over rows a..b (its text must fit in them)
      merges.forEach((m) => {
        const c = FMEA_MERGE_COLS[m.f], c0 = sh.row(r0 + m.a).cells.get(c);
        block(sh, c, r0 + m.a, c, r0 + m.b, c0.s, c0.value, c !== "N" && c !== "U");
        const fieldOf = field[c];
        if (!fieldOf) return;
        let h = 0;
        for (let j = m.a; j <= m.b; j++) h += sh.row(r0 + j).ht;
        const want = fitHeight(0, lines(rows[m.a][fieldOf], W([c])));
        if (want > h) { sh.height(r0 + m.b, sh.row(r0 + m.b).ht + (want - h)); group.total += want - h; }
      });
    });
    closeGroup();
    const lastBody = r - 1;
    if (lastBody >= first) {
      const ratings = ["G", "J", "M", "R", "S", "T"].map((c) => `${c}${first}:${c}${lastBody}`).join(" ");
      sh.validations.push(
        `<dataValidation type="whole" allowBlank="1" showErrorMessage="1" errorTitle="Rating" error="Enter a whole number from 1 to 10." sqref="${ratings}"><formula1>1</formula1><formula2>10</formula2></dataValidation>`
      );
    }

    // Revision table, straight after the last row (as in the format)
    const revs = D.revisions && D.revisions.length ? D.revisions : [{}];
    sh.copyRow(104, r);
    sh.merge("C", r, "D", r);
    sh.merge("E", r, "U", r);
    revs.forEach((rev, j) => {
      const rr = r + 1 + j;
      sh.copyRow(105, rr);
      put(sh, "B", rr, text(rev.no));
      put(sh, "C", rr, text(rev.date));
      put(sh, "E", rr, text(rev.details));
      sh.merge("C", rr, "D", rr);
      sh.merge("E", rr, "U", rr);
      sh.input("B", rr, "U", rr);
    });
    let lastRow = r + revs.length;
    // optional signature row below the revision history
    if (h.signPfmea !== false) {
      lastRow++;
      signRow(sh, st, lastRow, [["B", "F"], ["G", "L"], ["M", "U"]]);
    }
    return { sheet: sh, lastRow };
  }

  // ---------------------------------------------------------- Control plan
  const STAGES = [["B", "proto", "Proto type"], ["C", "prelaunch", "Pre-Launch"], ["D", "production", "Production"]];

  function buildCP(st, cfg, D, cp, pageNo, isLast, pages) {
    const sh = new Sheet("cp");
    const h = D.header;
    const W = colWidths(sh.tpl);
    const CD = ["C", "D"], GH = ["G", "H"], P = ["P"];
    // A sheet that carries on the process of the sheet before has no title block: the page
    // number (row 1), then the column headings (format rows 8-9), then the rows.
    const top = cp.cont ? 4 : 10; // first row of the process
    if (cp.cont) {
      sh.copyRow(1, 1);
      sh.copyRow(8, 2);
      sh.copyRow(9, 3);
      sh.copyMerges(8, 9, -6);
    } else {
      for (let r = 1; r <= 9; r++) sh.copyRow(r, r);
      sh.copyMerges(1, 9);
    }
    put(sh, "P", 1, { str: "Page : " + pageNo + " of " + pages }, true);
    if (!cp.cont) {
      sh.input("O", 2); // Document # / revision / revision date
      // Stages: an editable list, any number ticked. The format has three cells (B3, C3, D3);
      // a fourth or later stage is added to D3 on a new line. (Older data: "stages" / "stage".)
      const list = Array.isArray(cp.stageList)
        ? cp.stageList.filter((st) => clean(st.label))
        : STAGES.map(([, key, label]) => ({ label, on: cp.stages ? !!cp.stages[key] : cp.stage === key }));
      // Every stage is shown; the selected ones are filled orange (as in the format).
      const groups = [list.slice(0, 1), list.slice(1, 2), list.slice(2)];
      ["B", "C", "D"].forEach((c, n) => {
        const g = groups[n];
        putFit(sh, W, c, 3, g.length ? { str: g.map((x) => clean(x.label)).join("\n") } : null, [c]);
        if (g.some((x) => x.on)) {
          const cell = sh.row(3).cells.get(c);
          cell.s = st.highlight(cell.s);
        }
      });
      putFit(sh, W, "G", 3, text(cp.keyContact), GH);
      putFit(sh, W, "P", 3, text(h.preparedBy), P);
      putFit(sh, W, "C", 4, text(cp.cpNo), CD);
      putFit(sh, W, "G", 4, text(clean(cp.coreTeam) || h.coreTeam), GH);
      putFit(sh, W, "P", 4, text(h.approvedBy), P);
      putFit(sh, W, "C", 5, text(h.partName), CD);
      putFit(sh, W, "G", 5, text(h.customer), GH);
      putFit(sh, W, "P", 5, text(cp.controlledBy), P);
      putFit(sh, W, "C", 6, text(h.microtechPartNo), CD);
      putFit(sh, W, "G", 6, text(cp.supplier), GH);
      putFit(sh, W, "C", 7, text(h.cusPartNo), CD);
    }

    const rowField = { F: "productChar", G: "cls", H: "spec", I: "method", J: "lc", K: "size", L: "freq", M: "poka", N: "control", O: "resp" };
    let r = top;
    const procs = Array.isArray(cp.procs) && cp.procs.length ? cp.procs
      : D.steps.map((s) => Object.assign({ no: s.no, desc: s.desc, machine: s.machine }, (cp.steps && cp.steps[s.id]) || {}));
    procs.forEach((step, n) => {
      const i = cp.procIndex != null ? cp.procIndex : n; // automatic number: the sheet's place among the Control Plan sheets
      const data = step;
      const rows = data.rows && data.rows.length ? data.rows : [{}];
      const k = rows.length;
      const r1 = r, r2 = r + k - 1;
      block(sh, "B", r1, "B", r2, st.derive(334, box({ l: "medium" })), text(stepNo(step, i)));
      block(sh, "C", r1, "C", r2, st.derive(337, box()), text(step.desc));
      block(sh, "D", r1, "D", r2, st.derive(340, box()), text(step.machine));
      const oldSample = clean(data.sample) && !rows.some((row) => clean(row.size) || clean(row.freq));
      if (oldSample) block(sh, "K", r1, "L", r2, st.derive(284, box()), text(data.sample));
      const oldControl = clean(data.control) && !rows.some((row) => clean(row.control));
      if (oldControl) block(sh, "N", r1, "N", r2, st.derive(343, box()), text(data.control));
      const oldResp = clean(data.resp) && !rows.some((row) => clean(row.resp));
      if (oldResp) block(sh, "O", r1, "O", r2, st.derive(281, box()), text(data.resp));
      block(sh, "P", r1, "P", r2, st.derive(328, box({ r: "medium" })), text(data.reaction));
      // cells merged by the user (Product characteristics ... Responsibility): rows a..b of one column
      const legacy = { size: oldSample, freq: oldSample, control: oldControl, resp: oldResp };
      const merges = cpMerges(data, k).filter((m) => !legacy[m.f]);
      const inMerge = (f, j) => merges.some((m) => m.f === f && j >= m.a && j <= m.b);
      let total = 0;
      const cpSl = slNumbers(rows.map(() => ({})), merges);   // 1, 2, 3 ...; merged SL cells count once
      rows.forEach((row, j) => {
        const rr = r1 + j;
        sh.set("E", rr, st.derive(210, box()), { num: +cpSl[j] });
        sh.set("F", rr, st.derive(249, box()), text(row.productChar));
        sh.set("G", rr, st.derive(210, box()), text(row.cls));
        sh.set("H", rr, st.derive(208, box()), text(row.spec));
        sh.set("I", rr, st.derive(250, box()), text(row.method));
        sh.set("J", rr, st.derive(208, box()), text(row.lc));
        if (!oldSample) {
          sh.set("K", rr, st.derive(284, box()), text(row.size));   // sample size
          sh.set("L", rr, st.derive(284, box()), text(row.freq));   // sample frequency
        }
        sh.set("M", rr, st.derive(251, box()), text(row.poka));
        sh.input("F", rr, "M", rr);
        if (!oldControl) {
          sh.set("N", rr, st.derive(343, box(), { rotation: 0 }), text(row.control)); // control method, upright
          sh.input("N", rr);
        }
        if (!oldResp) {
          sh.set("O", rr, st.derive(281, box()), text(row.resp));    // responsibility
          sh.input("O", rr);
        }
        const need = Math.max(...Object.entries(rowField).map(([c, f]) => (inMerge(f, j) ? 1 : lines(row[f], W([c])))));
        const ht = fitHeight(cfg.cpRowHeight, need);
        sh.height(rr, ht);
        total += ht;
      });
      merges.forEach((m) => {
        const c = CP_MERGE_COLS[m.f], s0 = sh.row(r1 + m.a).cells.get(c);
        if (m.f === "sl") { block(sh, c, r1 + m.a, c, r1 + m.b, s0.s, s0.value, false); return; }
        block(sh, c, r1 + m.a, c, r1 + m.b, s0 ? s0.s : st.derive(208, box()), text(rows[m.a][m.f]));
        // the merged cell's text must fit in the rows it spans
        let h = 0;
        for (let j = m.a; j <= m.b; j++) h += sh.row(r1 + j).ht;
        const want = fitHeight(0, lines(rows[m.a][m.f], W([c])));
        if (want > h) { sh.height(r1 + m.b, sh.row(r1 + m.b).ht + (want - h)); total += want - h; }
      });
      // merged step cells (process, machine, sample, reaction ...) must fit too
      const blockNeed = Math.max(
        lines(stepNo(step, i), W(["B"])), lines(step.desc, W(["C"])), lines(step.machine, W(["D"])),
        oldSample ? lines(data.sample, W(["K", "L"])) : 1, oldResp ? lines(data.resp, W(["O"])) : 1, lines(data.reaction, W(["P"]))
      );
      const blockH = fitHeight(0, blockNeed);
      if (blockH > total) sh.height(r2, sh.row(r2).ht + (blockH - total));
      r = r2 + 1;
    });

    // The process carries on on the next sheet: the appendix, amendment history and note follow there.
    if (cp.contNext) return { sheet: sh, lastRow: r - 1 };

    // Appendix row
    const a = r;
    sh.copyRow(36, a);
    sh.merge("B", a, "P", a);
    // yellow background, as in the format
    const yellow = st.solidFill("FFFFFF00");
    for (const c of colRange("B", "P")) {
      const cell = sh.row(a).cells.get(c);
      if (cell) cell.s = st.withFill(cell.s, yellow);
    }
    const appendix = ["Appendix :"];
    appendix.push((clean(h.pfdNo) ? clean(h.pfdNo) + " - " : "") + "Process Flow Diagram");
    appendix.push((clean(h.fmeaNo) ? clean(h.fmeaNo) + " - " : "") + "Failure Mode Effects Analysis (Process FMEA)");
    put(sh, "B", a, { str: appendix.join("\n") }, true);

    // Amendment history
    const amends = cp.amendments && cp.amendments.length ? cp.amendments : [{}];
    const m = amends.length;
    const hr = a + 1;
    sh.copyRow(37, hr);
    sh.merge("B", hr, "H", hr);
    sh.copyRow(38, hr + 1);
    sh.merge("C", hr + 1, "E", hr + 1);
    amends.forEach((am, j) => {
      const rr = hr + 2 + j;
      sh.copyRow(j === 0 ? 39 : j === m - 1 ? 44 : 43, rr, fitHeight(15.75, lines(am.desc, W(["C", "D", "E"]))));
      sh.set("B", rr, st.derive(256, box({ l: "medium" })), text(am.rev));
      sh.set("C", rr, st.derive(324, box()), text(am.desc));
      for (const c of ["D", "E"]) sh.set(c, rr, st.derive(324, box()));
      sh.set("F", rr, st.derive(257, box()), text(am.date));
      sh.set("G", rr, st.derive(257, box()), text(am.ecn));
      sh.set("H", rr, st.derive(257, box()));
      sh.merge("C", rr, "E", rr);
      sh.input("B", rr, "H", rr);
    });
    // blank block to the right of the amendment table (I..P)
    for (let rr = hr + 1; rr <= hr + 1 + m; rr++) {
      for (const c of colRange("I", "O")) sh.set(c, rr, 279, null);
      sh.set("P", rr, 280, null);
    }
    sh.merge("I", hr, "P", hr + 1 + m);

    // Note row: optional (left out when switched off or empty)
    let nr = hr + 1 + m;
    if (cp.showNote !== false && clean(cp.note)) {
      nr++;
      sh.copyRow(45, nr);
      sh.merge("B", nr, "P", nr);
      put(sh, "B", nr, text(cp.note));
    }
    // signature row: only on the last Control Plan sheet
    if (isLast && h.signCp !== false) {
      signRow(sh, st, nr + 1, [["B", "E"], ["F", "I"], ["J", "P"]]);
      return { sheet: sh, lastRow: nr + 1 };
    }
    return { sheet: sh, lastRow: nr };
  }

  // ------------------------------------------------------------------ zip
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(buf) {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }
  function zip(files) {
    // files: [[name, Uint8Array]] -- stored (no compression), which Excel accepts.
    const enc = new TextEncoder();
    const chunks = [];
    const central = [];
    let offset = 0;
    const d = new Date();
    const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    const dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    for (const [name, data] of files) {
      const nm = enc.encode(name);
      const crc = crc32(data);
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true);
      lh.setUint16(4, 20, true);
      lh.setUint16(6, 0x0800, true); // UTF-8 names
      lh.setUint16(8, 0, true);
      lh.setUint16(10, dosTime, true);
      lh.setUint16(12, dosDate, true);
      lh.setUint32(14, crc, true);
      lh.setUint32(18, data.length, true);
      lh.setUint32(22, data.length, true);
      lh.setUint16(26, nm.length, true);
      lh.setUint16(28, 0, true);
      chunks.push(new Uint8Array(lh.buffer), nm, data);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true);
      ch.setUint16(4, 20, true);
      ch.setUint16(6, 20, true);
      ch.setUint16(8, 0x0800, true);
      ch.setUint16(10, 0, true);
      ch.setUint16(12, dosTime, true);
      ch.setUint16(14, dosDate, true);
      ch.setUint32(16, crc, true);
      ch.setUint32(20, data.length, true);
      ch.setUint32(24, data.length, true);
      ch.setUint16(28, nm.length, true);
      ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), nm);
      offset += 30 + nm.length + data.length;
    }
    const cdSize = central.reduce((s, c) => s + c.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, files.length, true);
    end.setUint16(10, files.length, true);
    end.setUint32(12, cdSize, true);
    end.setUint32(16, offset, true);
    const all = [...chunks, ...central, new Uint8Array(end.buffer)];
    const out = new Uint8Array(all.reduce((s, c) => s + c.length, 0));
    let p = 0;
    for (const c of all) {
      out.set(c, p);
      p += c.length;
    }
    return out;
  }

  function b64(s) {
    if (typeof atob === "function") {
      const bin = atob(s);
      const u = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
      return u;
    }
    return new Uint8Array(Buffer.from(s, "base64"));
  }

  // -------------------------------------------------------------- workbook
  // Three documents: the PFD, the PFMEA and the Control Plan (one sheet per process, numbered
  // "Page : 1 of n", "Page : 2 of n", ... in cell P1). The PDF export renumbers them per document.
  function buildWorkbook(userCfg) {
    const cfg = Object.assign({}, DEFAULTS, userCfg);
    let D = cfg.doc;
    if (!D) {
      // No data: a blank workbook with the given number of steps.
      const n = cfg.steps.length || 5;
      D = blankDoc(n, (cfg.steps[0] && cfg.steps[0].pfmeaRows) || 3);
    }
    D = Object.assign({ header: {}, steps: [], revisions: [], controlPlans: [] }, D);
    if (!D.steps.length) throw new Error("Add at least one process step.");
    if (!D.controlPlans.length) D.controlPlans = [{}];

    const st = new StyleBook(T.styles, cfg.inputColor);
    const pfd = buildPFD(st, cfg, D);
    const fmea = buildPFMEA(st, cfg, D);
    // One Control Plan sheet per process: each process of each Control Plan gets its own sheet,
    // with that Control Plan's title block, appendix, amendment history and note.
    // Processes left completely empty are skipped (a Control Plan keeps at least one sheet).
    const filledIn = (o) => o != null && (typeof o === "object" ? Object.values(o).some(filledIn) : String(o).trim() !== "");
    const cpSheets = [];
    D.controlPlans.forEach((cp) => {
      const procs = Array.isArray(cp.procs) && cp.procs.length ? cp.procs
        : D.steps.map((s) => Object.assign({ no: s.no, desc: s.desc, machine: s.machine }, (cp.steps && cp.steps[s.id]) || {}));
      let used = procs.map((p, i) => ({ p, i })).filter(({ p }) => filledIn(Object.assign({}, p, { id: "" })));
      if (!used.length) used = [{ p: procs[0] || {}, i: 0 }];
      used.forEach(({ p }) => {
        // the same process number and name as the sheet before: that process carried on (no title block)
        const key = clean(p.desc) ? (clean(p.no) + "|" + clean(p.desc)).toLowerCase() : null;
        const prev = cpSheets[cpSheets.length - 1];
        const cont = !!(key && prev && prev.key === key);
        const procIndex = cont ? prev.procIndex : prev ? prev.procIndex + 1 : 0;
        cpSheets.push(Object.assign({}, cp, { procs: [p], procIndex, key, cont }));
      });
    });
    // The Control Plan is a document of its own: its sheets are pages 1 of n, 2 of n, ...
    cpSheets.forEach((cp, k) => (cp.contNext = !!(cpSheets[k + 1] && cpSheets[k + 1].cont)));
    const cps = cpSheets.map((cp, k) => buildCP(st, cfg, D, cp, k + 1, k === cpSheets.length - 1, cpSheets.length));

    const names = ["PFD", "PFMEA"].concat(cps.map((c, k) => (k === 0 ? "CONTROL PLAN" : "CONTROL PLAN " + (k + 1))));
    const quote = (n) => "'" + n.replace(/'/g, "''") + "'";
    let defined =
      `<definedName name="_xlnm.Print_Area" localSheetId="0">${quote(names[0])}!$B$2:$P$${pfd.lastRow}</definedName>` +
      `<definedName name="_xlnm.Print_Area" localSheetId="1">${quote(names[1])}!$B$2:$U$${fmea.lastRow}</definedName>` +
      // as in the format: the column headings at the top of every printed PFMEA page
      `<definedName name="_xlnm.Print_Titles" localSheetId="1">${quote(names[1])}!$8:$9</definedName>`;
    cps.forEach((cp, k) => {
      defined += `<definedName name="_xlnm.Print_Area" localSheetId="${2 + k}">${quote(names[2 + k])}!$B$1:$P$${cp.lastRow}</definedName>`;
    });

    const workbook =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      `<workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets>` +
      names.map((n, i) => `<sheet name="${esc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("") +
      `</sheets><definedNames>${defined}</definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`;

    const sheetIds = names.map((n, i) => i + 1);
    const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const wbRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheetIds.map((i) => `<Relationship Id="rId${i}" Type="${R}worksheet" Target="worksheets/sheet${i}.xml"/>`).join("") +
      `<Relationship Id="rId101" Type="${R}styles" Target="styles.xml"/>` +
      `<Relationship Id="rId102" Type="${R}theme" Target="theme/theme1.xml"/>` +
      "</Relationships>";

    const sheetRels = (i) =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}drawing" Target="../drawings/drawing${i}.xml"/>` +
      "</Relationships>";

    const now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
    const core =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      `<dc:title>${esc(clean(D.header.partName) || "PFD, PFMEA, Control Plan")}</dc:title>` +
      `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>` +
      "</cp:coreProperties>";

    const types =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      sheetIds
        .map(
          (i) =>
            `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
            `<Override PartName="/xl/drawings/drawing${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
        )
        .join("") +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      "</Types>";

    const rootRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}officeDocument" Target="xl/workbook.xml"/>` +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      "</Relationships>";

    // Render sheets before styles: rendering is what registers derived styles.
    const sheets = [
      pfd.sheet.render({ st, zoom: 70, selected: true, protect: !!cfg.protect }),
      fmea.sheet.render({ st, zoom: 60, protect: !!cfg.protect }),
    ].concat(cps.map((cp, k) => cp.sheet.render({ st, zoom: 60, firstPageInCell: true, protect: !!cfg.protect })));
    // the format's pictures (logo ...) are locked with the sheet
    const lockPics = (xml) => xml.replace(/<xdr:clientData fLocksWithSheet="0"\/>/g, "<xdr:clientData/>");
    const drawings = [[pfd.drawing, T.drawings.pfd_rels], [lockPics(T.drawings.pfmea), T.drawings.pfmea_rels]].concat(
      cps.map((c, k) => [cpSheets[k].cont ? T.drawings.cp.replace(/<xdr:twoCellAnchor\b[\s\S]*<\/xdr:twoCellAnchor>/, "") : lockPics(T.drawings.cp), T.drawings.cp_rels])
    );

    const enc = new TextEncoder();
    const textParts = [
      ["[Content_Types].xml", types],
      ["_rels/.rels", rootRels],
      ["docProps/core.xml", core],
      ["xl/workbook.xml", workbook],
      ["xl/_rels/workbook.xml.rels", wbRels],
      ["xl/styles.xml", st.render()],
      ["xl/theme/theme1.xml", T.theme],
    ];
    sheets.forEach((xml, k) => {
      const i = k + 1;
      textParts.push(["xl/worksheets/sheet" + i + ".xml", xml]);
      textParts.push(["xl/worksheets/_rels/sheet" + i + ".xml.rels", sheetRels(i)]);
      textParts.push(["xl/drawings/drawing" + i + ".xml", drawings[k][0]]);
      textParts.push(["xl/drawings/_rels/drawing" + i + ".xml.rels", drawings[k][1]]);
    });
    const files = textParts.map(([n, s]) => [n, enc.encode(s)]);
    for (const [name, data] of Object.entries(T.images)) files.push(["xl/media/" + name, b64(data)]);
    return { bytes: zip(files), macros: false, parts: textParts, images: T.images };
  }

  // ------------------------------------------------------------------ HTML export
  // buildHtml(cfg) builds the same workbook as buildWorkbook and turns it into one self-contained
  // web page: every sheet as Excel shows it (column widths, row heights, fonts, fills, borders,
  // merged cells, the logo and the PFD symbols with their flow lines), chosen from a list.
  // Runs in a browser (needs DOMParser).
  const INDEXED = ["000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "000000", "FFFFFF",
    "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080",
    "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF",
    "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC",
    "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966",
    "003300", "333300", "993300", "993366", "333399", "333333"];
  const SCHEME_IX = { lt1: 0, bg1: 0, dk1: 1, tx1: 1, lt2: 2, bg2: 2, dk2: 3, tx2: 3, accent1: 4, accent2: 5, accent3: 6,
    accent4: 7, accent5: 8, accent6: 9, hlink: 10, folHlink: 11 };
  const EMU_PX = 9525;
  const hx = (s) => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

  const xmlDoc = (s) => new DOMParser().parseFromString(s, "application/xml");
  const kids = (el, name) => (el ? Array.from(el.children).filter((k) => k.localName === name) : []);
  const kid = (el, name) => kids(el, name)[0] || null;
  const all = (el, name) => (el ? Array.from(el.getElementsByTagNameNS("*", name)) : []);
  const first = (el, name) => (el ? el.getElementsByTagNameNS("*", name)[0] || null : null);
  const at = (el, n) => (el ? el.getAttribute(n) : null);
  const on = (el) => !!el && !/^(0|false)$/i.test(at(el, "val") || "");
  const colOf = (letters) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const refOf = (ref) => {
    const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref);
    return m ? { c: colOf(m[1]), r: +m[2] } : null;
  };
  const rangeOf = (s) => {
    const [a, b] = s.split(":").map(refOf);
    return { r1: a.r, c1: a.c, r2: (b || a).r, c2: (b || a).c };
  };

  // colours
  function rgbHsl(hex) {
    const n = parseInt(hex, 16), r = (n >> 16 & 255) / 255, g = (n >> 8 & 255) / 255, b = (n & 255) / 255;
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2;
    if (mx === mn) return [0, 0, l];
    const d = mx - mn, s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
    const h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
    return [h / 6, s, l];
  }
  function hslHex(h, s, l) {
    const f = (p, q, t) => {
      t = (t + 1) % 1;
      return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p;
    };
    let r = l, g = l, b = l;
    if (s) {
      const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
      r = f(p, q, h + 1 / 3); g = f(p, q, h); b = f(p, q, h - 1 / 3);
    }
    return [r, g, b].map((v) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, "0")).join("").toUpperCase();
  }
  const lum = (hex, fn) => {
    const [h, s, l] = rgbHsl(hex);
    return hslHex(h, s, Math.min(1, Math.max(0, fn(l))));
  };
  function themeColors(xml) {
    const sc = first(xmlDoc(xml), "clrScheme");
    return ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"].map((n) => {
      const e = first(sc, n), s = first(e, "srgbClr"), y = first(e, "sysClr");
      return s ? at(s, "val") : y ? at(y, "lastClr") || (n === "dk1" ? "000000" : "FFFFFF") : "000000";
    });
  }
  // A colour of styles.xml (<color rgb|theme|indexed tint>).
  function xColor(el, theme, def) {
    if (!el || at(el, "auto") === "1") return def;
    const rgb = at(el, "rgb"), th = at(el, "theme"), ix = at(el, "indexed");
    let hex = rgb ? rgb.slice(-6) : th != null ? theme[+th] : ix != null ? INDEXED[+ix] : null;
    if (!hex) return def;
    const t = parseFloat(at(el, "tint") || "0");
    if (t) hex = lum(hex, (l) => (t < 0 ? l * (1 + t) : l * (1 - t) + t));
    return "#" + hex;
  }
  // A colour of a drawing (<a:solidFill><a:srgbClr|schemeClr|sysClr|prstClr> with lumMod / lumOff).
  function aColor(fill, theme) {
    const c = fill && fill.firstElementChild;
    if (!c) return null;
    let hex = c.localName === "srgbClr" ? at(c, "val")
      : c.localName === "sysClr" ? at(c, "lastClr") || "000000"
      : c.localName === "schemeClr" ? theme[SCHEME_IX[at(c, "val")] != null ? SCHEME_IX[at(c, "val")] : 1]
      : c.localName === "prstClr" ? { black: "000000", white: "FFFFFF", red: "FF0000", blue: "0000FF", green: "008000" }[at(c, "val")] || "000000"
      : null;
    if (!hex) return null;
    const mod = kid(c, "lumMod"), off = kid(c, "lumOff");
    if (mod || off) hex = lum(hex, (l) => l * (mod ? +at(mod, "val") / 100000 : 1) + (off ? +at(off, "val") / 100000 : 0));
    return "#" + hex;
  }

  function readStyles(xml, theme) {
    const d = xmlDoc(xml);
    const fontOf = (f, base) => {
      const o = Object.assign({ b: false, i: false, u: "", strike: false, sz: 11, color: "#000000", name: "Calibri" }, base || {});
      if (kid(f, "b")) o.b = on(kid(f, "b"));
      if (kid(f, "i")) o.i = on(kid(f, "i"));
      if (kid(f, "strike")) o.strike = on(kid(f, "strike"));
      if (kid(f, "u")) o.u = at(kid(f, "u"), "val") === "none" ? "" : at(kid(f, "u"), "val") || "single";
      if (kid(f, "sz")) o.sz = +at(kid(f, "sz"), "val") || o.sz;
      if (kid(f, "color")) o.color = xColor(kid(f, "color"), theme, "#000000");
      const nm = kid(f, "name") || kid(f, "rFont");
      if (nm) o.name = at(nm, "val") || o.name;
      return o;
    };
    const fonts = kids(first(d, "fonts"), "font").map((f) => fontOf(f));
    const fills = kids(first(d, "fills"), "fill").map((f) => {
      const p = kid(f, "patternFill");
      return p && at(p, "patternType") === "solid" ? xColor(kid(p, "fgColor"), theme, null) : null;
    });
    const borders = kids(first(d, "borders"), "border").map((b) => {
      const o = {};
      for (const side of ["left", "right", "top", "bottom"]) {
        const e = kid(b, side), s = at(e, "style");
        o[side] = s && s !== "none" ? { s, c: xColor(kid(e, "color"), theme, "#000000") } : null;
      }
      return o;
    });
    const xfs = kids(first(d, "cellXfs"), "xf").map((x) => {
      const a = kid(x, "alignment");
      return {
        font: fonts[+at(x, "fontId") || 0] || fonts[0], fill: fills[+at(x, "fillId") || 0] || null,
        border: borders[+at(x, "borderId") || 0] || {}, h: at(a, "horizontal") || "general", v: at(a, "vertical") || "bottom",
        wrap: /^(1|true)$/.test(at(a, "wrapText") || ""), rot: +(at(a, "textRotation") || 0), indent: +(at(a, "indent") || 0),
      };
    });
    return { xfs, fontOf };
  }

  function readSheet(xml) {
    const d = xmlDoc(xml);
    const fmt = first(d, "sheetFormatPr");
    const defW = +(at(fmt, "defaultColWidth") || 0) || +(at(fmt, "baseColWidth") || 8) + 0.7109375;
    const defH = +(at(fmt, "defaultRowHeight") || 15);
    const cols = [];
    for (const c of all(d, "col")) {
      for (let i = +at(c, "min"); i <= Math.min(+at(c, "max"), 400); i++) {
        cols[i] = { w: +(at(c, "width") || defW), hidden: at(c, "hidden") === "1", s: at(c, "style") != null ? +at(c, "style") : null };
      }
    }
    const rows = new Map(), cells = new Map();
    let maxR = 0, maxC = 0;
    for (const r of all(d, "row")) {
      const rn = +at(r, "r");
      rows.set(rn, { ht: at(r, "ht") != null ? +at(r, "ht") : null, hidden: at(r, "hidden") === "1",
        s: at(r, "customFormat") === "1" && at(r, "s") != null ? +at(r, "s") : null });
      for (const c of kids(r, "c")) {
        const ref = refOf(at(c, "r"));
        if (!ref) continue;
        cells.set(ref.r + "," + ref.c, { s: +(at(c, "s") || 0), t: at(c, "t"), v: kid(c, "v") ? kid(c, "v").textContent : null,
          f: kid(c, "f") ? kid(c, "f").textContent : null, is: kid(c, "is") });
        maxR = Math.max(maxR, ref.r); maxC = Math.max(maxC, ref.c);
      }
    }
    return { defW, defH, cols, rows, cells, merges: all(d, "mergeCell").map((m) => rangeOf(at(m, "ref"))), maxR, maxC };
  }

  // The text of a cell: [{text, font}] runs, and whether it is a number (right-aligned by default).
  function cellRuns(cell, sh, styles, font) {
    if (!cell) return null;
    if (cell.is) {
      const rs = kids(cell.is, "r");
      if (rs.length) return { runs: rs.map((r) => ({ text: (kid(r, "t") || {}).textContent || "", font: kid(r, "rPr") ? styles.fontOf(kid(r, "rPr"), font) : font })) };
      return { runs: [{ text: all(cell.is, "t").map((t) => t.textContent).join(""), font }] };
    }
    if (cell.v != null) {
      if (cell.t === "b") return { runs: [{ text: cell.v === "1" ? "TRUE" : "FALSE", font }], bool: true };
      if (cell.t === "str" || cell.t === "e" || cell.t === "inlineStr" || cell.t === "s") return { runs: [{ text: cell.v, font }] };
      const n = Number(cell.v);
      return { runs: [{ text: Number.isFinite(n) ? String(+n.toPrecision(11)) : cell.v, font }], num: true };
    }
    if (cell.f) {
      // the PFMEA's RPN: IF(COUNT(a,b,c)=3,a*b*c,"")
      const m = /^IF\(COUNT\(([A-Z]+\d+),([A-Z]+\d+),([A-Z]+\d+)\)=3,\1\*\2\*\3,""\)$/.exec(cell.f.replace(/\$|\s/g, ""));
      if (m) {
        const v = [m[1], m[2], m[3]].map((ref) => {
          const p = refOf(ref), c = sh.cells.get(p.r + "," + p.c);
          return c && c.v != null && !c.t && Number.isFinite(+c.v) ? +c.v : null;
        });
        if (v.every((x) => x !== null)) return { runs: [{ text: String(v[0] * v[1] * v[2]), font }], num: true };
      }
      return null;
    }
    return null;
  }

  const LINE = { hair: [1, "1 1"], thin: [1, ""], medium: [2, ""], thick: [3, ""], double: [1, ""], dotted: [1, "1 2"],
    dashed: [1, "3 2"], dashDot: [1, "4 2 1 2"], dashDotDot: [1, "4 2 1 2 1 2"], mediumDashed: [2, "6 3"],
    mediumDashDot: [2, "6 3 2 3"], mediumDashDotDot: [2, "6 3 2 3 2 3"], slantDashDot: [2, "6 2 2 2"] };
  const WEIGHT = { hair: 1, dotted: 2, dashDotDot: 3, dashDot: 4, dashed: 5, thin: 6, mediumDashDotDot: 7, slantDashDot: 8,
    mediumDashDot: 9, mediumDashed: 10, medium: 11, double: 12, thick: 13 };
  const fontCss = (f) => {
    const fam = /times|cambria|georgia|garamond|book|serif/i.test(f.name) ? "serif" : "sans-serif";
    const deco = [f.u ? "underline" : "", f.strike ? "line-through" : ""].filter(Boolean).join(" ");
    return `font-family:'${f.name.replace(/'/g, "")}',${fam};font-size:${f.sz}pt;color:${f.color}` +
      (f.b ? ";font-weight:bold" : "") + (f.i ? ";font-style:italic" : "") + (deco ? ";text-decoration:" + deco : "") +
      (f.u === "double" ? ";text-decoration-style:double" : "");
  };

  // Preset shapes of the drawings, as an SVG path in a w x h box.
  function shapePath(prst, w, h, adj) {
    const a = (n, def) => (adj[n] != null ? adj[n] : def) / 100000;
    const ss = Math.min(w, h);
    const poly = (pts) => "M" + pts.map(([x, y]) => `${(x * w).toFixed(2)},${(y * h).toFixed(2)}`).join(" L") + " Z";
    const ell = `M0,${h / 2} A${w / 2},${h / 2} 0 1 0 ${w},${h / 2} A${w / 2},${h / 2} 0 1 0 0,${h / 2} Z`;
    switch (prst) {
      case "ellipse": case "flowChartConnector": return ell;
      case "flowChartSummingJunction": case "flowChartOr": {
        const cx = w / 2, cy = h / 2, dx = prst === "flowChartOr" ? w / 2 : (w / 2) * Math.SQRT1_2, dy = prst === "flowChartOr" ? h / 2 : (h / 2) * Math.SQRT1_2;
        return ell + (prst === "flowChartOr" ? ` M${cx - dx},${cy} L${cx + dx},${cy} M${cx},${cy - dy} L${cx},${cy + dy}`
          : ` M${cx - dx},${cy - dy} L${cx + dx},${cy + dy} M${cx + dx},${cy - dy} L${cx - dx},${cy + dy}`);
      }
      case "triangle": return poly([[a("adj", 50000), 0], [1, 1], [0, 1]]);
      case "flowChartExtract": return poly([[0.5, 0], [1, 1], [0, 1]]);
      case "flowChartMerge": return poly([[0, 0], [1, 0], [0.5, 1]]);
      case "flowChartDelay": return `M0,0 H${w / 2} A${w / 2},${h / 2} 0 0 1 ${w / 2},${h} H0 Z`;
      case "pentagon": return poly([[0.5, 0], [1, 0.382], [0.809, 1], [0.191, 1], [0, 0.382]]);
      case "hexagon": return poly([[0.25, 0], [0.75, 0], [1, 0.5], [0.75, 1], [0.25, 1], [0, 0.5]]);
      case "octagon": return poly([[0.29, 0], [0.71, 0], [1, 0.29], [1, 0.71], [0.71, 1], [0.29, 1], [0, 0.71], [0, 0.29]]);
      case "diamond": case "flowChartDecision": return poly([[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]]);
      case "parallelogram": case "flowChartInputOutput": return poly([[0.2, 0], [1, 0], [0.8, 1], [0, 1]]);
      case "homePlate": { const x = (w - ss * a("adj", 50000)) / w; return poly([[0, 0], [x, 0], [1, 0.5], [x, 1], [0, 1]]); }
      case "chevron": { const x = ss * a("adj", 50000) / w; return poly([[0, 0], [1 - x, 0], [1, 0.5], [1 - x, 1], [0, 1], [x, 0.5]]); }
      case "rightArrow": case "leftArrow": {
        const x1 = (w - ss * a("adj2", 50000)) / w, y1 = 0.5 - a("adj1", 50000) / 2, y2 = 0.5 + a("adj1", 50000) / 2;
        const pts = [[0, y1], [x1, y1], [x1, 0], [1, 0.5], [x1, 1], [x1, y2], [0, y2]];
        return poly(prst === "leftArrow" ? pts.map(([x, y]) => [1 - x, y]) : pts);
      }
      case "downArrow": case "upArrow": {
        const y1 = (h - ss * a("adj2", 50000)) / h, x1 = 0.5 - a("adj1", 50000) / 2, x2 = 0.5 + a("adj1", 50000) / 2;
        const pts = [[x1, 0], [x2, 0], [x2, y1], [1, y1], [0.5, 1], [0, y1], [x1, y1]];
        return poly(prst === "upArrow" ? pts.map(([x, y]) => [x, 1 - y]) : pts);
      }
      case "roundRect": case "flowChartAlternateProcess": {
        const r = ss * a("adj", 16667);
        return `M${r},0 H${w - r} A${r},${r} 0 0 1 ${w},${r} V${h - r} A${r},${r} 0 0 1 ${w - r},${h} H${r} A${r},${r} 0 0 1 0,${h - r} V${r} A${r},${r} 0 0 1 ${r},0 Z`;
      }
      case "line": case "straightConnector1": return `M0,0 L${w},${h}`;
      case "bentConnector2": return `M0,0 H${w} V${h}`;
      case "bentConnector3": { const x = w * a("adj1", 50000); return `M0,0 H${x} V${h} H${w}`; }
      case "bentConnector4": return `M0,0 H${w * a("adj1", 50000)} V${h * a("adj2", 50000)} H${w} V${h}`;
      case "bentConnector5": return `M0,0 H${w * a("adj1", 50000)} V${h * a("adj2", 50000)} H${w * a("adj3", 50000)} V${h} H${w}`;
      default: return `M0,0 H${w} V${h} H0 Z`;
    }
  }

  // One sheet as positioned HTML (cells) and SVG (borders, pictures, shapes).
  function sheetHtml(sh, styles, area, drawing, theme, images, css) {
    const px = (w) => Math.trunc(((256 * w + Math.trunc(128 / 7)) / 256) * 7);
    const colW = (c) => { const k = sh.cols[c]; return k ? (k.hidden ? 0 : px(k.w)) : px(sh.defW); };
    const rowH = (r) => { const k = sh.rows.get(r); return k && k.hidden ? 0 : Math.round((k && k.ht != null ? k.ht : sh.defH) * 4 / 3); };
    const X = [0, 0], Y = [0, 0];   // X[c] = left of column c (1-based), Y[r] = top of row r
    const colX = (c) => { while (X.length <= c) X.push(X[X.length - 1] + colW(X.length - 1)); return X[c]; };
    const rowY = (r) => { while (Y.length <= r) Y.push(Y[Y.length - 1] + rowH(Y.length - 1)); return Y[r]; };
    const { r1: R1, c1: C1, r2: R2, c2: C2 } = area;
    const ox = colX(C1), oy = rowY(R1);
    const W = colX(C2 + 1) - ox, H = rowY(R2 + 1) - oy;
    const cls = (prefix, style) => {
      if (!css.map.has(style)) { css.map.set(style, prefix + css.map.size); css.rules.push(`.${prefix}${css.map.size - 1}{${style}}`); }
      return css.map.get(style);
    };

    // merged ranges
    const mergeAt = new Map(), covered = new Set();
    for (const m of sh.merges) {
      mergeAt.set(m.r1 + "," + m.c1, m);
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(r + "," + c);
    }
    const styleAt = (r, c, merge) => {
      const cell = sh.cells.get(r + "," + c);
      if (cell) return styles.xfs[cell.s] || styles.xfs[0];
      if (merge) { const tl = sh.cells.get(merge.r1 + "," + merge.c1); if (tl) return styles.xfs[tl.s] || styles.xfs[0]; }
      const row = sh.rows.get(r), col = sh.cols[c];
      const s = row && row.s != null ? row.s : col && col.s != null ? col.s : 0;
      return styles.xfs[s] || styles.xfs[0];
    };
    const hasText = (r, c) => { const cell = sh.cells.get(r + "," + c); return !!(cell && (cell.v != null || cell.f || (cell.is && cell.is.textContent))); };

    const edges = new Map();   // "h|r|c" (top of row r, column c) or "v|r|c" (left of column c, row r) -> {s, c}
    const edge = (key, b) => {
      if (!b) return;
      const old = edges.get(key);
      if (!old || (WEIGHT[b.s] || 0) > (WEIGHT[old.s] || 0)) edges.set(key, b);
    };
    let fills = "", texts = "";
    for (let r = R1; r <= R2; r++) {
      for (let c = C1; c <= C2; c++) {
        const key = r + "," + c;
        if (covered.has(key)) continue;
        const m = mergeAt.get(key);
        const r2 = m ? Math.min(m.r2, R2) : r, c2 = m ? Math.min(m.c2, C2) : c;
        const x = colX(c) - ox, y = rowY(r) - oy, w = colX(c2 + 1) - colX(c), h = rowY(r2 + 1) - rowY(r);
        if (w <= 0 || h <= 0) continue;
        const xf = styleAt(r, c, m);
        // borders on the outside of the cell (or merged range)
        for (let cc = c; cc <= c2; cc++) {
          edge(`h|${r}|${cc}`, styleAt(r, cc, m).border.top);
          edge(`h|${r2 + 1}|${cc}`, styleAt(r2, cc, m).border.bottom);
        }
        for (let rr = r; rr <= r2; rr++) {
          edge(`v|${rr}|${c}`, styleAt(rr, c, m).border.left);
          edge(`v|${rr}|${c2 + 1}`, styleAt(rr, c2, m).border.right);
        }
        const pos = `left:${x}px;top:${y}px;width:${w}px;height:${h}px`;
        if (xf.fill) fills += `<div class="b ${cls("f", "background:" + xf.fill)}" style="${pos}"></div>`;
        const val = cellRuns(sh.cells.get(key), sh, styles, xf.font);
        if (!val || !val.runs.some((t) => t.text !== "")) continue;
        let hor = xf.h === "general" ? (val.num ? "right" : val.bool ? "center" : "left") : xf.h;
        if (hor === "centerContinuous" || hor === "distributed") hor = "center";
        if (hor === "fill") hor = "left";
        const ver = { top: "flex-start", center: "center", justify: "center", distributed: "center" }[xf.v] || "flex-end";
        const rot = xf.rot;
        // text that is not wrapped runs on into empty neighbours, as in Excel
        const free = (dir) => { const cc = dir > 0 ? c2 + 1 : c - 1; return cc >= C1 && cc <= C2 && !hasText(r, cc) && !covered.has(r + "," + cc) && !mergeAt.has(r + "," + cc); };
        const spill = !xf.wrap && !rot && (hor === "left" ? free(1) : hor === "right" ? free(-1) : hor === "center" ? free(1) && free(-1) : false);
        const box = [fontCss(xf.font), `justify-content:${ver}`, `text-align:${hor === "justify" ? "justify" : hor}`,
          `align-items:${rot ? "center" : xf.wrap || hor === "justify" ? "stretch" : { left: "flex-start", center: "center", right: "flex-end" }[hor] || "flex-start"}`,
          `white-space:${xf.wrap ? "pre-wrap" : "pre"}`, spill ? "overflow:visible" : "overflow:hidden",
          xf.indent ? (hor === "right" ? "padding-right:" : "padding-left:") + (3 + xf.indent * 9) + "px" : ""].filter(Boolean).join(";");
        const rotCss = rot === 90 ? "writing-mode:vertical-rl;transform:rotate(180deg)" : rot === 180 ? "writing-mode:vertical-rl"
          : rot === 255 ? "writing-mode:vertical-rl;text-orientation:upright" : rot ? `transform:rotate(${rot > 90 ? rot - 90 : -rot}deg)` : "";
        const runs = val.runs.map((t) => {
          const text = hx(xf.wrap || rot ? t.text : t.text.replace(/\r?\n/g, " "));
          return t.font === xf.font ? text : `<span class="${cls("r", fontCss(t.font))}">${text}</span>`;
        }).join("");
        texts += `<div class="t ${cls("t", box)}" style="${pos}"><span${rotCss ? ` class="${cls("q", rotCss)}"` : ""}>${runs}</span></div>`;
      }
    }

    // borders: one path per line style and colour
    const paths = new Map();
    const add = (b, d) => { const k = b.s + "|" + b.c; paths.set(k, (paths.get(k) || "") + d); };
    for (const [k, b] of edges) {
      const [dir, rs, cs] = k.split("|"), r = +rs, c = +cs;
      const [lw] = LINE[b.s] || LINE.thin, o = lw % 2 ? 0.5 : 0;
      if (dir === "h") {
        if (r < R1 || r > R2 + 1 || c < C1 || c > C2) continue;
        const y = rowY(r) - oy + o, x1 = colX(c) - ox, x2 = colX(c + 1) - ox;
        add(b, b.s === "double" ? `M${x1},${y - 1}H${x2}M${x1},${y + 1}H${x2}` : `M${x1},${y}H${x2}`);
      } else {
        if (c < C1 || c > C2 + 1 || r < R1 || r > R2) continue;
        const x = colX(c) - ox + o, y1 = rowY(r) - oy, y2 = rowY(r + 1) - oy;
        add(b, b.s === "double" ? `M${x - 1},${y1}V${y2}M${x + 1},${y1}V${y2}` : `M${x},${y1}V${y2}`);
      }
    }
    let lines = "";
    for (const [k, d] of paths) {
      const [s, color] = k.split("|"), [lw, dash] = LINE[s] || LINE.thin;
      lines += `<path d="${d}" stroke="${color}" stroke-width="${lw}"${dash ? ` stroke-dasharray="${dash}"` : ""} fill="none" shape-rendering="crispEdges"/>`;
    }

    // drawings: pictures, shapes, connectors
    let draw = "";
    const markers = new Set();
    if (drawing) {
      const d = xmlDoc(drawing.xml);
      const pt = (el) => {
        if (!el) return null;
        const v = (n) => +((kid(el, n) || {}).textContent || 0);
        return { x: colX(v("col") + 1) + v("colOff") / EMU_PX - ox, y: rowY(v("row") + 1) + v("rowOff") / EMU_PX - oy };
      };
      for (const a of Array.from(d.documentElement.children)) {
        let x1, y1, x2, y2;
        if (a.localName === "twoCellAnchor") {
          const p = pt(kid(a, "from")), q = pt(kid(a, "to"));
          if (!p || !q) continue;
          [x1, y1, x2, y2] = [p.x, p.y, q.x, q.y];
        } else if (a.localName === "oneCellAnchor" || a.localName === "absoluteAnchor") {
          const p = a.localName === "oneCellAnchor" ? pt(kid(a, "from"))
            : { x: +at(kid(a, "pos"), "x") / EMU_PX - ox, y: +at(kid(a, "pos"), "y") / EMU_PX - oy };
          const e = kid(a, "ext");
          if (!p || !e) continue;
          [x1, y1, x2, y2] = [p.x, p.y, p.x + +at(e, "cx") / EMU_PX, p.y + +at(e, "cy") / EMU_PX];
        } else continue;
        const obj = Array.from(a.children).find((k) => ["sp", "pic", "cxnSp", "grpSp"].includes(k.localName));
        if (!obj) continue;
        if (obj.localName !== "grpSp") { drawObj(obj, x1, y1, x2, y2, true); continue; }
        // a group: its shapes are placed by their own xfrm inside the group's child box
        const gx = first(kid(obj, "grpSpPr"), "xfrm"), co = kid(gx, "chOff"), ce = kid(gx, "chExt");
        if (!co || !ce || !+at(ce, "cx") || !+at(ce, "cy")) continue;
        const kx = (x2 - x1) / +at(ce, "cx"), ky = (y2 - y1) / +at(ce, "cy");
        for (const ch of Array.from(obj.children).filter((k) => ["sp", "pic", "cxnSp"].includes(k.localName))) {
          const cxf = first(ch, "xfrm"), off = kid(cxf, "off"), ext = kid(cxf, "ext");
          if (!off || !ext) continue;
          const cx1 = x1 + (+at(off, "x") - +at(co, "x")) * kx, cy1 = y1 + (+at(off, "y") - +at(co, "y")) * ky;
          drawObj(ch, cx1, cy1, cx1 + +at(ext, "cx") * kx, cy1 + +at(ext, "cy") * ky, false);
        }
      }
    }
    // One shape, picture or connector in the box x1,y1 - x2,y2. An anchor's box is what is seen: for a
    // shape turned by about 90 or 270 degrees its own box is that box turned back (width and height swapped).
    function drawObj(obj, x1, y1, x2, y2, seen) {
      {
        const spPr = kid(obj, "spPr"), xfrm = kid(spPr, "xfrm");
        const rot = +(at(xfrm, "rot") || 0) / 60000, flipH = at(xfrm, "flipH") === "1", flipV = at(xfrm, "flipV") === "1";
        const turned = seen && ((rot % 180 + 180) % 180) >= 45 && ((rot % 180 + 180) % 180) < 135;
        let w = Math.max(0, x2 - x1), h = Math.max(0, y2 - y1);
        if (turned) {
          const cx = (x1 + x2) / 2, cy = (y1 + y2) / 2;
          [w, h] = [h, w];
          x1 = cx - w / 2; y1 = cy - h / 2;
        }
        const tf = `translate(${x1.toFixed(2)},${y1.toFixed(2)})` + (rot ? ` rotate(${rot},${w / 2},${h / 2})` : "") +
          (flipH || flipV ? ` translate(${flipH ? w : 0},${flipV ? h : 0}) scale(${flipH ? -1 : 1},${flipV ? -1 : 1})` : "");
        if (obj.localName === "pic") {
          const blip = first(obj, "blip"), id = blip && (at(blip, "r:embed") || blip.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed"));
          const name = id && drawing.rels[id] && drawing.rels[id].split("/").pop();
          if (name && images[name]) draw += `<image data-img="${hx(name)}" transform="${tf}" width="${w.toFixed(2)}" height="${h.toFixed(2)}" preserveAspectRatio="none"/>`;
          return;
        }
        const geom = kid(spPr, "prstGeom"), prst = geom ? at(geom, "prst") : "rect";
        const adj = {};
        for (const g of all(geom, "gd")) { const m = /val\s+(-?\d+)/.exec(at(g, "fmla") || ""); if (m) adj[at(g, "name")] = +m[1]; }
        const style = kid(obj, "style");
        let fill = obj.localName === "cxnSp" ? null : kid(spPr, "noFill") ? null : kid(spPr, "solidFill") ? aColor(kid(spPr, "solidFill"), theme)
          : kid(spPr, "gradFill") ? aColor(first(kid(spPr, "gradFill"), "gs"), theme)
          : style && +at(kid(style, "fillRef"), "idx") > 0 ? aColor(kid(style, "fillRef"), theme) : null;
        // a sharp circular gradient (Operation & Inspection): the outer colour fills the shape, the inner one an ellipse in it
        const grad = kid(spPr, "gradFill"), stops = grad && at(kid(grad, "path"), "path") === "circle" ? all(grad, "gs") : [];
        const ring = obj.localName !== "cxnSp" && stops.length > 2 ? { inner: aColor(stops[0], theme), outer: aColor(stops[stops.length - 1], theme) } : null;
        if (ring) fill = ring.outer;
        const ln = kid(spPr, "ln");
        let stroke = ln && kid(ln, "noFill") ? null : ln && kid(ln, "solidFill") ? aColor(kid(ln, "solidFill"), theme)
          : style && +at(kid(style, "lnRef"), "idx") > 0 ? aColor(kid(style, "lnRef"), theme) : null;
        const sw = ln && at(ln, "w") ? Math.max(0.5, +at(ln, "w") / EMU_PX) : 1;
        const dashV = at(kid(ln, "prstDash"), "val");
        const dash = { dash: [4, 3], sysDash: [3, 1], dot: [1, 1], sysDot: [1, 1], lgDash: [8, 3], dashDot: [4, 3, 1, 3], sysDashDot: [3, 1, 1, 1] }[dashV];
        const mk = (end) => {
          const e = kid(ln, end), t = at(e, "type");
          if (!e || !t || t === "none" || !stroke) return "";
          const id = "m" + stroke.slice(1) + "_" + t;
          markers.add(id + "|" + stroke + "|" + t);
          return ` marker-${end === "tailEnd" ? "end" : "start"}="url(#${id})"`;
        };
        const dPath = shapePath(prst, w, h, adj);
        draw += `<g transform="${tf}"><path d="${dPath}" fill="${fill || "none"}" stroke="${stroke || "none"}" stroke-width="${sw.toFixed(2)}"` +
          (dash ? ` stroke-dasharray="${dash.map((n) => (n * sw).toFixed(1)).join(" ")}"` : "") + ` stroke-linejoin="miter"${mk("headEnd")}${mk("tailEnd")}/>`;
        if (ring) draw += `<ellipse cx="${(w / 2).toFixed(2)}" cy="${(h / 2).toFixed(2)}" rx="${(w / 2).toFixed(2)}" ry="${(h / 2).toFixed(2)}" fill="${ring.inner}" stroke="#000000" stroke-width="${sw.toFixed(2)}"/>`;
        // text in a shape
        const tx = kid(obj, "txBody");
        const paras = all(tx, "p").map((p) => all(p, "t").map((t) => t.textContent).join(""));
        if (paras.some((p) => p.trim())) {
          const body = kid(tx, "bodyPr"), rPr = first(tx, "rPr") || first(tx, "defRPr") || first(tx, "endParaRPr");
          const sz = rPr && at(rPr, "sz") ? +at(rPr, "sz") / 100 : 11;
          const color = aColor(first(rPr, "solidFill"), theme) || "#000000";
          const ins = (n, def) => (at(body, n) != null ? +at(body, n) : def) / EMU_PX;
          const anchor = { t: "flex-start", b: "flex-end" }[at(body, "anchor")] || "center";
          const algn = { ctr: "center", r: "right", just: "justify" }[at(first(tx, "pPr"), "algn")] || "left";
          draw += `<foreignObject width="${w.toFixed(2)}" height="${h.toFixed(2)}"><div xmlns="http://www.w3.org/1999/xhtml" style="box-sizing:border-box;width:100%;height:100%;display:flex;flex-direction:column;justify-content:${anchor};` +
            `padding:${ins("tIns", 45720)}px ${ins("rIns", 91440)}px ${ins("bIns", 45720)}px ${ins("lIns", 91440)}px;font:${sz}pt Calibri,sans-serif;color:${color};text-align:${algn};white-space:pre-wrap;line-height:1.15">` +
            paras.map(hx).join("<br>") + `</div></foreignObject>`;
        }
        draw += "</g>";
      }
    }
    const defs = [...markers].map((m) => {
      const [id, color, type] = m.split("|");
      return `<marker id="${id}" viewBox="0 0 10 10" refX="${type === "arrow" ? 9 : 8}" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse">` +
        (type === "arrow" ? `<path d="M0,0 L10,5 L0,10" fill="none" stroke="${color}" stroke-width="1.5"/>` : type === "oval" ? `<circle cx="5" cy="5" r="4" fill="${color}"/>`
          : `<path d="M0,0 L10,5 L0,10 Z" fill="${color}"/>`) + `</marker>`;
    }).join("");
    return { W, H, html: `<div class="lay">${fills}</div><div class="lay">${texts}</div>` +
      `<svg class="lay" width="${W}" height="${H}" xmlns="http://www.w3.org/2000/svg">${lines}</svg>` +
      `<svg class="lay" width="${W}" height="${H}" xmlns="http://www.w3.org/2000/svg"><defs>${defs}</defs>${draw}</svg>` };
  }

  function buildHtml(userCfg) {
    if (typeof DOMParser === "undefined") throw new Error("The web page export needs a browser.");
    const cfg = Object.assign({}, userCfg);
    const wb = buildWorkbook(cfg);
    const parts = new Map(wb.parts);
    const relsOf = (path) => {
      const dir = path.replace(/[^/]*$/, ""), relPath = dir + "_rels/" + path.split("/").pop() + ".rels";
      const out = {};
      if (!parts.has(relPath)) return out;
      for (const r of all(xmlDoc(parts.get(relPath)), "Relationship")) {
        const t = at(r, "Target");
        out[at(r, "Id")] = t.startsWith("/") ? t.slice(1) : new URL(t, "http://x/" + dir).pathname.slice(1);
      }
      return out;
    };
    const theme = themeColors(parts.get("xl/theme/theme1.xml"));
    const styles = readStyles(parts.get("xl/styles.xml"), theme);
    const wbx = xmlDoc(parts.get("xl/workbook.xml"));
    const wbRels = relsOf("xl/workbook.xml");
    const areas = {};
    for (const n of all(wbx, "definedName")) {
      if (at(n, "name") !== "_xlnm.Print_Area") continue;
      const m = /!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)/.exec(n.textContent);
      if (m) areas[at(n, "localSheetId")] = { c1: colOf(m[1]), r1: +m[2], c2: colOf(m[3]), r2: +m[4] };
    }
    const css = { map: new Map(), rules: [] };
    const sheets = all(wbx, "sheet").map((s, k) => {
      const id = at(s, "r:id") || s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
      const path = wbRels[id];
      const sh = readSheet(parts.get(path));
      const area = areas[k] || { r1: 1, c1: 1, r2: Math.max(1, sh.maxR), c2: Math.max(1, sh.maxC) };
      const sRels = relsOf(path);
      const dPath = Object.values(sRels).find((t) => /drawings\/[^/]+\.xml$/.test(t));
      const drawing = dPath && parts.has(dPath) ? { xml: parts.get(dPath), rels: relsOf(dPath) } : null;
      return Object.assign({ name: at(s, "name") }, sheetHtml(sh, styles, area, drawing, theme, wb.images, css));
    });

    const title = cfg.title || "PFD, PFMEA, Control Plan";
    const used = {};
    for (const s of sheets) for (const m of s.html.matchAll(/data-img="([^"]+)"/g)) used[m[1]] = true;
    const imgs = {};
    for (const n of Object.keys(used)) {
      const ext = n.split(".").pop().toLowerCase();
      imgs[n] = `data:image/${ext === "jpg" ? "jpeg" : ext};base64,` + wb.images[n];
    }
    const sub = [cfg.subtitle, cfg.savedAt ? "Saved " + cfg.savedAt : ""].filter(Boolean).join(" · ");
    return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${hx(title)}</title>
<style>
  * { box-sizing: border-box; }
  body { margin: 0; background: #d9dde2; font: 14px "Segoe UI", system-ui, sans-serif; color: #1d232b; }
  .bar { position: sticky; top: 0; z-index: 5; display: flex; flex-wrap: wrap; gap: 10px 16px; align-items: center; padding: 9px 16px;
    background: #1f3f66; color: #fff; box-shadow: 0 1px 6px rgba(0,0,0,.25); }
  .bar .name { display: flex; flex-direction: column; margin-right: auto; }
  .bar .name b { font-size: 15px; }
  .bar .name small { opacity: .8; }
  .bar label { display: flex; gap: 6px; align-items: center; }
  .bar select, .bar button { font: inherit; padding: 5px 10px; border-radius: 6px; border: 1px solid #9fb3cc; background: #fff; color: #1d232b; }
  .bar select#pick { min-width: 220px; font-weight: 600; }
  .bar button { cursor: pointer; }
  .bar button:disabled { opacity: .5; cursor: default; }
  .stage { padding: 18px; overflow: auto; }
  .sheet { display: none; }
  .sheet.on { display: block; }
  .zw { margin: 0 auto; position: relative; }
  .paper { position: absolute; left: 0; top: 0; background: #fff; box-shadow: 0 2px 12px rgba(0,0,0,.25); transform-origin: 0 0; overflow: hidden; }
  .lay { position: absolute; left: 0; top: 0; }
  svg.lay { overflow: visible; pointer-events: none; }
  .b, .t { position: absolute; }
  .t { display: flex; flex-direction: column; padding: 0 3px; line-height: 1.2; }
  @media print {
    body { background: #fff; }
    .bar { display: none; }
    .stage { padding: 0; overflow: visible; }
    .paper { box-shadow: none; }
  }
  ${css.rules.join("\n  ")}
</style>
</head>
<body>
<div class="bar">
  <div class="name"><b>${hx(title)}</b>${sub ? `<small>${hx(sub)}</small>` : ""}</div>
  <button type="button" id="prev" title="Previous sheet">&#9664;</button>
  <label>Sheet <select id="pick">${sheets.map((s, k) => `<option value="${k}">${hx(s.name)}</option>`).join("")}</select></label>
  <button type="button" id="next" title="Next sheet">&#9654;</button>
  <label>Zoom <select id="zoom"><option value="fit">Fit to width</option>${[50, 75, 100, 125, 150, 200].map((z) => `<option value="${z / 100}">${z}%</option>`).join("")}</select></label>
</div>
<div class="stage" id="stage">
${sheets.map((s, k) => `<section class="sheet" data-w="${s.W}" data-h="${s.H}" aria-label="${hx(s.name)}"><div class="zw"><div class="paper" style="width:${s.W}px;height:${s.H}px">${s.html}</div></div></section>`).join("\n")}
</div>
<script>
(function () {
  var IMG = ${JSON.stringify(imgs)};
  document.querySelectorAll("[data-img]").forEach(function (e) { e.setAttribute("href", IMG[e.getAttribute("data-img")]); });
  var pick = document.getElementById("pick"), zoom = document.getElementById("zoom"), stage = document.getElementById("stage");
  var sheets = document.querySelectorAll(".sheet");
  function fit() {
    var s = sheets[+pick.value], w = +s.getAttribute("data-w"), h = +s.getAttribute("data-h");
    var z = zoom.value === "fit" ? Math.min(1.5, Math.max(0.2, (stage.clientWidth - 36) / w)) : +zoom.value;
    var zw = s.querySelector(".zw"), paper = s.querySelector(".paper");
    paper.style.transform = "scale(" + z + ")";
    zw.style.width = Math.ceil(w * z) + "px";
    zw.style.height = Math.ceil(h * z) + "px";
  }
  function show() {
    var k = +pick.value;
    sheets.forEach(function (s, i) { s.classList.toggle("on", i === k); });
    document.getElementById("prev").disabled = k === 0;
    document.getElementById("next").disabled = k === sheets.length - 1;
    fit();
    try { history.replaceState(null, "", "#" + encodeURIComponent(pick.options[k].text)); } catch (e) {}
  }
  var want = decodeURIComponent(location.hash.slice(1));
  for (var i = 0; i < pick.options.length; i++) if (pick.options[i].text === want) pick.value = String(i);
  pick.addEventListener("change", show);
  zoom.addEventListener("change", fit);
  document.getElementById("prev").addEventListener("click", function () { pick.value = String(Math.max(0, +pick.value - 1)); show(); });
  document.getElementById("next").addEventListener("click", function () { pick.value = String(Math.min(sheets.length - 1, +pick.value + 1)); show(); });
  window.addEventListener("resize", fit);
  show();
})();
</script>
</body>
</html>
`;
  }

  // ------------------------------------------------------------ import an Excel file
  // Reads an .xlsx / .xlsm (the user's existing PFD, PFMEA and Control Plan sheets, in this format or a
  // similar one) and returns what the website can use:
  //   { header: {...}, steps: [...] | null, fmeaProcs: [...] | null, cps: [{cp: {...}, procs: [...]}] | null,
  //     report: [{sheet, section, row, columns: [{col, label, field}], missing: [field], counts}], skipped: [sheet] }
  // Each sheet's heading row is found by its column names; columns whose names are not recognised are left
  // out (the website's columns that are not in the file stay empty). Processes are the merged process
  // number / name cells; other merged cells become the website's merged cells. Process Flow symbols are
  // read from the shapes' columns (F storage ... M rejection, as in the format).

  const IMPORT_FIELDS = {
    pfd: [
      ["no", (n) => /\b(process step|step no|op no|operation no|process no)\b|^step$|^s ?no$|^sl ?no$/.test(n)],
      ["desc", (n) => /process desc|operation|description|^process$/.test(n)],
      ["machine", (n) => /machine|facility|equipment/.test(n)],
      ["variation", (n) => /variation|source/.test(n)],
      ["productChar", (n) => /product char/.test(n)],
      ["processChar", (n) => /process char/.test(n)],
    ],
    pfmea: [
      ["proc", (n) => /process (description|name|step|no|number)|^process$|^operation/.test(n)],
      ["sl", (n, c) => /^(sl|slno|sno|srno|sn|serialno|itemno)$/.test(c)],
      ["fn", (n) => /function|requirement/.test(n)],
      ["mode", (n) => /failure mode|^mode/.test(n)],
      ["effect", (n) => /effect/.test(n)],
      ["cause", (n) => /cause|mechanism/.test(n)],
      ["prevention", (n) => /prevent/.test(n)],
      ["detection", (n) => /(control|current).*detect|detection control/.test(n)],
      ["cls", (n) => /^class|classification|^spl|special/.test(n)],
      ["action", (n) => /recommend/.test(n)],
      ["resp", (n) => /respons|target/.test(n)],
      ["taken", (n) => /taken/.test(n)],
      ["rpn", (n, c) => /rpn$/.test(c)],
      ["sev", (n, c) => /(^|results?)(sev|severity|s)$/.test(c) || /sev$/.test(c)],
      ["occ", (n, c) => /(^|results?)(occ|occurrence|occurence|o)$/.test(c) || /occ$/.test(c)],
      ["det", (n, c) => /(^|results?)(det|detection|d)$/.test(c) || /det$/.test(c)],
    ],
    cp: [
      ["no", (n) => /process no|process number|op no|operation no|process step|^process$/.test(n)],
      ["desc", (n) => /process name|operation desc|description|^operation$/.test(n)],
      ["machine", (n) => /machine|device|jig|tool|facility/.test(n)],
      ["sl", (n, c) => /^(sl|slno|sno|srno|sn|serialno|no)$/.test(c)],
      ["productChar", (n) => /product char|^characteristic|^product$/.test(n)],
      ["cls", (n) => /spl|special|class/.test(n)],
      ["spec", (n) => /specification|tolerance/.test(n)],
      ["control", (n) => /control method/.test(n)],
      ["method", (n) => /evaluation|measurement|^methods?$|instrument|gauge|gage/.test(n)],
      ["lc", (n) => /least count|resolution/.test(n)],
      ["size", (n) => /size|^sample$/.test(n)],
      ["freq", (n) => /freq/.test(n)],
      ["poka", (n) => /poka|mistake|error proof/.test(n)],
      ["resp", (n) => /^resp|responsib/.test(n)],
      ["reaction", (n) => /reaction/.test(n)],
    ],
  };
  // fields that say which section a heading row belongs to
  const IMPORT_KEYS = { pfd: ["desc", "variation", "processChar", "productChar", "machine"],
    pfmea: ["mode", "effect", "cause", "prevention", "detection", "fn"], cp: ["productChar", "spec", "lc", "reaction", "poka", "control", "method"] };
  const MERGEABLE = { pfmea: ["sl", "fn", "mode", "effect", "sev", "cls", "cause", "occ", "prevention", "detection", "det", "rpn", "action", "resp", "taken", "s", "o", "d", "rpn2"],
    cp: ["sl", "productChar", "cls", "spec", "method", "lc", "size", "freq", "poka", "control", "resp"] };
  const GROUP_FIELDS = { pfd: ["no", "desc"], pfmea: ["proc"], cp: ["no", "desc", "machine", "reaction"] };

  const normLabel = (s) => String(s || "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
  const xmlText = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (m, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (m, d) => String.fromCodePoint(+d))
    .replace(/&amp;/g, "&").replace(/_x000D_/g, "").replace(/\r\n?/g, "\n");
  const cellRef = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return m ? { c: colNum(m[1]), r: +m[2] } : null; };

  // ZIP -> {name: Uint8Array}; stored and deflated entries (DecompressionStream, as in every current browser)
  async function unzip(buf) {
    const u8 = new Uint8Array(buf), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error("this is not an .xlsx file (save it in Excel as “Excel Workbook (*.xlsx)” first)");
    const n = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const out = {}, dec = new TextDecoder();
    for (let k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true), name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
      p += 46 + nlen + xlen + clen;
      if (!/\.(xml|rels)$/i.test(name)) continue;
      const start = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true);
      const data = u8.subarray(start, start + csize);
      if (method === 0) out[name] = data;
      else if (method === 8) {
        if (typeof DecompressionStream === "undefined") throw new Error("this browser cannot read compressed files; use a current Edge or Chrome");
        const ds = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
        out[name] = new Uint8Array(await new Response(ds).arrayBuffer());
      }
    }
    return out;
  }

  // the workbook's sheets in order: {name, cells: Map("r,c" -> text), merges, shapes, maxRow, maxCol}
  async function readXlsx(buf) {
    const files = await unzip(buf), dec = new TextDecoder();
    const txt = (name) => (files[name] ? dec.decode(files[name]) : "");
    const rels = (name) => {
      const out = {}, base = name.replace(/[^/]+$/, ""), x = txt(name.replace(/([^/]+)$/, "_rels/$1.rels"));
      for (const m of x.matchAll(/<Relationship\b[^>]*>/g)) {
        const id = /\bId="([^"]+)"/.exec(m[0]), t = /\bTarget="([^"]+)"/.exec(m[0]);
        if (!id || !t) continue;
        let target = t[1].startsWith("/") ? t[1].slice(1) : base + t[1];
        const parts = [];
        target.split("/").forEach((s) => { if (s === "..") parts.pop(); else if (s !== ".") parts.push(s); });
        out[id[1]] = parts.join("/");
      }
      return out;
    };
    const shared = [];
    for (const m of txt("xl/sharedStrings.xml").matchAll(/<si>([\s\S]*?)<\/si>/g)) {
      const body = m[1].replace(/<rPh\b[\s\S]*?<\/rPh>/g, "");
      shared.push(xmlText([...body.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((t) => t[1]).join("")));
    }
    const wbx = txt("xl/workbook.xml"), wrels = rels("xl/workbook.xml"), sheets = [];
    for (const m of wbx.matchAll(/<sheet\b[^>]*>/g)) {
      const name = /\bname="([^"]*)"/.exec(m[0]), rid = /\br:id="([^"]+)"/.exec(m[0]);
      const state = /\bstate="([^"]+)"/.exec(m[0]);
      if (!name || !rid || !wrels[rid[1]] || (state && state[1] !== "visible")) continue;
      const path = wrels[rid[1]], x = txt(path);
      if (!x) continue;
      const cells = new Map();
      let maxRow = 0, maxCol = 0;
      for (const c of x.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const ref = /\br="([A-Z]+\d+)"/.exec(c[1]), body = c[2] || "";
        if (!ref) continue;
        const t = (/\bt="([^"]+)"/.exec(c[1]) || [])[1];
        let v = "";
        if (t === "inlineStr") v = xmlText([...body.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((q) => q[1]).join(""));
        else {
          const vv = /<v>([\s\S]*?)<\/v>/.exec(body);
          if (vv) v = t === "s" ? shared[+vv[1]] || "" : t === "b" ? (vv[1] === "1" ? "TRUE" : "FALSE") : t === "e" ? "" : xmlText(vv[1]);
          // numbers as Excel shows them: 0.30000000000000004 -> 0.3, 2.0000000000000001E-4 -> 0.0002
          if (!t && /^-?\d+(\.\d+)?(E[-+]?\d+)?$/i.test(v) && (/E/i.test(v) || /\.\d{9,}$/.test(v))) {
            const n = +(+v).toPrecision(10);
            v = Math.abs(n) >= 1e-6 || n === 0 ? n.toFixed(12).replace(/\.?0+$/, "") : String(n);
          }
        }
        v = String(v).replace(/\u00a0/g, " ");
        if (!v.trim()) continue;
        const rc = cellRef(ref[1]);
        cells.set(rc.r + "," + rc.c, v);
        maxRow = Math.max(maxRow, rc.r); maxCol = Math.max(maxCol, rc.c);
      }
      const merges = [];
      for (const mm of x.matchAll(/<mergeCell\b[^>]*\bref="([A-Z]+\d+):([A-Z]+\d+)"/g)) {
        const a = cellRef(mm[1]), b = cellRef(mm[2]);
        if (a && b) merges.push({ r1: a.r, c1: a.c, r2: b.r, c2: b.c });
      }
      // shapes (Process Flow symbols): the column and row they start in (1-based), connectors and pictures left out
      const shapes = [], srels = rels(path);
      for (const d of x.matchAll(/<drawing\b[^>]*r:id="([^"]+)"/g)) {
        const dx = txt(srels[d[1]] || "");
        for (const a of dx.matchAll(/<xdr:(twoCellAnchor|oneCellAnchor)\b[^>]*>([\s\S]*?)<\/xdr:\1>/g)) {
          const body = a[2];
          if (!/^\s*<xdr:from>[\s\S]*?<\/xdr:from>(?:\s*<xdr:to>[\s\S]*?<\/xdr:to>|\s*<xdr:ext\b[^>]*\/>)?\s*<xdr:(sp|grpSp)\b/.test(body)) continue;
          const f = /<xdr:from>\s*<xdr:col>(\d+)<\/xdr:col>\s*<xdr:colOff>(-?\d+)<\/xdr:colOff>\s*<xdr:row>(\d+)<\/xdr:row>/.exec(body);
          if (!f) continue;
          const t = /<xdr:to>\s*<xdr:col>(\d+)<\/xdr:col>\s*<xdr:colOff>(-?\d+)<\/xdr:colOff>\s*<xdr:row>(\d+)<\/xdr:row>/.exec(body);
          shapes.push({ c: +f[1] + 1, r: +f[3] + 1, r2: t ? +t[3] + 1 : +f[3] + 1 });
        }
      }
      // manual page breaks: a new page starts at row id + 1
      const breaks = new Set();
      const rb = /<rowBreaks\b[\s\S]*?<\/rowBreaks>/.exec(x);
      if (rb) for (const b of rb[0].matchAll(/<brk\b[^>]*\bid="(\d+)"/g)) breaks.add(+b[1] + 1);
      sheets.push({ name: xmlText(name[1]), cells, merges, shapes, breaks, maxRow, maxCol });
    }
    return sheets;
  }

  // text of a cell; inside a merged area the top-left cell's text when fill is true, else ""
  function sheetTools(sh) {
    const at = (r, c) => sh.cells.get(r + "," + c) || "";
    const mergeOf = (r, c) => sh.merges.find((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) || null;
    const get = (r, c, fill) => {
      const m = mergeOf(r, c);
      if (!m) return at(r, c);
      if (m.r1 === r && m.c1 === c) return at(r, c);
      return fill ? at(m.r1, m.c1) : "";
    };
    return { at, mergeOf, get };
  }

  // the column headings of row r (with a second heading row under it: Size / Freq, Sev / Occ / Det ...)
  function labelsAt(sh, r) {
    const { get, mergeOf } = sheetTools(sh);
    const labels = {};
    if (r < 1) return { labels, two: false };
    const subRow = (r) => {
      let n = 0, other = 0;
      for (let c = 1; c <= sh.maxCol; c++) {
        const m = mergeOf(r, c);
        if (m && m.r1 < r) continue;
        const v = normLabel(get(r, c, false));
        if (!v) continue;
        if (/^(size|freq|frequency|sev|occ|det|rpn|s e v|o c c|d e t|r p n|s|o|d|actions taken|no|product|process)$/.test(v)) n++; else other++;
      }
      return n >= 1 && other <= 2;
    };
    const two = r < sh.maxRow && subRow(r + 1);
    for (let c = 1; c <= sh.maxCol; c++) {
      const m = mergeOf(r, c);
      if (m && m.r1 < r) continue;   // part of a heading started above
      let t = get(r, c, true);
      if (two) { const m2 = mergeOf(r + 1, c); if (!(m2 && m2.r1 <= r)) t += " " + get(r + 1, c, false); }
      if (normLabel(t)) labels[c] = t.replace(/\s+/g, " ").trim();
    }
    return { labels, two };
  }
  // the website columns of a section that headings match: {field: col}
  function matchCols(section, labels) {
    const cols = {}, used = new Set();
    let takenSeen = false;
    Object.keys(labels).map(Number).sort((a, b) => a - b).forEach((c) => {
      const n = normLabel(labels[c]), cc = n.replace(/ /g, "");
      for (const [f, test] of IMPORT_FIELDS[section]) {
        if (!test(n, cc)) continue;
        let field = f;
        // PFMEA ratings after "Actions taken" (or a second time) are the revised S / O / D / RPN
        if (section === "pfmea" && ["sev", "occ", "det", "rpn"].includes(f) && (takenSeen || used.has(f))) field = { sev: "s", occ: "o", det: "d", rpn: "rpn2" }[f];
        if (used.has(field)) continue;
        used.add(field);
        cols[field] = c;
        if (field === "taken") takenSeen = true;
        break;
      }
    });
    return cols;
  }
  // the heading of a section in row r (0 = the sheet has no heading row: the rows start at row 1)
  function headAt(sh, section, r) {
    const { labels, two } = labelsAt(sh, r);
    const cols = matchCols(section, labels);
    let end = r < 1 ? 0 : two ? r + 1 : r;
    if (r >= 1) sh.merges.forEach((m) => { if (m.r1 === r && m.c1 >= 1 && m.r2 > end && m.r2 <= r + 2) end = m.r2; });
    const score = Object.keys(cols).length + IMPORT_KEYS[section].filter((f) => cols[f]).length;
    return { section, row: r, end, cols, labels, score };
  }

  // the heading row of a sheet: {section, row, end, cols: {field: col}, labels: {col: label}, score}
  // A whole-workbook import needs 3 recognised columns (one of them typical of the section); a section's own
  // import takes a single one (minCols 1).
  function findHeading(sh, only, minCols = 3) {
    let best = null;
    for (let r = 1; r <= Math.min(sh.maxRow, 60); r++) {
      for (const section of only || Object.keys(IMPORT_FIELDS)) {
        const h = headAt(sh, section, r), n = Object.keys(h.cols).length;
        if (n >= minCols && (minCols < 3 || IMPORT_KEYS[section].some((f) => h.cols[f])) && (!best || h.score > best.score)) best = h;
      }
    }
    // the sheet name settles a close call
    if (best && !only) {
      const nm = sh.name.toLowerCase();
      const hint = /control|\bcp\b/.test(nm) ? "cp" : /fmea/.test(nm) ? "pfmea" : /pfd|flow/.test(nm) ? "pfd" : null;
      if (hint && hint !== best.section) {
        const again = findHeading(sh, [hint], minCols);
        if (again && again.score >= best.score - 2) best = again;
      }
    }
    return best;
  }

  // title-block details: the text to the right of a label (above the heading row)
  const LABELS = [
    [/name of the customer|^customer( name)?$/, "customer"],
    [/^part name|part name description|^part description/, "partName"],
    [/cus.*part|customer part|part number rev|part no rev/, "cusPartNo"],
    [/microtech part|internal part|our part/, "microtechPartNo"],
    [/^core team/, "coreTeam"],
    [/team member/, "teamMembers"],
    [/enactment date|^date of issue/, "enactment"],
    [/^prepared by/, "preparedBy"],
    [/^approved by/, "approvedBy"],
    [/^pfd no/, "pfdNo"],
    [/^rev no|^revision no/, "pfdRevNo"],
    [/^rev date|^revision date/, "pfdRevDate"],
    [/^fmea no/, "fmeaNo"],
    [/^key ?contact/, "keyContact"],
    [/^model/, "model"],
    [/^control plan no|^cp no/, "cpNo"],
    [/^controlled by/, "controlledBy"],
    [/^supplier/, "supplier"],
  ];
  function readLabels(sh, upto) {
    const { get, mergeOf } = sheetTools(sh), out = {};
    for (let r = 1; r < upto; r++) {
      for (let c = 1; c <= sh.maxCol; c++) {
        const t = get(r, c, false);
        if (!t) continue;
        const n = normLabel(t);
        const hit = LABELS.find(([re]) => re.test(n));
        if (!hit || out[hit[1]] != null) continue;
        const m = mergeOf(r, c);
        let v = "";
        for (let c2 = (m ? m.c2 : c) + 1; c2 <= sh.maxCol && !v; c2++) {
          const w = get(r, c2, false);
          if (!w) continue;
          if (LABELS.some(([re]) => re.test(normLabel(w)))) break;   // the next label: no value
          v = w.trim();
        }
        // a date stored as a number
        if (v && /date/.test(n) && /^\d{5}(\.\d+)?$/.test(v)) {
          const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(+v) * 864e5);
          v = String(d.getUTCDate()).padStart(2, "0") + "-" + String(d.getUTCMonth() + 1).padStart(2, "0") + "-" + d.getUTCFullYear();
        }
        if (v) out[hit[1]] = v;
      }
    }
    return out;
  }

  // the rows of a table, grouped by process: [{top, rows: [{r, v: {field: text}}], merges: [{f, a, b}], g: {field: text}}]
  function readTable(sh, head) {
    const { get, mergeOf } = sheetTools(sh), section = head.section, cols = head.cols;
    const fields = Object.keys(cols);
    if (!fields.length) return [];
    const width = Math.max(...Object.values(cols)) - Math.min(...Object.values(cols)) + 1;
    const groupBy = section === "pfmea" ? ["proc"] : section === "cp" ? ["no", "desc"] : ["no"];
    const groupCol = groupBy.map((f) => cols[f]).find(Boolean) || (section === "pfd" ? cols.desc : null);
    const perRow = section === "pfd" && !groupCol;   // a Process Flow without step numbers or names: a step per row
    const groups = [];
    let empty = 0;
    for (let r = head.end + 1; r <= sh.maxRow; r++) {
      // the end of the table: a footer (revision history, appendix, note ...) or a row merged across the table
      const texts = [], lead = [], firstCol = Math.min(...Object.values(cols));
      for (let c = 1; c <= sh.maxCol; c++) { const t = get(r, c, false); if (t) { texts.push(normLabel(t)); if (c <= firstCol + 2) lead.push(normLabel(t)); } }
      if (lead.some((t) => /^(revision|rev no|rev #|amendment|appendix|note\b|signature|prepared by|approved by|reviewed by)/.test(t))) break;
      if (sh.merges.some((m) => m.r1 === r && m.r2 === r && m.c2 - m.c1 + 1 >= Math.max(4, width * 0.6))) break;
      if (!texts.length && !sh.merges.some((m) => r > m.r1 && r <= m.r2 && groupCol && m.c1 <= groupCol && m.c2 >= groupCol)) {
        if (++empty >= 8) break;
        continue;
      }
      empty = 0;
      // a new process where its number / name cell starts (or the first row)
      const gm = groupCol ? mergeOf(r, groupCol) : null;
      const startsGroup = perRow || (groupCol ? (gm ? gm.r1 === r : !!get(r, groupCol, false)) : !groups.length);
      if (startsGroup || !groups.length) groups.push({ top: r, rows: [], g: {} });
      const g = groups[groups.length - 1], v = {};
      fields.forEach((f) => {
        const c = cols[f];
        if ((GROUP_FIELDS[section] || []).includes(f)) {
          const t = get(r, c, true).trim();
          if (t && !g.g[f]) g.g[f] = t;
          if (section !== "pfd") return;
        }
        const t = get(r, c, false).trim();
        if (t) v[f] = t;
      });
      g.rows.push({ r, v });
    }
    // trailing empty rows of a process are dropped; merged cells inside a process become merges
    groups.forEach((g) => {
      const rowFields = fields.filter((f) => !(GROUP_FIELDS[section] || []).includes(f));
      while (g.rows.length > 1 && !rowFields.some((f) => g.rows[g.rows.length - 1].v[f])) g.rows.pop();
      const first = g.rows[0].r, last = g.rows[g.rows.length - 1].r;
      g.merges = [];
      (MERGEABLE[section] || []).forEach((f) => {
        const c = cols[f];
        if (!c) return;
        sh.merges.forEach((m) => {
          if (m.c1 !== c || m.r2 <= m.r1) return;
          const a = Math.max(m.r1, first), b = Math.min(m.r2, last);
          if (b > a) g.merges.push({ f, a: a - first, b: b - first });
        });
      });
      // rows skipped as empty inside the process are kept (the merges count rows)
      const byRow = new Map(g.rows.map((x) => [x.r, x]));
      g.rows = [];
      for (let r = first; r <= last; r++) g.rows.push(byRow.get(r) || { r, v: {} });
    });
    return groups;
  }

  // "10 - Raw material receiving" -> {no: "10", desc: "Raw material receiving"}
  function splitProc(t) {
    const m = /^\s*(\d+[A-Za-z]?(?:\.\d+)?)\s*(?:[-–:.)]\s*|\s+)([\s\S]*)$/.exec(t || "");
    return m ? { no: m[1], desc: m[2].trim() } : { no: "", desc: String(t || "").trim() };
  }
  const SYMBOL_AT = Object.fromEntries(Object.entries(SYMBOL_COLS).map(([k, c]) => [c + 1, k]));   // 1-based column -> symbol

  async function importXlsx(buf) {
    const sheets = await readXlsx(buf);
    const out = { header: {}, steps: null, fmeaProcs: null, cps: null, report: [], skipped: [] };
    for (const sh of sheets) {
      const head = findHeading(sh);
      if (!head) { out.skipped.push(sh.name); continue; }
      sectionData(sh, head, out);
    }
    return out;
  }

  // one sheet's table (heading head) -> out.header / out.steps / out.fmeaProcs / out.cps, and a line of out.report
  function sectionData(sh, head, out) {
    {
      const labels = readLabels(sh, head.row);
      const groups = readTable(sh, head);
      const { section, cols } = head;
      const allFields = IMPORT_FIELDS[section].map((x) => x[0]).concat(section === "pfmea" ? ["s", "o", "d", "rpn2"] : []);
      const rep = { sheet: sh.name, section, row: head.row,
        columns: Object.entries(cols).sort((a, b) => a[1] - b[1]).map(([f, c]) => ({ col: c, label: head.labels[c], field: f })),
        missing: allFields.filter((f) => !cols[f] && !(section === "cp" && f === "no" && cols.desc)), processes: groups.length,
        rows: groups.reduce((n, g) => n + g.rows.length, 0) };
      out.report.push(rep);
      const h = out.header;
      const setH = (k, v) => { if (v && !h[k]) h[k] = v; };
      ["customer", "partName", "cusPartNo", "microtechPartNo", "preparedBy", "approvedBy"].forEach((k) => setH(k, labels[k]));
      if (section === "pfd") {
        ["coreTeam", "pfdNo", "pfdRevNo", "pfdRevDate"].forEach((k) => setH(k, labels[k]));
        setH("enactmentDate", labels.enactment);
        let steps = groups.map((g) => {
          const first = g.rows[0];
          const s = { no: g.g.no || "", desc: (first.v.desc || g.g.desc || "").trim(), machine: first.v.machine || "", variation: first.v.variation || "",
            productChar: first.v.productChar || "", processChar: first.v.processChar || "", symbols: [], moveTo: "", moveBy: "", moveSymbols: [] };
          if (!cols.no) { const sp = splitProc(s.desc); if (sp.no) Object.assign(s, sp); }
          // a second row of the step: where the part goes next ("Moving to ...") and by what
          g.rows.slice(1).forEach((x) => {
            if (x.v.desc && !s.moveTo) s.moveTo = x.v.desc;
            if (x.v.machine && !s.moveBy) s.moveBy = x.v.machine;
          });
          const last = g.rows[g.rows.length - 1].r;
          sh.shapes.forEach((sp) => {
            const k = SYMBOL_AT[sp.c];
            if (!k || sp.r < g.top || sp.r > last) return;
            const list = sp.r === g.top ? s.symbols : s.moveSymbols;
            if (!list.includes(k)) list.push(k);
          });
          if (!s.moveSymbols.length) s.moveSymbols = ["transport"];
          return s;
        });
        const any = (s) => ["no", "desc", "machine", "variation", "productChar", "processChar"].some((k) => s[k]) || s.symbols.length;
        if (cols.no || cols.desc) steps = steps.filter(any);
        else while (steps.length && !any(steps[steps.length - 1])) steps.pop();   // a step per row: rows keep their places
        if (steps.length) out.steps = (out.steps || []).concat(steps);
      } else if (section === "pfmea") {
        setH("fmeaEnactmentDate", labels.enactment);
        ["keyContact", "model", "teamMembers", "fmeaNo"].forEach((k) => setH(k, labels[k]));
        if (labels.coreTeam) setH("teamMembers", labels.coreTeam);
        const procs = groups.map((g) => {
          const p = splitProc(g.g.proc || "");
          const rows = g.rows.map((x, j) => {
            const o = Object.assign({}, x.v);
            delete o.rpn; delete o.rpn2;
            if (j > 0 && sh.breaks.has(x.r)) o.newPage = true;   // the process carries on on a new page
            return o;
          });
          // SL # as typed only where it differs from the automatic 1, 2, 3 ...
          if (rows.every((o, j) => !o.sl || o.sl === slNumbers(rows.map(() => ({})), g.merges)[j])) rows.forEach((o) => delete o.sl);
          return { no: p.no, desc: p.desc, fmea: rows.length ? rows : [{}], merges: g.merges, fmeaNewPage: sh.breaks.has(g.top) };
        });
        if (procs.length) out.fmeaProcs = (out.fmeaProcs || []).concat(procs);
      } else if (section === "cp") {
        setH("coreTeam", labels.coreTeam);
        const cp = { cpNo: labels.cpNo || "", keyContact: labels.keyContact || "", coreTeam: labels.coreTeam || "",
          controlledBy: labels.controlledBy || "", supplier: labels.supplier || "" };
        const procs = groups.map((g) => {
          let no = g.g.no || "", desc = g.g.desc || "";
          if (!cols.no && desc) { const sp = splitProc(desc); if (sp.no) { no = sp.no; desc = sp.desc; } }
          // "10 - Turning" in the process number column (no name column): number and name
          if (!cols.desc && no && !/^\s*\d+[A-Za-z]?(\.\d+)?\s*$/.test(no)) { const sp = splitProc(no); if (sp.no && sp.desc) { no = sp.no; desc = sp.desc; } }
          const rows = g.rows.map((x) => { const o = Object.assign({}, x.v); delete o.sl; ["no", "desc", "machine", "reaction"].forEach((k) => delete o[k]); return o; });
          return { no, desc, machine: g.g.machine || "", reaction: g.g.reaction || "", rows: rows.length ? rows : [{}],
            merges: g.merges };
        });
        if (procs.length) (out.cps = out.cps || []).push({ cp, procs, sheet: sh.name });
      }
    }
    return out;
  }

  // ---- one section's import (the Import button of the PFD, PFMEA or Control Plan tab): any number of columns,
  // even one; the website decides which column goes where.
  const importSheets = (buf) => readXlsx(buf);
  // the best heading row of sheet sh for the section, else the first row with text (0: no text at all)
  function importGuess(sh, section) {
    const h = findHeading(sh, [section], 1);
    if (h) return h;
    for (let r = 1; r <= Math.min(sh.maxRow, 60); r++) {
      for (let c = 1; c <= sh.maxCol; c++) if (sh.cells.get(r + "," + c)) return headAt(sh, section, r);
    }
    return headAt(sh, section, 0);
  }
  // the columns of the table under heading row `row`: [{col, letter, label, samples: [text]}]
  function importColumns(sh, row) {
    const { labels, two } = labelsAt(sh, row);
    const { get } = sheetTools(sh), from = row < 1 ? 1 : two ? row + 2 : row + 1;
    const out = [];
    for (let c = 1; c <= sh.maxCol; c++) {
      const samples = [];
      for (let r = from; r <= sh.maxRow && r < from + 400 && samples.length < 3; r++) {
        const t = get(r, c, false).trim();
        if (t && !samples.includes(t)) samples.push(t);
      }
      if (labels[c] || samples.length) out.push({ col: c, letter: colName(c), label: labels[c] || "", samples });
    }
    return out;
  }
  // the section read with the columns chosen: cols {field: col} -> {header, steps | fmeaProcs | cps, report}
  function importSection(sh, section, row, cols) {
    const head = headAt(sh, section, row);
    head.cols = Object.assign({}, cols);
    const out = { header: {}, steps: null, fmeaProcs: null, cps: null, report: [], skipped: [] };
    if (Object.keys(head.cols).length) sectionData(sh, head, out);
    return out;
  }

  root.PFDGenerator = { buildWorkbook, buildHtml, blankDoc, slNumbers, SYMBOL_COLS, DEFAULTS, importXlsx,
    importSheets, importGuess, importHeadAt: headAt, importColumns, importSection };
  if (typeof module !== "undefined") module.exports = root.PFDGenerator;
})(typeof window !== "undefined" ? window : globalThis);
