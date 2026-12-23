/*
 * PFD / PFMEA / Control Plan Excel generator.
 *
 * buildWorkbook(cfg) returns the bytes of an .xlsx file whose fixed parts
 * (logo, titles, document numbers, labels, column headers, symbol legend,
 * borders, column widths, print setup) come from template-data.js, which is
 * extracted from "FORMAT PFD,FMEA,CP.xlsx". The input areas of the format are
 * filled from the data entered on the website (cfg.doc).
 */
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
        // Protected without a password (Review > Unprotect Sheet): only the input cells
        // can be typed in; row heights and column widths can still be changed.
        '<sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0"/>' +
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
  //                  procs:[{no, desc, machine, sample, control, resp, reaction,
  //                          rows:[{productChar, cls, spec, method, lc, poka}]}]}]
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
  function slNumbers(rows) {
    let n = 0;
    return rows.map((row) => {
      const t = clean(row.sl);
      if (t) {
        if (/^\d+$/.test(t)) n = +t;
        return t;
      }
      n += 1;
      return String(n);
    });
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
    return { sheet: sh, lastRow: r - 1, drawing: pfdDrawing(symbolRows) };
  }

  // The format's symbol legend (row 11) copied into the step rows that use each symbol.
  function pfdDrawing(symbolRows) {
    // The format's pictures (logo, symbol legend) are locked with the sheet.
    let xml = T.drawings.pfd.replace(/<xdr:clientData fLocksWithSheet="0"\/>/g, "<xdr:clientData/>");
    const legend = {}; // column -> [anchor xml]
    for (const a of xml.match(/<xdr:twoCellAnchor\b[\s\S]*?<\/xdr:twoCellAnchor>/g) || []) {
      const f = /<xdr:from><xdr:col>(\d+)<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>/.exec(a);
      if (f && +f[2] === 10 && +f[1] >= 5 && +f[1] <= 12) (legend[f[1]] = legend[f[1]] || []).push(a);
    }
    const num = (re, a) => +re.exec(a)[1];
    let id = 1000;
    const shapes = [];
    const nodes = []; // placed symbols in flow order: {row0, col, x (colOff of centre), l, r, top, bottom}
    for (const { row, ht, symbols } of symbolRows) {
      const keys = [...new Set(symbols)].filter((k) => legend[SYMBOL_COLS[k]]).sort((a, b) => SYMBOL_COLS[a] - SYMBOL_COLS[b]);
      for (const key of keys) {
        const col = SYMBOL_COLS[key];
        legend[col].forEach((a, n) => {
          const fo = num(/<xdr:from>[\s\S]*?<xdr:rowOff>(\d+)<\/xdr:rowOff>/, a);
          const to = num(/<xdr:to>[\s\S]*?<xdr:rowOff>(\d+)<\/xdr:rowOff>/, a);
          const size = to - fo;
          const off = Math.max(0, Math.round((ht * 12700 - size) / 2));
          if (n === 0) {
            const l = num(/<xdr:from><xdr:col>\d+<\/xdr:col><xdr:colOff>(\d+)/, a);
            const r = num(/<xdr:to><xdr:col>\d+<\/xdr:col><xdr:colOff>(\d+)/, a);
            nodes.push({ key, row0: row - 1, col, x: Math.round((l + r) / 2), l, r, top: off, bottom: off + size, mid: off + Math.round(size / 2), ht });
          }
          id++;
          shapes.push(
            a
              .replace(/(<xdr:from>[\s\S]*?<xdr:row>)\d+(<\/xdr:row><xdr:rowOff>)\d+/, `$1${row - 1}$2${off}`)
              .replace(/(<xdr:to>[\s\S]*?<xdr:row>)\d+(<\/xdr:row><xdr:rowOff>)\d+/, `$1${row - 1}$2${off + size}`)
              .replace(/<a:extLst>[\s\S]*?<\/a:extLst>(?=<\/xdr:cNvPr>)/, "")
              .replace(/<xdr:cNvPr id="\d+" name="([^"]*)"/, `<xdr:cNvPr id="${id}" name="Step ${key} ${id}"`)
              .replace(/<xdr:clientData\/>/, '<xdr:clientData fLocksWithSheet="0"/>')
          );
        });
      }
    }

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
        path(pts.filter((p, k) => !k || p.col !== pts[k - 1].col || p.co !== pts[k - 1].co || p.ro !== pts[k - 1].ro));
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
      path(pts);
    }
    return xml.replace("</xdr:wsDr>", shapes.join("") + "</xdr:wsDr>");
  }

  // ----------------------------------------------------------------- PFMEA
  // Page layout. A page that starts a new process begins with the title block (format rows 2-7)
  // and the column headings (rows 8-9); a page where a process carries on (chosen on the website,
  // or because the process is too long for the page) begins with the column headings only.
  // The page breaks are set here, so Excel never breaks a page by itself: the height that fits
  // on an A3 landscape page at the scale "fit to page width" gives is worked out below.
  const PT_PER_CHAR = 5.507; // Excel column width (characters) -> points, measured with the format's font
  function pageRoom(sheetKey, firstCol, lastCol) {
    const t = T.sheets[sheetKey], W = colWidths(t);
    const width = W(colRange(firstCol, lastCol)) * PT_PER_CHAR;
    const ps = /<pageSetup\b([^>]*)\/>/.exec(t.tail)[1], pm = /<pageMargins\b([^>]*)\/>/.exec(t.tail)[1];
    const num = (a, k) => +(new RegExp(k + '="([\\d.]+)"').exec(a) || [0, 0])[1];
    const paper = num(ps, "paperSize") === 8 ? [841.89, 1190.55] : [595.28, 841.89]; // A3 / A4, portrait
    const [pw, ph] = /landscape/.test(ps) ? [paper[1], paper[0]] : paper;
    const scale = Math.min(1, Math.floor(((pw - (num(pm, "left") + num(pm, "right")) * 72) / width) * 100) / 100);
    return ((ph - (num(pm, "top") + num(pm, "bottom")) * 72) / scale) * 0.96; // a little spare
  }

  function buildPFMEA(st, cfg, D) {
    const sh = new Sheet("pfmea");
    const h = D.header;
    const W = colWidths(sh.tpl);
    const ROOM = pageRoom("pfmea", "B", "U");
    const titles = []; // first row (0-based offset from the format's row 2) of every title block, for the logo
    const tplHt = (r) => sh.tpl.rows[r].ht || 15;

    // Title block (format rows 2-7) from row r0; returns its height.
    const titleBlock = (r0) => {
      const off = r0 - 2;
      for (let r = 2; r <= 7; r++) sh.copyRow(r, r + off);
      sh.copyMerges(2, 7, off);
      const CE = ["C", "D", "E"], RU = ["R", "S", "T", "U"];
      putFit(sh, W, "C", 4 + off, text(h.keyContact), CE);
      putFit(sh, W, "H", 4 + off, text(h.model), ["H", "I", "J"]);
      putFit(sh, W, "R", 4 + off, text(h.fmeaNo), RU);
      putFit(sh, W, "C", 5 + off, text(h.partName), CE);
      put(sh, "H", 5 + off, text(clean(h.teamMembers) || h.coreTeam)); // spans rows 5-7
      putFit(sh, W, "R", 5 + off, text(h.preparedBy), RU);
      putFit(sh, W, "C", 6 + off, text(h.microtechPartNo), CE);
      putFit(sh, W, "R", 6 + off, text(h.approvedBy), RU);
      putFit(sh, W, "C", 7 + off, text(h.cusPartNo), CE);
      putFit(sh, W, "R", 7 + off, text(clean(h.fmeaEnactmentDate) || h.enactmentDate), RU);
      sh.input("R", 2 + off); // Document # / revision / revision date
      titles.push(off);
      let t = 0;
      for (let r = 2; r <= 7; r++) t += sh.row(r + off).ht || 15;
      return t;
    };
    // Column headings (format rows 8-9) from row r0; returns their height.
    const headings = (r0) => {
      sh.copyRow(8, r0);
      sh.copyRow(9, r0 + 1);
      sh.copyMerges(8, 9, r0 - 8);
      return tplHt(8) + tplHt(9);
    };

    sh.copyRow(1, 1);
    let r = 2;
    let used = titleBlock(2);
    used += headings(8);
    r = 10;
    let bodyOnPage = false;
    // A new page from row r: with the title block (a new process) or the headings only (carried on).
    const newPage = (withTitle) => {
      closeSeg();
      sh.rowBreaks.push(r - 1);
      used = 0;
      if (withTitle) { used += titleBlock(r); r += 6; }
      used += headings(r);
      r += 2;
      bodyOnPage = false;
    };

    // column -> template base style (row 10 of the format)
    const base = { C: 126, D: 97, E: 127, F: 128, G: 129, H: 130, I: 131, J: 132, K: 133, L: 134,
      M: 135, N: 136, O: 137, P: 138, Q: 139, R: 140, S: 140, T: 140, U: 141 };
    const field = { D: "fn", E: "mode", F: "effect", H: "cls", I: "cause", K: "prevention", L: "detection",
      O: "action", P: "resp", Q: "taken" };
    const ratingField = { G: "sev", J: "occ", M: "det", R: "s", S: "o", T: "d" };

    // The process number and name: one merged cell next to the process's rows on each page
    // (repeated on a page where the process carries on).
    let seg = null; // {title, first, total}
    const bodyRows = [];
    function closeSeg() {
      if (!seg) return;
      const last = r - 1;
      if (last >= seg.first) {
        const need = fitHeight(0, lines(seg.title, W(["B"])));
        if (need > seg.total) { sh.height(last, sh.row(last).ht + need - seg.total); used += need - seg.total; }
        block(sh, "B", seg.first, "B", last, st.derive(509, box({ l: "medium" })), text(seg.title));
      }
      seg = null;
    }

    const procs = Array.isArray(D.fmeaProcs) && D.fmeaProcs.length ? D.fmeaProcs : D.steps;
    let prevKey = null, prevTitle = null;
    procs.forEach((step, i) => {
      const rows = step.fmea && step.fmea.length ? step.fmea : [{}];
      const sl = slNumbers(rows);
      // a process linked to a Process Flow step without a typed number gets that step's automatic number
      const k = step.stepId && D.fmeaProcs ? D.steps.findIndex((x) => x.id === step.stepId) : -1;
      const no = k >= 0 && !clean(step.no) ? stepNo(D.steps[k], k) : stepNo(step, i);
      // A process with the same number and name as the one before it (or with no number and
      // name and an SL that does not start at 1) is that process carried on.
      const key = (clean(step.no) + "|" + clean(step.desc)).toLowerCase();
      const firstSl = clean(rows[0] && rows[0].sl);
      const carriesOn = prevKey !== null && (key === prevKey || (key === "|" && firstSl && firstSl !== "1"));
      const title = carriesOn ? prevTitle : clean(step.desc) ? no + " - " + clean(step.desc) : no;
      if (!carriesOn) { prevKey = key; prevTitle = title; }

      rows.forEach((row, j) => {
        let need = 0;
        for (const c of Object.keys(field)) need = Math.max(need, lines(row[field[c]], W([c])));
        const ht = fitHeight(cfg.pfmeaRowHeight, need);
        // page break chosen on the website: a new process (title block) or the process carried on
        const chosen = j === 0 ? i > 0 && step.fmeaNewPage !== false && D.fmeaPagePerProcess !== false : !!row.newPage;
        if (chosen && bodyOnPage) newPage(j === 0 && !carriesOn);
        else if (bodyOnPage && used + ht > ROOM) newPage(j === 0 && !carriesOn); // the page is full
        if (!seg) seg = { title, first: r, total: 0 };
        else if (j === 0 && !carriesOn) { closeSeg(); seg = { title, first: r, total: 0 }; }
        const rr = r;
        for (const c of Object.keys(base)) {
          const s = st.derive(base[c], box({ r: c === "U" ? "medium" : "thin" }));
          let v = null;
          if (c === "C") v = rating(sl[j]);
          else if (c === "N") v = { f: `IF(COUNT(G${rr},J${rr},M${rr})=3,G${rr}*J${rr}*M${rr},"")` };
          else if (c === "U") v = { f: `IF(COUNT(R${rr},S${rr},T${rr})=3,R${rr}*S${rr}*T${rr},"")` };
          else if (field[c]) v = text(row[field[c]]);
          else if (ratingField[c]) v = rating(row[ratingField[c]]);
          sh.set(c, rr, s, v);
          if (c !== "N" && c !== "U") sh.input(c, rr);
        }
        sh.height(rr, ht);
        seg.total += ht;
        used += ht;
        bodyRows.push(rr);
        bodyOnPage = true;
        r++;
      });
    });
    closeSeg();
    if (bodyRows.length) {
      const ratings = [];
      // ranges of consecutive body rows (headings between pages are left out)
      let a = bodyRows[0], b = a;
      const flush = () => ["G", "J", "M", "R", "S", "T"].forEach((c) => ratings.push(`${c}${a}:${c}${b}`));
      for (const x of bodyRows.slice(1)) { if (x === b + 1) b = x; else { flush(); a = b = x; } }
      flush();
      sh.validations.push(
        `<dataValidation type="whole" allowBlank="1" showErrorMessage="1" errorTitle="Rating" error="Enter a whole number from 1 to 10." sqref="${ratings.join(" ")}"><formula1>1</formula1><formula2>10</formula2></dataValidation>`
      );
    }

    // Revision table (+ the optional signature row); on a page of its own if it does not fit.
    const revs = D.revisions && D.revisions.length ? D.revisions : [{}];
    const sign = h.signPfmea !== false;
    const tail = tplHt(104) + revs.length * tplHt(105) + (sign ? 30 : 0);
    if (used + tail > ROOM) { sh.rowBreaks.push(r - 1); used = 0; }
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
    if (sign) {
      lastRow++;
      signRow(sh, st, lastRow, [["B", "F"], ["G", "L"], ["M", "U"]]);
    }
    return { sheet: sh, lastRow, drawing: repeatLogo(T.drawings.pfmea, titles) };
  }

  // The format's logo, once more for every repeated title block (row offsets).
  function repeatLogo(xml, offsets) {
    xml = xml.replace(/<xdr:clientData fLocksWithSheet="0"\/>/g, "<xdr:clientData/>"); // locked with the sheet
    const anchors = xml.match(/<xdr:twoCellAnchor\b[\s\S]*?<\/xdr:twoCellAnchor>/g) || [];
    let id = 900;
    const extra = [];
    offsets.filter((o) => o > 0).forEach((o) => anchors.forEach((a) => {
      extra.push(a.replace(/<xdr:row>(\d+)<\/xdr:row>/g, (m, n) => `<xdr:row>${+n + o}</xdr:row>`)
        .replace(/<xdr:cNvPr id="\d+" name="([^"]*)"/, (m, n) => `<xdr:cNvPr id="${id++}" name="${n} ${id}"`));
    }));
    return xml.replace("</xdr:wsDr>", extra.join("") + "</xdr:wsDr>");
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

    const rowField = { F: "productChar", G: "cls", H: "spec", I: "method", J: "lc", M: "poka" };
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
      block(sh, "K", r1, "L", r2, st.derive(284, box()), text(data.sample));
      block(sh, "N", r1, "N", r2, st.derive(343, box()), text(data.control));
      block(sh, "O", r1, "O", r2, st.derive(281, box()), text(data.resp));
      block(sh, "P", r1, "P", r2, st.derive(328, box({ r: "medium" })), text(data.reaction));
      let total = 0;
      rows.forEach((row, j) => {
        const rr = r1 + j;
        sh.set("E", rr, st.derive(210, box()), { num: j + 1 });
        sh.set("F", rr, st.derive(249, box()), text(row.productChar));
        sh.set("G", rr, st.derive(210, box()), text(row.cls));
        sh.set("H", rr, st.derive(208, box()), text(row.spec));
        sh.set("I", rr, st.derive(250, box()), text(row.method));
        sh.set("J", rr, st.derive(208, box()), text(row.lc));
        sh.set("M", rr, st.derive(251, box()), text(row.poka));
        sh.input("F", rr, "J", rr);
        sh.input("M", rr);
        const need = Math.max(...Object.entries(rowField).map(([c, f]) => lines(row[f], W([c]))));
        const ht = fitHeight(cfg.cpRowHeight, need);
        sh.height(rr, ht);
        total += ht;
      });
      // merged step cells (process, machine, sample, reaction ...) must fit too
      const blockNeed = Math.max(
        lines(stepNo(step, i), W(["B"])), lines(step.desc, W(["C"])), lines(step.machine, W(["D"])),
        lines(data.sample, W(["K", "L"])), lines(data.resp, W(["O"])), lines(data.reaction, W(["P"]))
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
      `<definedName name="_xlnm.Print_Area" localSheetId="1">${quote(names[1])}!$B$2:$U$${fmea.lastRow}</definedName>`;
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
      pfd.sheet.render({ st, zoom: 70, selected: true }),
      fmea.sheet.render({ st, zoom: 60 }),
    ].concat(cps.map((cp, k) => cp.sheet.render({ st, zoom: 60, firstPageInCell: true })));
    // the format's pictures (logo ...) are locked with the sheet
    const lockPics = (xml) => xml.replace(/<xdr:clientData fLocksWithSheet="0"\/>/g, "<xdr:clientData/>");
    const drawings = [[pfd.drawing, T.drawings.pfd_rels], [fmea.drawing, T.drawings.pfmea_rels]].concat(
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
    return { bytes: zip(files), macros: false };
  }

  root.PFDGenerator = { buildWorkbook, blankDoc, slNumbers, SYMBOL_COLS, DEFAULTS };
  if (typeof module !== "undefined") module.exports = root.PFDGenerator;
})(typeof window !== "undefined" ? window : globalThis);
