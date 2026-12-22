/*
 * PFD / PFMEA / Control Plan Excel generator.
 *
 * buildWorkbook(cfg) returns the bytes of an .xlsx file whose fixed parts
 * (logo, titles, document numbers, labels, column headers, symbol legend,
 * borders, column widths, print setup) come from template-data.js, which is
 * extracted from "FORMAT PFD,FMEA,CP.xlsx". The red input areas of the format
 * are left empty for the user to fill in Excel.
 */
(function (root) {
  "use strict";

  const T = root.TEMPLATE;
  const PFD_SHEET = "PFD";
  const PFD_REF = "'" + PFD_SHEET + "'!"; // prefix for formulas
  const PFMEA_REF = "PFMEA!";

  const DEFAULTS = {
    steps: [], // [{pfmeaRows, cpRows}]
    pfmeaRevRows: 5,
    cpAmendRows: 6,
    pfdMainHeight: 110,
    pfdMoveHeight: 32,
    pfmeaRowHeight: 48,
    cpRowHeight: 30,
    autoNumber: true,
    formulas: true,
    linkSheets: true,
    inputColor: "red", // "red" (as in the format), "yellow" or "none"
    macros: true,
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
      const id = this.xfs.length + this.newXfs.length;
      this.newXfs.push(xf);
      this.cache.set(key, id);
      return id;
    }
    render() {
      let xml = this.xml;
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
    cellXml(c, r, cell) {
      const ref = c + r;
      const v = cell.value;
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
        data += `<row r="${r}"${ht}>` + cols.map((c) => this.cellXml(c, r, row.cells.get(c))).join("") + "</row>";
      }
      let tail = this.tpl.tail;
      // The format's PFD header says a fixed "Page 1 0f 1"; use real page numbers.
      tail = tail.replace(/Page 1 0f 1/g, "Page &amp;P of &amp;N");
      // Fit to page width only, so long sheets continue on further pages.
      tail = tail.replace(/<pageSetup\b([^>]*?)\/>/, (m, a) =>
        /fitToHeight=/.test(a) ? m : `<pageSetup${a} fitToHeight="0"/>`
      );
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
        `<sheetPr${opts.codeName ? ` codeName="${opts.codeName}"` : ""}><pageSetUpPr fitToPage="1"/></sheetPr>` +
        `<sheetViews><sheetView showGridLines="0"${opts.selected ? ' tabSelected="1"' : ""}${viewAttrs} workbookViewId="0"/></sheetViews>` +
        this.tpl.format +
        this.tpl.cols +
        `<sheetData>${data}</sheetData>` +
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
  function block(sh, c1, r1, c2, r2, s, value) {
    for (let r = r1; r <= r2; r++) for (const c of colRange(c1, c2)) sh.set(c, r, s, null);
    if (value) sh.set(c1, r1, s, value);
    sh.merge(c1, r1, c2, r2);
  }

  const ifBlank = (ref, expr) => `IF(${ref}="","",${expr})`;

  // ------------------------------------------------------------------- PFD
  function buildPFD(st, cfg) {
    const sh = new Sheet("pfd");
    for (let r = 2; r <= 11; r++) sh.copyRow(r, r);
    sh.copyMerges(1, 11);

    const n = cfg.steps.length;
    let r = 12;
    cfg.steps.forEach((step, i) => {
      const last = i === n - 1;
      const m = r, t = r + 1; // main row, transport ("Moving to ...") row
      const bot = last ? "medium" : "thin";
      sh.height(m, cfg.pfdMainHeight);
      sh.height(t, cfg.pfdMoveHeight);

      block(sh, "B", m, "B", t, st.derive(437, box({ l: "medium", b: bot })),
        cfg.autoNumber ? { num: (i + 1) * 10 } : null);

      sh.set("C", m, st.derive(68, box()));
      sh.set("C", t, st.derive(71, box({ b: bot })));
      sh.set("D", m, st.derive(69, box()));
      sh.set("D", t, st.derive(72, box({ b: bot })));
      sh.set("E", m, st.derive(70, box()));
      sh.set("E", t, st.derive(70, box({ b: bot })));
      for (const c of colRange("F", "M")) {
        sh.set(c, m, st.derive(88, box()));
        sh.set(c, t, st.derive(88, box({ b: bot })));
      }
      block(sh, "N", m, "O", t, st.derive(421, box({ b: bot })));
      block(sh, "P", m, "P", t, st.derive(402, box({ r: "medium", b: bot })));
      r += 2;
    });
    return { sheet: sh, lastRow: r - 1, pfdRow: (i) => 12 + 2 * i };
  }

  // ----------------------------------------------------------------- PFMEA
  function buildPFMEA(st, cfg, pfd) {
    const sh = new Sheet("pfmea");
    for (let r = 1; r <= 9; r++) sh.copyRow(r, r);
    sh.copyMerges(1, 9);

    if (cfg.linkSheets) {
      const link = (c, r, src) => {
        const cell = sh.row(r).cells.get(c);
        sh.set(c, r, cell.s, { f: ifBlank(src, src) });
      };
      link("C", 5, PFD_REF + "D5"); // Part name
      link("C", 7, PFD_REF + "D6"); // Cus. part no / rev / date
      link("H", 5, PFD_REF + "D7"); // Team members
      link("R", 5, PFD_REF + "P7"); // Prepared by
      link("R", 6, PFD_REF + "P8"); // Approved by
    }

    // column -> template base style (row 10 of the format)
    const base = { C: 126, D: 97, E: 127, F: 128, G: 129, H: 130, I: 131, J: 132, K: 133, L: 134,
      M: 135, N: 136, O: 137, P: 138, Q: 139, R: 140, S: 140, T: 140, U: 141 };

    let r = 10;
    const first = r;
    cfg.steps.forEach((step, i) => {
      const k = Math.max(1, step.pfmeaRows | 0);
      const r1 = r, r2 = r + k - 1;
      let bValue = null;
      if (cfg.linkSheets) {
        const p = pfd.pfdRow(i);
        const B = PFD_REF + "B" + p, C = PFD_REF + "C" + p;
        // "10 - Description"; just one part if the other is still empty.
        bValue = { f: `IF(${C}="",IF(${B}="","",${B}&""),IF(${B}="",${C},${B}&" - "&${C}))` };
      }
      block(sh, "B", r1, "B", r2, st.derive(509, box({ l: "medium" })), bValue);
      for (let j = 0; j < k; j++) {
        const rr = r1 + j;
        sh.height(rr, cfg.pfmeaRowHeight);
        for (const c of Object.keys(base)) {
          const s = st.derive(base[c], box({ r: c === "U" ? "medium" : "thin" }));
          let v = null;
          if (c === "C" && cfg.autoNumber) v = { num: j + 1 };
          if (c === "N" && cfg.formulas) v = { f: `IF(COUNT(G${rr},J${rr},M${rr})=3,G${rr}*J${rr}*M${rr},"")` };
          if (c === "U" && cfg.formulas) v = { f: `IF(COUNT(R${rr},S${rr},T${rr})=3,R${rr}*S${rr}*T${rr},"")` };
          sh.set(c, rr, s, v);
        }
      }
      r = r2 + 1;
    });
    const lastBody = r - 1;
    if (lastBody >= first) {
      const ratings = ["G", "J", "M", "R", "S", "T"].map((c) => `${c}${first}:${c}${lastBody}`).join(" ");
      sh.validations.push(
        `<dataValidation type="whole" allowBlank="1" showErrorMessage="1" errorTitle="Rating" error="Enter a whole number from 1 to 10." sqref="${ratings}"><formula1>1</formula1><formula2>10</formula2></dataValidation>`
      );
    }

    // Revision table
    sh.copyRow(104, r);
    sh.merge("C", r, "D", r);
    sh.merge("E", r, "U", r);
    for (let j = 0; j < cfg.pfmeaRevRows; j++) {
      const rr = r + 1 + j;
      sh.copyRow(105, rr);
      sh.merge("C", rr, "D", rr);
      sh.merge("E", rr, "U", rr);
    }
    const lastRow = r + cfg.pfmeaRevRows;
    return { sheet: sh, lastRow };
  }

  // ---------------------------------------------------------- Control plan
  function buildCP(st, cfg, pfd) {
    const sh = new Sheet("cp");
    for (let r = 1; r <= 9; r++) sh.copyRow(r, r);
    sh.copyMerges(1, 9);

    if (cfg.linkSheets) {
      const link = (c, r, src) => {
        const cell = sh.row(r).cells.get(c);
        sh.set(c, r, cell.s, { f: ifBlank(src, src) });
      };
      link("C", 5, PFD_REF + "D5"); // Part name
      link("C", 6, PFMEA_REF + "C6"); // Microtech part #
      link("C", 7, PFD_REF + "D6"); // Cus. part no / rev / date
      link("G", 5, PFD_REF + "D4"); // Customer
      link("P", 3, PFD_REF + "P7"); // Prepared by
      link("P", 4, PFD_REF + "P8"); // Approved by
    }

    let r = 10;
    cfg.steps.forEach((step, i) => {
      const k = Math.max(1, step.cpRows | 0);
      const r1 = r, r2 = r + k - 1;
      const p = pfd.pfdRow(i);
      const lk = (c) => (cfg.linkSheets ? { f: ifBlank(PFD_REF + c + p, PFD_REF + c + p) } : null);
      block(sh, "B", r1, "B", r2, st.derive(334, box({ l: "medium" })), lk("B"));
      block(sh, "C", r1, "C", r2, st.derive(337, box()), lk("C"));
      block(sh, "D", r1, "D", r2, st.derive(340, box()), lk("D"));
      block(sh, "K", r1, "L", r2, st.derive(284, box()));
      block(sh, "N", r1, "N", r2, st.derive(343, box()));
      block(sh, "O", r1, "O", r2, st.derive(281, box()));
      block(sh, "P", r1, "P", r2, st.derive(328, box({ r: "medium" })));
      for (let j = 0; j < k; j++) {
        const rr = r1 + j;
        sh.height(rr, cfg.cpRowHeight);
        sh.set("E", rr, st.derive(210, box()), cfg.autoNumber ? { num: j + 1 } : null);
        sh.set("F", rr, st.derive(249, box()));
        sh.set("G", rr, st.derive(210, box()));
        sh.set("H", rr, st.derive(208, box()));
        sh.set("I", rr, st.derive(250, box()));
        sh.set("J", rr, st.derive(208, box()));
        sh.set("M", rr, st.derive(251, box()));
      }
      r = r2 + 1;
    });

    // Appendix row
    const a = r;
    sh.copyRow(36, a);
    sh.merge("B", a, "P", a);
    if (cfg.linkSheets) {
      const cell = sh.row(a).cells.get("B");
      sh.set("B", a, cell.s, {
        f: `"Appendix :"&CHAR(10)&${PFD_REF}P4&"- Process Flow Diagram"&CHAR(10)&${PFMEA_REF}R4&"-Failure Mode Effects Analysis (Process FMEA)"`,
      });
    }

    // Amendment history
    const m = Math.max(1, cfg.cpAmendRows | 0);
    const h = a + 1;
    sh.copyRow(37, h);
    sh.merge("B", h, "H", h);
    sh.copyRow(38, h + 1);
    sh.merge("C", h + 1, "E", h + 1);
    for (let j = 0; j < m; j++) {
      const rr = h + 2 + j;
      sh.copyRow(j === 0 ? 39 : j === m - 1 ? 44 : 43, rr, 15.75);
      // clean, consistent borders for B..H
      sh.set("B", rr, st.derive(256, box({ l: "medium" })));
      for (const c of ["C", "D", "E"]) sh.set(c, rr, st.derive(324, box()));
      sh.set("F", rr, st.derive(257, box()));
      sh.set("G", rr, st.derive(257, box()));
      sh.set("H", rr, st.derive(257, box()));
      sh.merge("C", rr, "E", rr);
    }
    // blank block to the right of the amendment table (I..P)
    for (let rr = h + 1; rr <= h + 1 + m; rr++) {
      for (const c of colRange("I", "O")) sh.set(c, rr, 279, null);
      sh.set("P", rr, 280, null);
    }
    sh.merge("I", h, "P", h + 1 + m);

    // Note row
    const nr = h + 2 + m;
    sh.copyRow(45, nr);
    sh.merge("B", nr, "P", nr);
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
  function buildWorkbook(userCfg) {
    const cfg = Object.assign({}, DEFAULTS, userCfg);
    if (!cfg.steps.length) throw new Error("Add at least one process step.");
    cfg.pfmeaRevRows = Math.max(1, cfg.pfmeaRevRows | 0);

    const st = new StyleBook(T.styles, cfg.inputColor);
    const pfd = buildPFD(st, cfg);
    const fmea = buildPFMEA(st, cfg, pfd);
    const cp = buildCP(st, cfg, pfd);

    const macros = cfg.macros && !!T.vba;
    // Hidden blank Control Plan that the macros copy for each new sheet.
    const cpTpl = macros ? buildCP(st, Object.assign({}, cfg, { linkSheets: false }), pfd) : null;

    const names = [PFD_SHEET, "PFMEA", "CONTROL PLAN"];
    if (macros) names.push("CP_TEMPLATE");
    const quote = (n) => "'" + n.replace(/'/g, "''") + "'";
    let defined =
      `<definedName name="_xlnm.Print_Area" localSheetId="0">${quote(names[0])}!$B$2:$P$${pfd.lastRow}</definedName>` +
      `<definedName name="_xlnm.Print_Area" localSheetId="1">${quote(names[1])}!$B$2:$U$${fmea.lastRow}</definedName>` +
      `<definedName name="_xlnm.Print_Area" localSheetId="2">${quote(names[2])}!$B$1:$P$${cp.lastRow}</definedName>` +
      `<definedName name="_xlnm.Print_Titles" localSheetId="1">${quote(names[1])}!$8:$9</definedName>`;
    if (macros)
      defined += `<definedName name="_xlnm.Print_Area" localSheetId="3">${quote(names[3])}!$B$1:$P$${cpTpl.lastRow}</definedName>`;

    const workbook =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      `<workbookPr${macros ? ' codeName="ThisWorkbook"' : ""}/><bookViews><workbookView activeTab="0"/></bookViews><sheets>` +
      names
        .map((n, i) => `<sheet name="${esc(n)}" sheetId="${i + 1}"${i === 3 ? ' state="veryHidden"' : ""} r:id="rId${i + 1}"/>`)
        .join("") +
      `</sheets><definedNames>${defined}</definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`;

    const sheetIds = names.map((n, i) => i + 1);
    const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const wbRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheetIds.map((i) => `<Relationship Id="rId${i}" Type="${R}worksheet" Target="worksheets/sheet${i}.xml"/>`).join("") +
      `<Relationship Id="rId101" Type="${R}styles" Target="styles.xml"/>` +
      `<Relationship Id="rId102" Type="${R}theme" Target="theme/theme1.xml"/>` +
      (macros ? '<Relationship Id="rId103" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>' : "") +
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
      "<dc:title>PFD, PFMEA, Control Plan</dc:title>" +
      `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>` +
      "</cp:coreProperties>";

    const types =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      (macros ? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' : "") +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.${macros ? "ms-excel.sheet.macroEnabled.main+xml" : "openxmlformats-officedocument.spreadsheetml.sheet.main+xml"}"/>` +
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
      (macros ? '<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>' : "") +
      "</Relationships>";

    // Render sheets before styles: rendering is what registers derived styles.
    const code = (i) => (macros ? "Sheet" + i : null);
    const sheets = [
      pfd.sheet.render({ zoom: 70, selected: true, codeName: code(1) }),
      fmea.sheet.render({ zoom: 60, codeName: code(2) }),
      cp.sheet.render({ zoom: 60, codeName: code(3) }),
    ];
    if (macros) sheets.push(cpTpl.sheet.render({ zoom: 60, codeName: code(4) }));
    const drawingKeys = ["pfd", "pfmea", "cp", "cp"];

    const enc = new TextEncoder();
    const text = [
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
      text.push(["xl/worksheets/sheet" + i + ".xml", xml]);
      text.push(["xl/worksheets/_rels/sheet" + i + ".xml.rels", sheetRels(i)]);
      text.push(["xl/drawings/drawing" + i + ".xml", T.drawings[drawingKeys[k]]]);
      text.push(["xl/drawings/_rels/drawing" + i + ".xml.rels", T.drawings[drawingKeys[k] + "_rels"]]);
    });
    if (macros) text.push(["customUI/customUI14.xml", RIBBON]);
    const files = text.map(([n, s]) => [n, enc.encode(s)]);
    if (macros) files.push(["xl/vbaProject.bin", b64(T.vba)]);
    for (const [name, data] of Object.entries(T.images)) files.push(["xl/media/" + name, b64(data)]);
    return { bytes: zip(files), macros };
  }

  // "PFD Tools" ribbon tab (macros in vba/PFDTools.bas).
  const RIBBON =
    '<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs>' +
    '<tab id="pfdTools" label="PFD Tools" insertAfterMso="TabHome">' +
    '<group id="gRows" label="Rows">' +
    '<button id="bAddRow" label="Add Row" size="large" imageMso="SheetRowsInsert" onAction="Rb_AddRow" screentip="Add Row" supertip="Adds a row below the selected row: inside a PFMEA / Control Plan process step, or in the revision / amendment history table. Also on the right-click menu."/>' +
    '<button id="bDelRow" label="Delete Row" size="large" imageMso="SheetRowsDelete" onAction="Rb_DeleteRow" screentip="Delete Row" supertip="Deletes the selected row (PFMEA / Control Plan step, revision or amendment table)."/>' +
    "</group>" +
    '<group id="gSteps" label="Process steps">' +
    '<button id="bAddStep" label="Add Step" size="large" imageMso="SheetRowsInsert" onAction="Rb_AddStep" screentip="Add Step" supertip="Adds a process step below the selected one. On the PFD sheet the step is also added to the PFMEA and CONTROL PLAN sheets."/>' +
    '<button id="bDelStep" label="Delete Step" size="large" imageMso="SheetRowsDelete" onAction="Rb_DeleteStep" screentip="Delete Step" supertip="Deletes the selected process step. On the PFD sheet it is also deleted from the PFMEA and CONTROL PLAN sheets."/>' +
    "</group>" +
    '<group id="gSheets" label="Sheets">' +
    '<button id="bNewCP" label="New Control Plan" size="large" imageMso="SheetInsert" onAction="Rb_NewControlPlan" screentip="New Control Plan" supertip="Adds a new sheet in the Control Plan format. The + sheet tab does the same."/>' +
    "</group></tab></tabs></ribbon>" +
    // Same actions on the right-click menu of cells and row headers.
    "<contextMenus>" +
    ["ContextMenuCell", "ContextMenuRow"]
      .map(
        (menu, i) =>
          `<contextMenu idMso="${menu}">` +
          `<button id="cAddRow${i}" label="Add Row (PFD Tools)" imageMso="SheetRowsInsert" onAction="Rb_AddRow" insertBeforeMso="Cut"/>` +
          `<button id="cDelRow${i}" label="Delete Row (PFD Tools)" imageMso="SheetRowsDelete" onAction="Rb_DeleteRow" insertBeforeMso="Cut"/>` +
          `<button id="cAddStep${i}" label="Add Step (PFD Tools)" imageMso="SheetRowsInsert" onAction="Rb_AddStep" insertBeforeMso="Cut"/>` +
          `<button id="cDelStep${i}" label="Delete Step (PFD Tools)" imageMso="SheetRowsDelete" onAction="Rb_DeleteStep" insertBeforeMso="Cut"/>` +
          `<menuSeparator id="cSep${i}" insertBeforeMso="Cut"/>` +
          "</contextMenu>"
      )
      .join("") +
    "</contextMenus></customUI>";

  root.PFDGenerator = { buildWorkbook, DEFAULTS };
  if (typeof module !== "undefined") module.exports = root.PFDGenerator;
})(typeof window !== "undefined" ? window : globalThis);
