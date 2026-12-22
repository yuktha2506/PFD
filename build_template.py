r"""
Extracts the fixed (non-red) formatting from "FORMAT PFD,FMEA,CP.xlsx" into
template-data.js, which the website (index.html) uses to build the Excel file.

It also packs the Excel macros (vba\PFDTools.bas, vba\ThisWorkbook.txt) into a
VBA project with vba_project.py; no Excel needed.

Run this again if the format workbook changes (new logo, document number,
header wording, column widths, ...) or after editing the macro files:

    python build_template.py

Red-filled cells in the format are treated as "user input" cells: their
formatting is kept, their contents are dropped.
"""
import base64
import json
import re
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SRC = HERE / "FORMAT PFD,FMEA,CP.xlsx"
OUT = HERE / "template-data.js"

RED_FILLS = None  # filled in from styles.xml


def col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def main():
    z = zipfile.ZipFile(SRC)
    rd = lambda n: z.read(n).decode("utf-8")

    styles = rd("xl/styles.xml")
    # --- find red fills -------------------------------------------------
    fills_xml = re.search(r"<fills[^>]*>(.*?)</fills>", styles, re.S).group(1)
    fills = re.findall(r"<fill>.*?</fill>", fills_xml, re.S)
    red_fills = [i for i, f in enumerate(fills) if 'rgb="FFFF0000"' in f]
    if not red_fills:
        sys.exit("No red fills found in styles.xml")
    # Replace every red fill with a placeholder the website swaps for
    # "no fill" or a light highlight.
    new_fills = "".join("__INPUTFILL__" if i in red_fills else f for i, f in enumerate(fills))
    styles = styles.replace(fills_xml, new_fills)

    xfs_xml = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", styles, re.S).group(1)
    xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", xfs_xml, re.S)

    def xf_fill(i):
        m = re.search(r'fillId="(\d+)"', xfs[i])
        return int(m.group(1)) if m else 0

    red_xf = {i for i in range(len(xfs)) if xf_fill(i) in red_fills}

    sst = re.findall(r"<si>(.*?)</si>", rd("xl/sharedStrings.xml"), re.S)

    sheet_files = {"pfd": "sheet1", "pfmea": "sheet2", "cp": "sheet3"}
    wanted = {
        "pfd": {"rows": list(range(1, 12)), "maxcol": 16},
        "pfmea": {"rows": list(range(1, 10)) + [104, 105], "maxcol": 21},
        "cp": {"rows": list(range(1, 10)) + [36, 37, 38, 39, 43, 44, 45], "maxcol": 16},
    }
    keep_values = {("cp", "B3"), ("cp", "C3"), ("cp", "D3")}  # Proto type / Pre-Launch / Production

    out = {"sheets": {}}
    for key, fname in sheet_files.items():
        s = rd(f"xl/worksheets/{fname}.xml")
        cols = re.search(r"<cols>.*?</cols>", s, re.S).group(0)
        fmt = re.search(r"<sheetFormatPr[^>]*/>", s).group(0)
        tail_parts = []
        for tag in ("printOptions", "pageMargins", "pageSetup", "headerFooter", "colBreaks"):
            m = re.search(rf"<{tag}\b[^>]*?(?:/>|>.*?</{tag}>)", s, re.S)
            if m:
                t = re.sub(r'\s+r:id="[^"]*"', "", m.group(0))
                tail_parts.append(t)
        merges = re.findall(r'<mergeCell ref="([^"]+)"/>', s)
        # How the sheet opens (e.g. the PFMEA opens in Page Break Preview, which
        # shows the page numbers on the sheet).
        sv = re.search(r"<sheetView ([^>]*?)/?>", s).group(1)
        view = {k: v for k, v in re.findall(r'(\w+)="([^"]*)"', sv)
                if k in ("view", "zoomScale", "zoomScaleNormal", "zoomScaleSheetLayoutView", "zoomScalePageLayoutView")}

        rows = {}
        for m in re.finditer(r"<row ([^>]*?)(?:/>|>(.*?)</row>)", s, re.S):
            attrs, body = m.group(1), m.group(2) or ""
            r = int(re.search(r'\br="(\d+)"', attrs).group(1))
            if r not in wanted[key]["rows"]:
                continue
            ht = re.search(r'\bht="([^"]+)"', attrs)
            cells = []
            for cm in re.finditer(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', body, re.S):
                col, _, cattrs, inner = cm.group(1), cm.group(2), cm.group(3), cm.group(4) or ""
                if col_to_num(col) > wanted[key]["maxcol"]:
                    continue
                st = re.search(r'\bs="(\d+)"', cattrs)
                st = int(st.group(1)) if st else 0
                t = re.search(r'\bt="(\w+)"', cattrs)
                t = t.group(1) if t else None
                val = None
                if (st not in red_xf) or ((key, f"{col}{r}") in keep_values):
                    v = re.search(r"<v>(.*?)</v>", inner, re.S)
                    if v is not None:
                        if t == "s":
                            val = {"is": sst[int(v.group(1))]}
                        elif t in (None, "n"):
                            val = {"n": v.group(1)}
                        else:
                            val = {"is": "<t>" + v.group(1) + "</t>"}
                cells.append([col, st, val])
            rows[r] = {"ht": float(ht.group(1)) if ht else None, "cells": cells}

        out["sheets"][key] = {
            "cols": cols,
            "format": fmt,
            "tail": "".join(tail_parts),
            "merges": merges,
            "view": view,
            "rows": rows,
        }

    # --- drawings ---------------------------------------------------------
    def anchors(xml):
        return re.findall(r"<xdr:(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b.*?</xdr:(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)>", xml, re.S)

    drawings = {}
    for key, n in (("pfd", 1), ("pfmea", 2), ("cp", 3)):
        xml = rd(f"xl/drawings/drawing{n}.xml")
        head = xml[: xml.find("<xdr:", xml.find("<xdr:wsDr") + 5)]
        keep = []
        for a in anchors(xml):
            row = int(re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", a, re.S).group(1))
            # PFD: keep logo, symbol legend and the symbol header row (0-based row <= 10);
            # drop the example flow drawn in the body.
            if key == "pfd" and row > 10:
                continue
            keep.append(a)
        drawings[key] = head + "".join(keep) + "</xdr:wsDr>"
        rels = rd(f"xl/drawings/_rels/drawing{n}.xml.rels")
        drawings[key + "_rels"] = rels

    images = {}
    for name in z.namelist():
        if name.startswith("xl/media/"):
            images[name.split("/")[-1]] = base64.b64encode(z.read(name)).decode("ascii")

    out["styles"] = styles
    out["inputFill"] = fills[red_fills[0]]
    out["redFills"] = [fills[i] for i in red_fills]  # in placeholder order
    out["theme"] = rd("xl/theme/theme1.xml")
    out["drawings"] = drawings
    out["images"] = images
    out["source"] = SRC.name

    # Macros (vba\PFDTools.bas + vba\ThisWorkbook.txt) packed as xl/vbaProject.bin.
    # Sheet code names Sheet1..Sheet4 = PFD, PFMEA, CONTROL PLAN, hidden CP_TEMPLATE.
    import vba_project
    vba_dir = HERE / "vba"
    tools = (vba_dir / "PFDTools.bas").read_text(encoding="cp1252")
    this_wb = (vba_dir / "ThisWorkbook.txt").read_text(encoding="cp1252")
    modules = [("ThisWorkbook", vba_project.module_source("ThisWorkbook", this_wb, vba_project.WORKBOOK_BASE), True)]
    for i in range(1, 5):
        modules.append((f"Sheet{i}", vba_project.module_source(f"Sheet{i}", "", vba_project.SHEET_BASE), True))
    modules.append(("PFDTools", vba_project.module_source("PFDTools", tools), False))
    out["vba"] = base64.b64encode(vba_project.build(modules)).decode("ascii")

    OUT.write_text(
        "// Generated by build_template.py from \"" + SRC.name + "\" - do not edit by hand.\n"
        "window.TEMPLATE = " + json.dumps(out, ensure_ascii=False) + ";\n",
        encoding="utf-8",
    )
    print(f"Wrote {OUT.name}: {OUT.stat().st_size // 1024} KB, red style ids: {len(red_xf)}")


if __name__ == "__main__":
    main()
