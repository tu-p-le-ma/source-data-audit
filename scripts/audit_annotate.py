#!/usr/bin/env python3
"""Lossless OOXML annotator + CP9 byte-exact validator for Source Data (.xlsx) audits.

Usage:
  audit_annotate.py <src_xlsx> <findings_json> [--out-dir <dir>]

findings_json schema:
{
  "overall_assessment": "...",
  "limitations": "...",
  "anomalies": [
    {
      "sheet": "exact original sheet name",
      "anchor_row": 14,
      "atype": "...",
      "location": "J14:Q15",
      "ranges_to_hl": ["J14:Q15"],
      "values": "...",
      "pattern": "...",
      "risk": "Severe|High|Medium|Low",
      "evidence": "...",
      "explanation": "...",
      "verification": "...",
      "manual": "Yes|No"
    }
  ]
}
"""
import argparse
import hashlib
import json
import os
import re
import zipfile
from collections import Counter, defaultdict
from copy import deepcopy
from pathlib import Path
from lxml import etree

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"m": MAIN_NS, "r": REL_NS, "rel": PKG_REL_NS}
RISK_ORDER = {"Severe": 0, "High": 1, "Medium": 2, "Low": 3}

DISCLAIMER = (
    "DISCLAIMER: This review is intended only for research data quality control and anomaly-pattern detection. "
    "The findings represent data-anomaly risks or clues requiring further verification and cannot independently "
    "establish research misconduct. Potential technical explanations may include measurement precision, rounding, "
    "formula-based calculations, instrument export formats, small sample size, experimental design, normalization "
    "procedures, or other legitimate analytical factors."
)


def col_to_idx(s: str) -> int:
    idx = 0
    for ch in s:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx


def idx_to_col(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(ord("A") + rem) + res
    return res


def parse_ref(ref: str):
    m = re.match(r"^\$?([A-Z]+)\$?(\d+)$", ref.strip())
    if not m:
        raise ValueError(f"Bad cell ref: {ref}")
    return col_to_idx(m.group(1)), int(m.group(2))


def expand_range(rng: str):
    rng = rng.strip()
    if ":" in rng:
        a, b = rng.split(":", 1)
        c1, r1 = parse_ref(a); c2, r2 = parse_ref(b)
        return [(c, r) for r in range(min(r1, r2), max(r1, r2) + 1) for c in range(min(c1, c2), max(c1, c2) + 1)]
    c, r = parse_ref(rng)
    return [(c, r)]


def utf16_len(s: str) -> int:
    return len(s.encode("utf-16-le")) // 2


def setup_styles(styles_root):
    fonts_el = styles_root.find("m:fonts", NS)
    fills_el = styles_root.find("m:fills", NS)
    borders_el = styles_root.find("m:borders", NS)
    cellxfs_el = styles_root.find("m:cellXfs", NS)
    orig_xf_count = len(cellxfs_el.findall("m:xf", NS))

    def add_fill(rgb):
        idx = len(fills_el.findall("m:fill", NS))
        f = etree.SubElement(fills_el, f"{{{MAIN_NS}}}fill")
        pf = etree.SubElement(f, f"{{{MAIN_NS}}}patternFill", patternType="solid")
        etree.SubElement(pf, f"{{{MAIN_NS}}}fgColor", rgb=rgb)
        etree.SubElement(pf, f"{{{MAIN_NS}}}bgColor", indexed="64")
        fills_el.set("count", str(idx + 1))
        return idx

    def add_font(name="Calibri", size="10", bold=False, color="FF000000", italic=False):
        idx = len(fonts_el.findall("m:font", NS))
        fn = etree.SubElement(fonts_el, f"{{{MAIN_NS}}}font")
        if bold: etree.SubElement(fn, f"{{{MAIN_NS}}}b")
        if italic: etree.SubElement(fn, f"{{{MAIN_NS}}}i")
        etree.SubElement(fn, f"{{{MAIN_NS}}}sz", val=str(size))
        etree.SubElement(fn, f"{{{MAIN_NS}}}color", rgb=color)
        etree.SubElement(fn, f"{{{MAIN_NS}}}name", val=name)
        fonts_el.set("count", str(idx + 1))
        return idx

    def clone_font_white(ofid):
        of = fonts_el.findall("m:font", NS)
        nf = deepcopy(of[ofid]) if ofid < len(of) else etree.Element(f"{{{MAIN_NS}}}font")
        oc = nf.find("m:color", NS)
        if oc is not None: nf.remove(oc)
        etree.SubElement(nf, f"{{{MAIN_NS}}}color", rgb="FFFFFFFF")
        idx = len(of); fonts_el.append(nf); fonts_el.set("count", str(idx + 1))
        return idx

    def add_border(color="FF8C8C8C"):
        idx = len(borders_el.findall("m:border", NS))
        b = etree.SubElement(borders_el, f"{{{MAIN_NS}}}border")
        for s in ("left", "right", "top", "bottom"):
            se = etree.SubElement(b, f"{{{MAIN_NS}}}{s}", style="thin")
            etree.SubElement(se, f"{{{MAIN_NS}}}color", rgb=color)
        etree.SubElement(b, f"{{{MAIN_NS}}}diagonal")
        borders_el.set("count", str(idx + 1))
        return idx

    def add_xf(fid, flid, bid, wrap=True, ha="left", va="top"):
        idx = len(cellxfs_el.findall("m:xf", NS))
        xf = etree.SubElement(cellxfs_el, f"{{{MAIN_NS}}}xf", numFmtId="0", fontId=str(fid), fillId=str(flid),
                              borderId=str(bid), xfId="0", applyFont="1", applyFill="1", applyBorder="1", applyAlignment="1")
        al = {"vertical": va, "horizontal": ha}
        if wrap: al["wrapText"] = "1"
        etree.SubElement(xf, f"{{{MAIN_NS}}}alignment", **al)
        cellxfs_el.set("count", str(idx + 1))
        return idx

    fl_lo = add_fill("FFFFF2CC"); fl_md = add_fill("FFF8CBAD"); fl_hi = add_fill("FFFFA6A6")
    fl_sv = add_fill("FFC00000"); fl_hd = add_fill("FF1F4E78"); fl_ti = add_fill("FFD9E1F2")
    fl_sb = add_fill("FFEDF2F8"); fl_wh = add_fill("FFFFFFFF"); fl_ds = add_fill("FFFCE4D6")
    f_hd = add_font(bold=True, color="FFFFFFFF"); f_ti = add_font(size="12", bold=True, color="FF1F4E78")
    f_sb = add_font(bold=True, color="FF1F4E78"); f_bd = add_font(size="9.5")
    f_bdb = add_font(size="9.5", bold=True); f_svw = add_font(size="9.5", bold=True, color="FFFFFFFF")
    f_ds = add_font(size="9.5", italic=True, color="FF5C2B0E")
    b_th = add_border("FFA6A6A6"); b_hd = add_border("FF1F4E78")
    st = {
        "title": add_xf(f_ti, fl_ti, b_hd, True, "left", "center"),
        "sec_title": add_xf(f_sb, fl_ti, b_th, True, "left", "center"),
        "hdr": add_xf(f_hd, fl_hd, b_hd, True, "center", "center"),
        "cell": add_xf(f_bd, fl_wh, b_th, True, "left", "top"),
        "cell_c": add_xf(f_bd, fl_wh, b_th, True, "center", "top"),
        "kpi_lbl": add_xf(f_sb, fl_sb, b_th, True, "left", "center"),
        "kpi_val": add_xf(f_bdb, fl_wh, b_th, True, "center", "center"),
        "disc": add_xf(f_ds, fl_ds, b_th, True, "left", "center"),
        "risk_Low": add_xf(f_bdb, fl_lo, b_th, True, "center", "center"),
        "risk_Medium": add_xf(f_bdb, fl_md, b_th, True, "center", "center"),
        "risk_High": add_xf(f_bdb, fl_hi, b_th, True, "center", "center"),
        "risk_Severe": add_xf(f_svw, fl_sv, b_th, True, "center", "center"),
    }
    ox = cellxfs_el.findall("m:xf", NS)[:orig_xf_count]
    wc, cc = {}, {}
    rm = {"Low": fl_lo, "Medium": fl_md, "High": fl_hi, "Severe": fl_sv}

    def get_hl_xf(os_, rk):
        k = (os_, rk)
        if k in cc: return cc[k]
        nxf = deepcopy(ox[os_] if os_ < len(ox) else ox[0])
        nxf.set("fillId", str(rm[rk])); nxf.set("applyFill", "1")
        if rk == "Severe":
            ofid = int(nxf.get("fontId", "0"))
            if ofid not in wc: wc[ofid] = clone_font_white(ofid)
            nxf.set("fontId", str(wc[ofid])); nxf.set("applyFont", "1")
        idx = len(cellxfs_el.findall("m:xf", NS)); cellxfs_el.append(nxf); cellxfs_el.set("count", str(idx + 1))
        cc[k] = idx
        return idx

    return st, get_hl_xf


def make_str(ref, text, s):
    c = etree.Element(f"{{{MAIN_NS}}}c", r=ref, t="inlineStr", s=str(s))
    t = etree.SubElement(etree.SubElement(c, f"{{{MAIN_NS}}}is"), f"{{{MAIN_NS}}}t")
    stxt = str(text)
    if stxt.startswith(" ") or stxt.endswith(" ") or "\n" in stxt:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = stxt
    return c


def make_num(ref, val, s):
    c = etree.Element(f"{{{MAIN_NS}}}c", r=ref, s=str(s))
    etree.SubElement(c, f"{{{MAIN_NS}}}v").text = str(val)
    return c


def get_or_create_row(sd_el, r_idx):
    for row in sd_el.findall("m:row", NS):
        r = int(row.get("r"))
        if r == r_idx: return row
        if r > r_idx:
            nr = etree.Element(f"{{{MAIN_NS}}}row", r=str(r_idx))
            sd_el.insert(list(sd_el).index(row), nr)
            return nr
    return etree.SubElement(sd_el, f"{{{MAIN_NS}}}row", r=str(r_idx))


def insert_cell_sorted(row_el, cell_el):
    cn, _ = parse_ref(cell_el.get("r"))
    for i, ch in enumerate(row_el):
        cref = ch.get("r")
        if cref:
            cc, _ = parse_ref(cref)
            if cc == cn: raise RuntimeError(f"NO-OVERWRITE VIOLATION: {cref}")
            if cc > cn:
                row_el.insert(i, cell_el)
                return
    row_el.append(cell_el)


def set_col_width(sh_root, col_idx, w):
    cols_el = sh_root.find("m:cols", NS)
    if cols_el is None:
        sd_el = sh_root.find("m:sheetData", NS)
        cols_el = etree.Element(f"{{{MAIN_NS}}}cols")
        sh_root.insert(list(sh_root).index(sd_el), cols_el)
    for col in cols_el.findall("m:col", NS):
        if int(col.get("min")) <= col_idx <= int(col.get("max")):
            return
    nc = etree.Element(f"{{{MAIN_NS}}}col", min=str(col_idx), max=str(col_idx), width=f"{w:.2f}", customWidth="1")
    for col in cols_el.findall("m:col", NS):
        if int(col.get("min")) > col_idx:
            cols_el.insert(list(cols_el).index(col), nc)
            return
    cols_el.append(nc)


def update_dimension(sh_root):
    sd_el = sh_root.find("m:sheetData", NS)
    mr, mc = 1, 1
    for row in sd_el.findall("m:row", NS):
        mr = max(mr, int(row.get("r")))
        for c in row.findall("m:c", NS):
            mc = max(mc, parse_ref(c.get("r"))[0])
    d = sh_root.find("m:dimension", NS)
    if d is not None:
        d.set("ref", f"A1:{idx_to_col(mc)}{mr}")


def normalize_rel_target(target: str) -> str:
    t = target.lstrip("/")
    return t if t.startswith("xl/") else f"xl/{t}"


def cp9_verify(src_path: Path, out_path: Path, orig_sheet_count: int):
    errors = []
    with zipfile.ZipFile(src_path, "r") as zs, zipfile.ZipFile(out_path, "r") as zo:
        for n in zo.namelist():
            if n.endswith(".xml") or n.endswith(".rels"):
                try:
                    etree.fromstring(zo.read(n))
                except Exception as e:
                    errors.append(f"Invalid XML {n}: {e}")
        for n in zs.namelist():
            if n.startswith("xl/media/") or n.startswith("xl/drawings/") or n == "xl/sharedStrings.xml":
                if hashlib.sha256(zs.read(n)).hexdigest() != hashlib.sha256(zo.read(n)).hexdigest():
                    errors.append(f"Protected asset modified: {n}")
        st_s = etree.fromstring(zs.read("xl/styles.xml"))
        st_o = etree.fromstring(zo.read("xl/styles.xml"))
        xfs_s = st_s.findall("m:cellXfs/m:xf", NS)
        xfs_o = st_o.findall("m:cellXfs/m:xf", NS)
        for i in range(len(xfs_s)):
            if etree.tostring(xfs_s[i]) != etree.tostring(xfs_o[i]):
                errors.append(f"Original cellXf[{i}] modified")
        wb_s = etree.fromstring(zs.read("xl/workbook.xml"))
        wb_o = etree.fromstring(zo.read("xl/workbook.xml"))
        ss = [s for s in wb_s.findall("m:sheets/m:sheet", NS) if s.get("name") != "Data Integrity Review Report"]
        so = wb_o.findall("m:sheets/m:sheet", NS)
        so_orig = [s for s in so if s.get("name") != "Data Integrity Review Report"]
        for s in so:
            if utf16_len(s.get("name")) > 31:
                errors.append(f"Tab name >31 UTF-16: {s.get('name')}")
        rels_s = {r.get("Id"): r.get("Target") for r in etree.fromstring(zs.read("xl/_rels/workbook.xml.rels")).findall("rel:Relationship", NS)}
        rels_o = {r.get("Id"): r.get("Target") for r in etree.fromstring(zo.read("xl/_rels/workbook.xml.rels")).findall("rel:Relationship", NS)}
        checked = hl = 0
        for a, b in zip(ss, so_orig):
            ra = etree.fromstring(zs.read(normalize_rel_target(rels_s[a.get(f"{{{REL_NS}}}id")])))
            rb = etree.fromstring(zo.read(normalize_rel_target(rels_o[b.get(f"{{{REL_NS}}}id")])))
            ma = [m.get("ref") for m in ra.findall("m:mergeCells/m:mergeCell", NS)]
            mb = [m.get("ref") for m in rb.findall("m:mergeCells/m:mergeCell", NS)]
            if ma != mb:
                errors.append(f"mergeCells changed on {a.get('name')}")
            cols_a = { (c.get("min"), c.get("max")): c.get("width") for c in ra.findall("m:cols/m:col", NS) }
            cols_b = { (c.get("min"), c.get("max")): c.get("width") for c in rb.findall("m:cols/m:col", NS) }
            for k, w in cols_a.items():
                if cols_b.get(k) != w:
                    errors.append(f"Original col width changed {a.get('name')} {k}")
            rows_a = { r.get("r"): r.get("ht") for r in ra.findall("m:sheetData/m:row", NS) if r.get("ht") is not None }
            rows_b = { r.get("r"): r.get("ht") for r in rb.findall("m:sheetData/m:row", NS) }
            for rk, ht in rows_a.items():
                if rows_b.get(rk) != ht:
                    errors.append(f"Original row height changed {a.get('name')} row {rk}")
            cb = {c.get("r"): c for c in rb.findall("m:sheetData/m:row/m:c", NS)}
            for ca in ra.findall("m:sheetData/m:row/m:c", NS):
                ref = ca.get("r"); x = cb.get(ref)
                if x is None:
                    errors.append(f"Missing original cell {a.get('name')}!{ref}")
                    continue
                checked += 1
                if ca.get("t") != x.get("t"):
                    errors.append(f"Type changed {a.get('name')}!{ref}")
                va, vb = ca.find("m:v", NS), x.find("m:v", NS)
                if (va is None) != (vb is None) or (va is not None and va.text != vb.text):
                    errors.append(f"Value changed {a.get('name')}!{ref}")
                fa, fb = ca.find("m:f", NS), x.find("m:f", NS)
                if (fa is None) != (fb is None) or (fa is not None and (fa.text != fb.text or dict(fa.attrib) != dict(fb.attrib))):
                    errors.append(f"Formula changed {a.get('name')}!{ref}")
                si_a, si_b = int(ca.get("s", "0")), int(x.get("s", "0"))
                if si_a != si_b:
                    hl += 1
                    for attr in ("numFmtId", "borderId", "xfId"):
                        if xfs_s[si_a].get(attr) != xfs_o[si_b].get(attr):
                            errors.append(f"Style {attr} changed {a.get('name')}!{ref}")
        rep_els = [s for s in so if s.get("name") == "Data Integrity Review Report"]
        if not rep_els:
            errors.append("Missing Data Integrity Review Report sheet")
        else:
            rep_xml_bytes = zo.read(normalize_rel_target(rels_o[rep_els[0].get(f"{{{REL_NS}}}id")]))
            if DISCLAIMER.encode("utf-8") not in rep_xml_bytes:
                errors.append("Missing verbatim CP9.6 disclaimer in Data Integrity Review Report")
    if errors:
        raise RuntimeError("CP9 FAILED:\n" + "\n".join(errors[:20]))
    return checked, hl


def annotate(src_path: Path, findings: dict, out_dir: Path):
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"{src_path.stem}_Audited.xlsx"
    anoms = sorted(findings.get("anomalies", []), key=lambda x: (RISK_ORDER[x["risk"]], x["sheet"], x.get("anchor_row", 1)))
    for i, a in enumerate(anoms, 1):
        a["no"] = i

    cell_risk = defaultdict(dict)
    sheet_counts = defaultdict(Counter)
    by_sheet = defaultdict(list)
    for a in anoms:
        sh = a["sheet"]; rk = a["risk"]
        sheet_counts[sh][rk] += 1
        by_sheet[sh].append(a)
        for rng in a.get("ranges_to_hl", []):
            for cr in expand_range(rng):
                prev = cell_risk[sh].get(cr)
                if prev is None or RISK_ORDER[rk] < RISK_ORDER[prev]:
                    cell_risk[sh][cr] = rk

    flagged = {sh for sh, c in sheet_counts.items() if c["Severe"] > 0 or c["High"] > 0}

    with zipfile.ZipFile(src_path, "r") as zin:
        styles_root = etree.fromstring(zin.read("xl/styles.xml"))
        st, get_hl_xf = setup_styles(styles_root)
        wb_root = etree.fromstring(zin.read("xl/workbook.xml"))
        wb_rels = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        ct_root = etree.fromstring(zin.read("[Content_Types].xml"))
        rid_tgt = {r.get("Id"): r.get("Target") for r in wb_rels.findall("rel:Relationship", NS)}

        orig_sheets = [s for s in wb_root.findall("m:sheets/m:sheet", NS) if s.get("name") != "Data Integrity Review Report"]
        rename_map = {}
        tgt_to_name = {}
        skipped_prefix = []
        for sh_el in orig_sheets:
            on = sh_el.get("name")
            cand = (on if on.startswith("⚠️") else f"⚠️{on}") if on in flagged else on
            if on in flagged and utf16_len(cand) > 31:
                final_n = on
                skipped_prefix.append(on)
            else:
                final_n = cand
            rename_map[on] = final_n
            sh_el.set("name", final_n)
            tgt = normalize_rel_target(rid_tgt[sh_el.get(f"{{{REL_NS}}}id")])
            tgt_to_name[tgt] = on

        sp = wb_root.find("m:sheets", NS)
        existing_rep = [s for s in sp.findall("m:sheet", NS) if s.get("name") == "Data Integrity Review Report"]
        if existing_rep:
            rep_el = existing_rep[0]
            new_rid = rep_el.get(f"{{{REL_NS}}}id")
            new_path = normalize_rel_target(rid_tgt[new_rid])
        else:
            new_sid = max(int(s.get("sheetId")) for s in sp.findall("m:sheet", NS)) + 1
            new_rid = f"rId{max(int(re.search(r'(\d+)$', r.get('Id')).group(1)) for r in wb_rels.findall('rel:Relationship', NS)) + 1}"
            existing_names = set(zin.namelist())
            fn_num = new_sid
            while f"xl/worksheets/sheet{fn_num}.xml" in existing_names:
                fn_num += 1
            new_path = f"xl/worksheets/sheet{fn_num}.xml"
            ns_el = etree.SubElement(sp, f"{{{MAIN_NS}}}sheet", name="Data Integrity Review Report", sheetId=str(new_sid))
            ns_el.set(f"{{{REL_NS}}}id", new_rid)
            etree.SubElement(wb_rels, f"{{{PKG_REL_NS}}}Relationship", Id=new_rid,
                             Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                             Target=f"worksheets/sheet{fn_num}.xml")
            etree.SubElement(ct_root, f"{{{CT_NS}}}Override", PartName=f"/{new_path}",
                             ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")

        mod_sheets = {}
        lhdr = ["No.", "Anomaly type", "Original location", "Involved values", "Anomaly pattern",
                "Risk level", "Evidence / rationale", "Possible reasonable explanation",
                "Recommended verification method", "Manual review required"]
        lwid = [6, 26, 28, 38, 38, 11, 44, 36, 34, 13]
        for tgt, on in tgt_to_name.items():
            if on not in by_sheet: continue
            sh_root = etree.fromstring(zin.read(tgt))
            sd_el = sh_root.find("m:sheetData", NS)
            occupied = set(); mc_ = 1; mr_ = 1
            for c in sd_el.findall("m:row/m:c", NS):
                cr = parse_ref(c.get("r")); occupied.add(cr); mc_ = max(mc_, cr[0]); mr_ = max(mr_, cr[1])
            for m_ in sh_root.findall("m:mergeCells/m:mergeCell", NS):
                for cr in expand_range(m_.get("ref")):
                    occupied.add(cr); mc_ = max(mc_, cr[0]); mr_ = max(mr_, cr[1])
            for c in sd_el.findall("m:row/m:c", NS):
                cr = parse_ref(c.get("r"))
                if cr in cell_risk[on]:
                    c.set("s", str(get_hl_xf(int(c.get("s", "0")), cell_risk[on][cr])))
            sc = mc_ + 3; sr = max(2, min(a.get("anchor_row", 2) for a in by_sheet[on]) - 1)
            n_rows = 2 + len(by_sheet[on])
            placed = False
            for try_c in range(sc, sc + 30):
                if all((cc, rr) not in occupied for rr in range(sr, sr + n_rows) for cc in range(try_c, try_c + 10)):
                    sc = try_c; placed = True; break
            if not placed:
                below_r = mr_ + 3
                if all((cc, rr) not in occupied for rr in range(below_r, below_r + n_rows) for cc in range(1, 11)):
                    sc = 1; sr = below_r; placed = True
            if not placed:
                print(f"WARN: Local explanation table could not be safely inserted on '{on}' (no blank region).")
                mod_sheets[tgt] = etree.tostring(sh_root, xml_declaration=True, encoding="UTF-8", standalone=True)
                continue
            for i, w in enumerate(lwid): set_col_width(sh_root, sc + i, w)
            tr = get_or_create_row(sd_el, sr)
            insert_cell_sorted(tr, make_str(f"{idx_to_col(sc)}{sr}", f"Data Integrity Anomaly Explanation Table for '{on}'", st["sec_title"]))
            for i in range(1, 10): insert_cell_sorted(tr, make_str(f"{idx_to_col(sc+i)}{sr}", "", st["sec_title"]))
            hr = get_or_create_row(sd_el, sr + 1)
            for i, ht in enumerate(lhdr): insert_cell_sorted(hr, make_str(f"{idx_to_col(sc+i)}{sr+1}", ht, st["hdr"]))
            for ia, a in enumerate(sorted(by_sheet[on], key=lambda x: x.get("anchor_row", 1))):
                rr = sr + 2 + ia; rw = get_or_create_row(sd_el, rr)
                vals = [a["no"], a["atype"], a["location"], a["values"], a["pattern"], a["risk"], a["evidence"], a["explanation"], a["verification"], a["manual"]]
                for i, v in enumerate(vals):
                    ref = f"{idx_to_col(sc+i)}{rr}"
                    if i == 0: insert_cell_sorted(rw, make_num(ref, v, st["cell_c"]))
                    elif i == 5: insert_cell_sorted(rw, make_str(ref, v, st[f"risk_{v}"]))
                    elif i == 9: insert_cell_sorted(rw, make_str(ref, v, st["cell_c"]))
                    else: insert_cell_sorted(rw, make_str(ref, v, st["cell"]))
            update_dimension(sh_root)
            mod_sheets[tgt] = etree.tostring(sh_root, xml_declaration=True, encoding="UTF-8", standalone=True)

        # Build master report sheet
        sh = etree.Element(f"{{{MAIN_NS}}}worksheet", nsmap={None: MAIN_NS, "r": REL_NS})
        etree.SubElement(sh, f"{{{MAIN_NS}}}dimension", ref="A1:K50")
        sv = etree.SubElement(etree.SubElement(sh, f"{{{MAIN_NS}}}sheetViews"), f"{{{MAIN_NS}}}sheetView", tabSelected="0", workbookViewId="0")
        etree.SubElement(sv, f"{{{MAIN_NS}}}pane", ySplit="11", topLeftCell="A12", activePane="bottomLeft", state="frozen")
        etree.SubElement(sv, f"{{{MAIN_NS}}}selection", pane="bottomLeft", activeCell="A12", sqref="A12")
        etree.SubElement(sh, f"{{{MAIN_NS}}}sheetFormatPr", defaultRowHeight="15")
        cols = etree.SubElement(sh, f"{{{MAIN_NS}}}cols")
        for i, w in enumerate([6, 24, 28, 28, 40, 42, 11, 48, 38, 36, 13], 1):
            etree.SubElement(cols, f"{{{MAIN_NS}}}col", min=str(i), max=str(i), width=f"{w:.2f}", customWidth="1")
        sd = etree.SubElement(sh, f"{{{MAIN_NS}}}sheetData")
        merges = []
        def add_row(r, h=None):
            a = {"r": str(r)}
            if h is not None: a["ht"] = str(h); a["customHeight"] = "1"
            return etree.SubElement(sd, f"{{{MAIN_NS}}}row", **a)

        cnt_r = Counter(a["risk"] for a in anoms)
        r1 = add_row(1, 28)
        r1.append(make_str("A1", f"Data Integrity Review Report — {src_path.name} (CP0–CP9 Audit)", st["title"]))
        for c in range(2, 12): r1.append(make_str(f"{idx_to_col(c)}1", "", st["title"]))
        merges.append("A1:K1")
        kpis = [
            ("Overall Assessment", findings.get("overall_assessment", "See findings below"), "Worksheets Reviewed", f"{len(orig_sheets)}"),
            ("Severe Records", cnt_r["Severe"], "Worksheets with Anomalies", f"{len(sheet_counts)}"),
            ("High Records", cnt_r["High"], "Worksheets Prefixed with ⚠️", len(flagged)),
            ("Medium Records", cnt_r["Medium"], "Low Records", cnt_r["Low"]),
            ("Total Records", len(anoms), "Original Data Preserved?", "YES (CP9 Verified)"),
        ]
        for off, (l1, v1, l2, v2) in enumerate(kpis, 2):
            rw = add_row(off, 19)
            rw.append(make_str(f"A{off}", l1, st["kpi_lbl"])); rw.append(make_str(f"B{off}", "", st["kpi_lbl"])); rw.append(make_str(f"C{off}", "", st["kpi_lbl"]))
            merges.append(f"A{off}:C{off}")
            if isinstance(v1, int):
                sk = st[f"risk_{l1.split()[0]}"] if l1.split()[0] in RISK_ORDER else st["kpi_val"]
                rw.append(make_num(f"D{off}", v1, sk))
            else: rw.append(make_str(f"D{off}", v1, st["kpi_val"]))
            rw.append(make_str(f"E{off}", "", st["kpi_val"])); rw.append(make_str(f"F{off}", "", st["kpi_val"]))
            merges.append(f"D{off}:F{off}")
            rw.append(make_str(f"G{off}", l2, st["kpi_lbl"])); rw.append(make_str(f"H{off}", "", st["kpi_lbl"]))
            merges.append(f"G{off}:H{off}")
            if isinstance(v2, int): rw.append(make_num(f"I{off}", v2, st["kpi_val"]))
            else: rw.append(make_str(f"I{off}", v2, st["kpi_val"]))
            rw.append(make_str(f"J{off}", "", st["kpi_val"])); rw.append(make_str(f"K{off}", "", st["kpi_val"]))
            merges.append(f"I{off}:K{off}")
        r7 = add_row(7, 28)
        r7.append(make_str("A7", "Major Limitations", st["kpi_lbl"])); r7.append(make_str("B7", "", st["kpi_lbl"])); merges.append("A7:B7")
        lim_text = findings.get("limitations", "Raw instrument exports unavailable.")
        if skipped_prefix:
            lim_text += f" | Tabs eligible for ⚠️ but kept unchanged (>31 UTF-16 code units): {', '.join(skipped_prefix)}."
        r7.append(make_str("C7", lim_text, st["cell"]))
        for c in range(4, 12): r7.append(make_str(f"{idx_to_col(c)}7", "", st["cell"]))
        merges.append("C7:K7")
        r8 = add_row(8, 40)
        r8.append(make_str("A8", DISCLAIMER, st["disc"]))
        for c in range(2, 12): r8.append(make_str(f"{idx_to_col(c)}8", "", st["disc"]))
        merges.append("A8:K8")
        r9 = add_row(9, 18)
        r9.append(make_str("A9", "Legend:", st["kpi_lbl"]))
        r9.append(make_str("B9", "Severe (dark red)", st["risk_Severe"]))
        r9.append(make_str("C9", "High (light red)", st["risk_High"]))
        r9.append(make_str("D9", "Medium (light orange)", st["risk_Medium"]))
        r9.append(make_str("E9", "Low (light yellow)", st["risk_Low"]))
        r9.append(make_str("F9", "⚠️ = Severe/High tab prefix (UTF-16 <=31 checked)", st["cell"]))
        for c in range(7, 12): r9.append(make_str(f"{idx_to_col(c)}9", "", st["cell"]))
        merges.append("F9:K9")
        add_row(10, 8)
        hdrs = ["No.", "Worksheet name", "Anomaly type", "Original location", "Involved values", "Anomaly pattern",
                "Risk level", "Evidence / rationale", "Possible reasonable explanation", "Recommended verification method", "Manual review required"]
        r11 = add_row(11, 28)
        for i, h in enumerate(hdrs, 1): r11.append(make_str(f"{idx_to_col(i)}11", h, st["hdr"]))
        cur_r = 12
        for a in anoms:
            rw = add_row(cur_r, 68)
            rw.append(make_num(f"A{cur_r}", a["no"], st["cell_c"]))
            rw.append(make_str(f"B{cur_r}", rename_map.get(a["sheet"], a["sheet"]), st["cell"]))
            rw.append(make_str(f"C{cur_r}", a["atype"], st["cell"]))
            rw.append(make_str(f"D{cur_r}", a["location"], st["cell"]))
            rw.append(make_str(f"E{cur_r}", a["values"], st["cell"]))
            rw.append(make_str(f"F{cur_r}", a["pattern"], st["cell"]))
            rw.append(make_str(f"G{cur_r}", a["risk"], st[f"risk_{a['risk']}"]))
            rw.append(make_str(f"H{cur_r}", a["evidence"], st["cell"]))
            rw.append(make_str(f"I{cur_r}", a["explanation"], st["cell"]))
            rw.append(make_str(f"J{cur_r}", a["verification"], st["cell"]))
            rw.append(make_str(f"K{cur_r}", a["manual"], st["cell_c"]))
            cur_r += 1
        last_t = max(12, cur_r - 1)
        etree.SubElement(sh, f"{{{MAIN_NS}}}autoFilter", ref=f"A11:K{last_t}")
        mc = etree.SubElement(sh, f"{{{MAIN_NS}}}mergeCells", count=str(len(merges)))
        for mr in merges: etree.SubElement(mc, f"{{{MAIN_NS}}}mergeCell", ref=mr)
        etree.SubElement(sh, f"{{{MAIN_NS}}}pageMargins", left="0.5", right="0.5", top="0.7", bottom="0.7", header="0.3", footer="0.3")
        update_dimension(sh)
        rep_xml = etree.tostring(sh, xml_declaration=True, encoding="UTF-8", standalone=True)

        with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/styles.xml": zout.writestr(item, etree.tostring(styles_root, xml_declaration=True, encoding="UTF-8", standalone=True))
                elif item.filename == "xl/workbook.xml": zout.writestr(item, etree.tostring(wb_root, xml_declaration=True, encoding="UTF-8", standalone=True))
                elif item.filename == "xl/_rels/workbook.xml.rels": zout.writestr(item, etree.tostring(wb_rels, xml_declaration=True, encoding="UTF-8", standalone=True))
                elif item.filename == "[Content_Types].xml": zout.writestr(item, etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True))
                elif item.filename in mod_sheets: zout.writestr(item, mod_sheets[item.filename])
                elif item.filename == new_path: continue
                else: zout.writestr(item, zin.read(item.filename))
            zout.writestr(new_path, rep_xml)

    checked, hl = cp9_verify(src_path, out_path, len(orig_sheets))
    print(f"CP9 PASS: {out_path} | {checked}/{checked} original cells byte-exact | {hl} highlighted | ⚠️ tabs={len(flagged)}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src_xlsx", help="Source .xlsx file")
    ap.add_argument("findings_json", help="Findings JSON file")
    ap.add_argument("--out-dir", default=None, help="Output folder (default: <src_parent>/audited)")
    args = ap.parse_args()
    src = Path(args.src_xlsx)
    findings = json.loads(Path(args.findings_json).read_text(encoding="utf-8"))
    out_dir = Path(args.out_dir) if args.out_dir else src.parent / "audited"
    annotate(src, findings, out_dir)


if __name__ == "__main__":
    main()
