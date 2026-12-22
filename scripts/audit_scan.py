#!/usr/bin/env python3
"""Token-saving CP0-CP5 Source Data (.xlsx) scanner supporting single files and folder batches.

Uses stdlib + lxml only (no openpyxl required). Outputs compact scan_summary.json and scan_summary.md.
"""
import argparse
import json
import math
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path
from lxml import etree

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"m": MAIN_NS, "r": REL_NS, "rel": "http://schemas.openxmlformats.org/package/2006/relationships"}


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
    return (col_to_idx(m.group(1)), int(m.group(2))) if m else (0, 0)


def shift_formula(formula: str, dr: int, dc: int) -> str:
    def repl(m):
        ca, cs, ra, rs = m.groups()
        nc = col_to_idx(cs) + (0 if ca else dc)
        nr = int(rs) + (0 if ra else dr)
        return f"{ca}{idx_to_col(nc)}{ra}{nr}"
    return re.sub(r"(\$?)([A-Z]+)(\$?)(\d+)", repl, formula)


def clean_str(raw) -> str:
    try:
        v = float(raw)
        if not math.isfinite(v):
            return str(raw)
        s = f"{v:.12g}"
        if "e" in s or "E" in s:
            s = format(Decimal(s).normalize(), "f")
        if "." in s:
            s = s.rstrip("0").rstrip(".")
        return s
    except Exception:
        return str(raw)


def split_dec(raw):
    s = clean_str(raw)
    if s.startswith("-"):
        s = s[1:]
    if "." not in s:
        return s, ""
    return s.split(".", 1)


def parse_workbook(xlsx_path: str):
    with zipfile.ZipFile(xlsx_path, "r") as z:
        sst = []
        if "xl/sharedStrings.xml" in z.namelist():
            sr = etree.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sr.findall("m:si", NS):
                sst.append("".join(t.text or "" for t in si.iter(f"{{{MAIN_NS}}}t")))

        num_fmts = {0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 14: "mm-dd-yy", 49: "@"}
        cell_xfs = []
        if "xl/styles.xml" in z.namelist():
            st = etree.fromstring(z.read("xl/styles.xml"))
            nf_el = st.find("m:numFmts", NS)
            if nf_el is not None:
                for nf in nf_el.findall("m:numFmt", NS):
                    num_fmts[int(nf.get("numFmtId"))] = nf.get("formatCode")
            xfs_el = st.find("m:cellXfs", NS)
            if xfs_el is not None:
                for xf in xfs_el.findall("m:xf", NS):
                    fid = int(xf.get("numFmtId", "0"))
                    cell_xfs.append(num_fmts.get(fid, f"fmt_{fid}"))

        wb = etree.fromstring(z.read("xl/workbook.xml"))
        rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_tgt = {r.get("Id"): r.get("Target") for r in rels.findall("rel:Relationship", NS)}

        sheets = {}
        order = []
        for idx, sh in enumerate(wb.findall("m:sheets/m:sheet", NS), 1):
            name = sh.get("name")
            rid = sh.get(f"{{{REL_NS}}}id")
            tgt = rid_tgt[rid]
            if not tgt.startswith("xl/"):
                tgt = "xl/" + tgt.lstrip("/")
            root = etree.fromstring(z.read(tgt))
            merges = [m.get("ref") for m in root.findall("m:mergeCells/m:mergeCell", NS)]
            autofilter = root.find("m:autoFilter", NS) is not None
            frozen = any(p.get("state") == "frozen" for p in root.findall(".//m:pane", NS))
            cond_fmts = len(root.findall("m:conditionalFormatting", NS))
            data_vals = len(root.findall("m:dataValidations/m:dataValidation", NS))
            cells = []
            si_master = {}
            max_r = max_c = num_c = str_c = frm_c = 0
            for row in root.findall("m:sheetData/m:row", NS):
                for c in row.findall("m:c", NS):
                    ref = c.get("r")
                    cc, rr = parse_ref(ref)
                    t = c.get("t", "n")
                    s = int(c.get("s", "0"))
                    f_el = c.find("m:f", NS)
                    v_el = c.find("m:v", NS)
                    is_el = c.find("m:is", NS)
                    f_txt = f_el.text if f_el is not None else None
                    f_attr = dict(f_el.attrib) if f_el is not None else None
                    raw_v = v_el.text if v_el is not None else None
                    val, vt = None, "empty"
                    if t == "s" and raw_v is not None:
                        val = sst[int(raw_v)]; vt = "str"; str_c += 1
                    elif t == "inlineStr" and is_el is not None:
                        val = "".join(x.text or "" for x in is_el.iter(f"{{{MAIN_NS}}}t")); vt = "str"; str_c += 1
                    elif t == "str":
                        val = raw_v or ""; vt = "str"; str_c += 1
                    elif t == "b":
                        val = (raw_v == "1"); vt = "bool"
                    elif t == "e":
                        val = raw_v; vt = "err"
                    elif raw_v is not None:
                        val = raw_v; vt = "num"; num_c += 1
                    if f_el is not None:
                        frm_c += 1
                        if f_attr.get("t") == "shared" and f_txt is not None:
                            si_master[f_attr["si"]] = (rr, cc, f_txt)
                    if val is not None or f_el is not None:
                        max_r = max(max_r, rr); max_c = max(max_c, cc)
                        fmt = cell_xfs[s] if s < len(cell_xfs) else "General"
                        cells.append({"ref": ref, "r": rr, "c": cc, "t": vt, "raw": val, "f": f_txt, "f_attr": f_attr, "fmt": fmt, "s": s})
            for cell in cells:
                fa = cell["f_attr"] or {}
                if cell["f"] is None and fa.get("t") == "shared" and fa.get("si") in si_master:
                    mr, mc, mf = si_master[fa["si"]]
                    cell["f_res"] = shift_formula(mf, cell["r"] - mr, cell["c"] - mc)
                else:
                    cell["f_res"] = cell["f"]
            rels_p = tgt.replace("xl/worksheets/", "xl/worksheets/_rels/") + ".rels"
            sh_rels = []
            if rels_p in z.namelist():
                sr = etree.fromstring(z.read(rels_p))
                sh_rels = [r.get("Type").split("/")[-1] for r in sr.findall("rel:Relationship", NS)]
            sheets[name] = {
                "info": {
                    "idx": idx, "name": name, "utf16_len": len(name.encode("utf-16-le")) // 2,
                    "target": tgt, "max_r": max_r, "max_c": max_c,
                    "max_col": idx_to_col(max_c) if max_c else "",
                    "num_cells": num_c, "str_cells": str_c, "formulas": frm_c,
                    "merges": len(merges), "autofilter": autofilter, "frozen": frozen,
                    "cond_fmts": cond_fmts, "data_vals": data_vals, "rels": sh_rels,
                },
                "cells": cells, "merges": merges,
            }
            order.append(name)
        media = [i.filename for i in z.infolist() if i.filename.startswith("xl/media/")]
    return {"file": os.path.basename(xlsx_path), "path": str(xlsx_path), "sheets": sheets, "order": order, "media_count": len(media)}


def is_index_col(vals):
    if len(vals) < 3:
        return False
    if all(v == int(v) for v in vals):
        return all((vals[i + 1] - vals[i]) == 1 for i in range(len(vals) - 1))
    return False


def scan_single(wb):
    findings = {
        "file": wb["file"],
        "sheets_overview": [wb["sheets"][n]["info"] for n in wb["order"]],
        "media_count": wb["media_count"],
        "formula_errors": [],
        "formula_omissions": [],
        "arithmetic_progressions": [],
        "fixed_ratio_templates": [],
        "back_calculated_means": [],
        "exact_duplicates": [],
        "fractional_tail_matches": [],
        "col_offsets_or_high_r": [],
        "decimal_01_mult_col_shifts": [],
        "row_pair_offsets": [],
        "horizontal_vector_dups": [],
        "large_int_mod1000": [],
        "last_nonzero_digit_skew": [],
        "uniform_quantization": [],
        "floor_values_001": [],
        "sorted_rows_summary": [],
        "row_precision_shifts": [],
    }

    id_cells = set()
    for n in wb["order"]:
        by_col = defaultdict(list)
        for c in wb["sheets"][n]["cells"]:
            if c["t"] == "num" and not c["f_res"]:
                by_col[c["c"]].append(c)
        for cc, cs in by_col.items():
            cs_s = sorted(cs, key=lambda x: x["r"])
            if is_index_col([float(x["raw"]) for x in cs_s]):
                for x in cs_s:
                    id_cells.add((n, x["ref"]))

    val_map = defaultdict(list)
    tail_map = defaultdict(list)
    large_int_mod = defaultdict(list)
    raw_entries = []  # for cross-file pooling
    large_int_entries = []  # (file, sheet, ref, int_val) for cross-file mod-1000 pooling

    for n in wb["order"]:
        sd = wb["sheets"][n]
        cmap = {c["ref"]: c for c in sd["cells"]}
        grid_r = defaultdict(dict)
        grid_c = defaultdict(dict)
        nz_digits = Counter()
        sheet_raw_nz = []
        floor001 = []
        ratio_sigs = defaultdict(list)
        backcalc = []
        row_dps = defaultdict(list)

        for c in sd["cells"]:
            f_s = c["f_res"]
            if f_s:
                if "#REF!" in f_s or "#DIV/0!" in f_s or c["t"] == "err":
                    findings["formula_errors"].append({"sheet": n, "ref": c["ref"], "formula": f_s, "cached": c["raw"], "issue": "error"})
                else:
                    m = re.match(r"^AVERAGE\(([A-Z]+\d+):([A-Z]+\d+)\)$", f_s.strip(), re.I)
                    if m:
                        c1, r1 = parse_ref(m.group(1)); c2, r2 = parse_ref(m.group(2))
                        if r1 == r2 and r1 != c["r"]:
                            findings["formula_errors"].append({"sheet": n, "ref": c["ref"], "formula": f_s, "cached": c["raw"], "issue": "wrong_row"})
                        if c1 == c2 and c1 != c["c"]:
                            findings["formula_errors"].append({"sheet": n, "ref": c["ref"], "formula": f_s, "cached": c["raw"], "issue": "wrong_col"})
                        vals = [float(cmap[f"{idx_to_col(cc)}{rr}"]["raw"])
                                for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1)
                                if f"{idx_to_col(cc)}{rr}" in cmap and cmap[f"{idx_to_col(cc)}{rr}"]["t"] == "num"]
                        if vals and c["t"] == "num":
                            comp = sum(vals) / len(vals)
                            if abs(comp - float(c["raw"])) > 1e-6:
                                findings["formula_errors"].append({"sheet": n, "ref": c["ref"], "formula": f_s, "cached": c["raw"], "calc": comp, "issue": "cached_mismatch"})
                            if r1 == r2 == c["r"] and c2 + 1 < c["c"]:
                                om = [f"{idx_to_col(cc)}{r1}" for cc in range(c2 + 1, c["c"])
                                      if f"{idx_to_col(cc)}{r1}" in cmap and cmap[f"{idx_to_col(cc)}{r1}"]["t"] == "num"]
                                if om:
                                    findings["formula_omissions"].append({"sheet": n, "ref": c["ref"], "formula": f_s, "omitted": om})
                            # Fixed ratio & back-calculation checks for horizontal AVERAGE rows
                            if r1 == r2 == c["r"] and len(vals) >= 2 and comp != 0:
                                ratios = tuple(round(v / comp, 2) for v in vals)
                                exact_r = [v / comp for v in vals]
                                max_dev = max(abs(a - b) for a, b in zip(exact_r, ratios))
                                if max_dev < 0.005:
                                    ratio_sigs[ratios].append({"rng": f"{m.group(1)}:{m.group(2)}", "max_dev": round(max_dev, 4), "avg": clean_str(comp)})
                                in_decs = [len(split_dec(cmap[f"{idx_to_col(cc)}{r1}"]["raw"])[1])
                                           for cc in range(c1, c2 + 1)
                                           if f"{idx_to_col(cc)}{r1}" in cmap and cmap[f"{idx_to_col(cc)}{r1}"]["t"] == "num"]
                                if in_decs and max(in_decs) >= 9:
                                    for dp in range(0, 7):
                                        if abs(comp - round(comp, dp)) < 1e-10:
                                            backcalc.append({"ref": c["ref"], "rng": f"{m.group(1)}:{m.group(2)}", "avg": clean_str(comp), "dp": dp})
                                            break
                continue

            if c["t"] != "num" or (n, c["ref"]) in id_cells:
                continue
            v = float(c["raw"])
            sv = clean_str(c["raw"])
            ip, fp = split_dec(c["raw"])
            row_dps[c["r"]].append(len(fp))
            grid_r[c["r"]][c["c"]] = v
            grid_c[c["c"]][c["r"]] = v
            if v != 0.0:
                sheet_raw_nz.append(v)
            if abs(v - 0.01) < 1e-12:
                floor001.append(c["ref"])
            if len(fp) >= 2:
                nz_digits[fp[-1]] += 1
            if v not in (0.0, 1.0, 100.0):
                val_map[sv].append({"sheet": n, "ref": c["ref"], "ip": ip, "fp": fp, "raw": sv})
                if len(fp) >= 3 and not fp.startswith("3333") and not fp.startswith("6666"):
                    tail_map[fp].append({"sheet": n, "ref": c["ref"], "ip": ip, "raw": sv})
                if len(fp) >= 3:
                    raw_entries.append((wb["file"], n, c["ref"], sv, ip, fp))
                if not fp and abs(v) >= 1000 and v == int(v):
                    iv = int(v)
                    large_int_mod[iv % 1000].append({"sheet": n, "ref": c["ref"], "val": iv})
                    large_int_entries.append((wb["file"], n, c["ref"], iv))

        # Fixed ratio signatures (>=3 rows sharing exact ratio template)
        for sig, items in ratio_sigs.items():
            if len(items) >= 3:
                findings["fixed_ratio_templates"].append({"sheet": n, "ratios": list(sig), "n_rows": len(items), "sample": items[:3]})
        if len(backcalc) >= 3:
            findings["back_calculated_means"].append({"sheet": n, "n_rows": len(backcalc), "sample": backcalc[:5]})
        if len(floor001) >= 4:
            findings["floor_values_001"].append({"sheet": n, "count": len(floor001), "refs": floor001[:12]})

        # Uniform quantization check (e.g., all multiples of 0.2 or 0.5)
        if len(sheet_raw_nz) >= 20:
            for step in (0.2, 0.5):
                if all(abs(round(x / step) - x / step) < 1e-9 for x in sheet_raw_nz) and not all(x == int(x) for x in sheet_raw_nz):
                    findings["uniform_quantization"].append({"sheet": n, "step": step, "n_cells": len(sheet_raw_nz)})
                    break

        # Last non-zero digit check (1..9 only, avoiding Excel trailing-zero drop false positives)
        tot_nz = sum(nz_digits[str(d)] for d in range(1, 10))
        if tot_nz >= 30:
            exp = tot_nz / 9.0
            chi2 = sum((nz_digits[str(d)] - exp) ** 2 / exp for d in range(1, 10))
            if chi2 > 20.09:
                findings["last_nonzero_digit_skew"].append({"sheet": n, "n": tot_nz, "chi2": round(chi2, 2), "counts": {str(d): nz_digits[str(d)] for d in range(1, 10)}})

        # Arithmetic progressions & sorted-row check
        sorted_blocks = 0
        total_blocks = 0
        for r, cd in sorted(grid_r.items()):
            cs = sorted(cd)
            if len(cs) >= 3:
                vs = [cd[c] for c in cs]
                diffs = [vs[i + 1] - vs[i] for i in range(len(vs) - 1)]
                if len(set(vs)) > 1 and max(abs(d - diffs[0]) for d in diffs) < 1e-4:
                    findings["arithmetic_progressions"].append({"sheet": n, "row": r, "rng": f"{idx_to_col(cs[0])}{r}:{idx_to_col(cs[-1])}{r}", "step": round(diffs[0], 6)})
            if len(cs) >= 6:
                # Split contiguous runs of >=6
                run = [cs[0]]
                for c_next in cs[1:] + [None]:
                    if c_next is not None and c_next == run[-1] + 1:
                        run.append(c_next)
                    else:
                        if len(run) >= 6:
                            total_blocks += 1
                            rvs = [cd[x] for x in run]
                            if len(set(rvs)) >= 4 and rvs == sorted(rvs):
                                sorted_blocks += 1
                        if c_next is not None:
                            run = [c_next]
        if sorted_blocks >= 3:
            findings["sorted_rows_summary"].append({"sheet": n, "sorted_runs": sorted_blocks, "total_runs": total_blocks})

        # Column-pair constant offset / scaling / high r
        cols = sorted(grid_c)
        for i in range(len(cols)):
            for j in range(i + 1, len(cols)):
                ca, cb = cols[i], cols[j]
                sr = sorted(r for r in grid_c[ca] if r in grid_c[cb])
                if len(sr) < 4:
                    continue
                v1 = [grid_c[ca][r] for r in sr]; v2 = [grid_c[cb][r] for r in sr]
                if len(set(v1)) < 2 or len(set(v2)) < 2:
                    continue
                diffs = [b - a for a, b in zip(v1, v2)]
                if max(abs(d - diffs[0]) for d in diffs) < 1e-4:
                    findings["col_offsets_or_high_r"].append({"sheet": n, "cols": f"{idx_to_col(ca)} vs {idx_to_col(cb)}", "n": len(sr), "kind": "const_diff", "val": round(diffs[0], 6)})
                elif all(abs(a) > 1e-9 for a in v1):
                    rats = [b / a for a, b in zip(v1, v2)]
                    if max(abs(x - rats[0]) for x in rats) < 1e-3:
                        findings["col_offsets_or_high_r"].append({"sheet": n, "cols": f"{idx_to_col(ca)} vs {idx_to_col(cb)}", "n": len(sr), "kind": "const_ratio", "val": round(rats[0], 5)})

        # Vertical contiguous column-block 0.1-multiple decimal-tail shifts (>=4 dp)
        col_blocks = []
        for cc in cols:
            rs_all = sorted(grid_c[cc])
            if not rs_all:
                continue
            run = [rs_all[0]]
            for rn in rs_all[1:] + [None]:
                if rn is not None and rn == run[-1] + 1:
                    run.append(rn)
                else:
                    if 4 <= len(run) <= 20:
                        bvals = [grid_c[cc][r] for r in run]
                        dp4 = sum(1 for r in run if len(split_dec(cmap[f"{idx_to_col(cc)}{r}"]["raw"])[1]) >= 4)
                        if dp4 >= max(4, int(0.6 * len(run))) and len(set(bvals)) >= 3:
                            col_blocks.append((f"{idx_to_col(cc)}{run[0]}:{idx_to_col(cc)}{run[-1]}", len(run), bvals))
                    if rn is not None:
                        run = [rn]
        if len(col_blocks) <= 250:
            for i in range(len(col_blocks)):
                n1, l1, v1 = col_blocks[i]
                for j in range(i + 1, len(col_blocks)):
                    n2, l2, v2 = col_blocks[j]
                    if l1 != l2:
                        continue
                    m01 = sum(1 for a, b in zip(v1, v2) if abs((b - a) * 10 - round((b - a) * 10)) < 1e-6)
                    if m01 >= 4 and m01 / l1 >= 0.65:
                        diffs = [round(b - a, 4) for a, b in zip(v1, v2)]
                        findings["decimal_01_mult_col_shifts"].append({"sheet": n, "blk1": n1, "blk2": n2, "matched": m01, "n": l1, "diffs": diffs[:8]})

        # Horizontal 3-cell exact vector duplicates (>=3 dp, non-trivial values)
        hvec_map = defaultdict(list)
        for r, cd in grid_r.items():
            cs = sorted(cd)
            for k in range(len(cs) - 2):
                c0, c1_, c2_ = cs[k], cs[k + 1], cs[k + 2]
                if c1_ == c0 + 1 and c2_ == c1_ + 1:
                    refs = [f"{idx_to_col(x)}{r}" for x in (c0, c1_, c2_)]
                    strs = [clean_str(cmap[rf]["raw"]) for rf in refs]
                    dps = [len(split_dec(s)[1]) for s in strs]
                    if sum(1 for d in dps if d >= 3) >= 2 and sum(1 for x in (cd[c0], cd[c1_], cd[c2_]) if abs(x) >= 0.005) >= 2 and len(set(strs)) >= 2:
                        hvec_map[tuple(strs)].append(f"{refs[0]}:{refs[2]}")
        for vec, locs in hvec_map.items():
            if len(locs) >= 2:
                findings["horizontal_vector_dups"].append({"sheet": n, "vals": list(vec), "count": len(locs), "locs": locs[:6]})

        # Row-pair exact copy or constant diff (n >= 4)
        rows = sorted(grid_r)
        for i in range(len(rows)):
            for j in range(i + 1, len(rows)):
                ra, rb = rows[i], rows[j]
                sc = sorted(c for c in grid_r[ra] if c in grid_r[rb])
                if len(sc) < 4:
                    continue
                v1 = [grid_r[ra][c] for c in sc]; v2 = [grid_r[rb][c] for c in sc]
                if len(set(v1)) < 2 or len(set(v2)) < 2:
                    continue
                if all(abs(a - b) < 1e-9 for a, b in zip(v1, v2)):
                    findings["row_pair_offsets"].append({"sheet": n, "r1": ra, "r2": rb, "n": len(sc), "kind": "exact_copy"})

        # Row-level precision shift detection
        if len(row_dps) >= 6:
            low_dp_rows = [r for r, ds in sorted(row_dps.items()) if len(ds) >= 3 and sum(1 for d in ds if d <= 2) / len(ds) >= 0.8]
            high_dp_rows = [r for r, ds in sorted(row_dps.items()) if len(ds) >= 3 and sum(1 for d in ds if d >= 4) / len(ds) >= 0.8]
            if low_dp_rows and high_dp_rows:
                findings["row_precision_shifts"].append({"sheet": n, "low_dp_rows_0_2": low_dp_rows[:12], "high_dp_rows_4p": high_dp_rows[:12]})

    # Exact duplicates (dp >= 2, or cross-sheet)
    for sv, recs in val_map.items():
        if len(recs) < 2:
            continue
        _, fp = split_dec(sv)
        if len(fp) >= 3 or (len(fp) == 2 and len(recs) >= 3):
            findings["exact_duplicates"].append({"val": sv, "dp": len(fp), "count": len(recs), "locs": [f"{r['sheet']}!{r['ref']}" for r in recs[:10]]})
    findings["exact_duplicates"].sort(key=lambda x: (-x["dp"], -x["count"]))

    # Fractional tail matches (>=4 dp with different integer parts)
    for fp, recs in tail_map.items():
        if len(recs) < 2 or len(fp) < 4:
            continue
        ips = set(r["ip"] for r in recs)
        if len(ips) >= 2:
            findings["fractional_tail_matches"].append({"tail": f".{fp}", "dp": len(fp), "count": len(recs), "locs": [f"{r['sheet']}!{r['ref']}={r['raw']}" for r in recs[:8]]})
    findings["fractional_tail_matches"].sort(key=lambda x: (-x["dp"], -x["count"]))

    # Large-integer mod-1000 matches across distinct sheets (>=1000)
    for mval, recs in large_int_mod.items():
        if len(recs) < 2 or mval == 0:
            continue
        sh_set = set(r["sheet"] for r in recs)
        if len(sh_set) >= 2:
            findings["large_int_mod1000"].append({"mod1000": mval, "n_sheets": len(sh_set), "count": len(recs), "locs": [f"{r['sheet']}!{r['ref']}={r['val']}" for r in recs[:8]]})
    findings["large_int_mod1000"].sort(key=lambda x: (-x["n_sheets"], -x["count"]))

    return findings, raw_entries, large_int_entries


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("target", help="Path to a single .xlsx file or a folder containing .xlsx files")
    ap.add_argument("--out", default="audit_scan_out", help="Output directory for scan_summary.json/md")
    args = ap.parse_args()

    target = Path(args.target)
    if target.is_dir():
        files = sorted(p for p in target.glob("*.xlsx") if not p.name.startswith("~$") and not p.stem.endswith("_Audited"))
    else:
        files = [target]

    os.makedirs(args.out, exist_ok=True)
    all_results = []
    cross_val = defaultdict(list)
    cross_tail = defaultdict(list)
    cross_int_exact = defaultdict(list)
    cross_int_mod = defaultdict(list)

    for fp in files:
        wb = parse_workbook(str(fp))
        res, raw_entries, large_int_entries = scan_single(wb)
        all_results.append(res)
        for fn, sh, ref, sv, ip, fpart in raw_entries:
            cross_val[sv].append(f"{fn}|{sh}!{ref}")
            if len(fpart) >= 5 and not fpart.startswith("3333") and not fpart.startswith("6666"):
                cross_tail[fpart].append(f"{fn}|{sh}!{ref}={sv}")
        for fn, sh, ref, iv in large_int_entries:
            cross_int_exact[iv].append(f"{fn}|{sh}!{ref}")
            if iv % 1000 != 0:
                cross_int_mod[iv % 1000].append(f"{fn}|{sh}!{ref}={iv}")

    # Cross-file comparison (only when >1 file)
    cross_file_dups = []
    cross_file_tails = []
    cross_file_int_dups = []
    cross_file_int_mod = []
    if len(files) > 1:
        for sv, locs in cross_val.items():
            fset = set(x.split("|")[0] for x in locs)
            if len(fset) >= 2:
                cross_file_dups.append({"val": sv, "n_files": len(fset), "locs": locs[:10]})
        for fp_, locs in cross_tail.items():
            fset = set(x.split("|")[0] for x in locs)
            if len(fset) >= 2:
                cross_file_tails.append({"tail": f".{fp_}", "n_files": len(fset), "locs": locs[:10]})
        for iv, locs in cross_int_exact.items():
            fset = set(x.split("|")[0] for x in locs)
            if len(fset) >= 2:
                cross_file_int_dups.append({"val": iv, "n_files": len(fset), "locs": locs[:10]})
        for mv, locs in cross_int_mod.items():
            fset = set(x.split("|")[0] for x in locs)
            if len(fset) >= 2:
                cross_file_int_mod.append({"mod1000": mv, "n_files": len(fset), "count": len(locs), "locs": locs[:10]})
        cross_file_int_mod.sort(key=lambda x: (-x["n_files"], -x["count"]))

    summary = {"files_scanned": len(files), "results": all_results,
               "cross_file_exact_duplicates": cross_file_dups[:100],
               "cross_file_tail_matches_5dp": cross_file_tails[:100],
               "cross_file_large_int_exact": cross_file_int_dups[:100],
               "cross_file_large_int_mod1000": cross_file_int_mod[:150]}

    out_json = Path(args.out) / "scan_summary.json"
    out_md = Path(args.out) / "scan_summary.md"
    out_json.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = [f"# Source Data Scan Summary ({len(files)} file(s))\n"]
    for r in all_results:
        lines.append(f"## {r['file']} (sheets={len(r['sheets_overview'])}, media={r['media_count']})")
        for key in ("formula_errors", "formula_omissions", "arithmetic_progressions",
                    "fixed_ratio_templates", "back_calculated_means", "col_offsets_or_high_r",
                    "decimal_01_mult_col_shifts", "row_pair_offsets", "horizontal_vector_dups",
                    "large_int_mod1000", "exact_duplicates", "fractional_tail_matches",
                    "sorted_rows_summary", "row_precision_shifts", "last_nonzero_digit_skew",
                    "uniform_quantization", "floor_values_001"):
            if r[key]:
                lines.append(f"- **{key}**: {len(r[key])} hit(s) — e.g. `{str(r[key][0])[:180]}`")
        lines.append("")
    if len(files) > 1:
        lines.append(f"## Cross-File Comparison")
        lines.append(f"- Exact duplicates (>=3 dp): **{len(cross_file_dups)}**")
        lines.append(f"- Fractional-tail matches (>=5 dp): **{len(cross_file_tails)}**")
        lines.append(f"- Large-integer exact matches (>=1000): **{len(cross_file_int_dups)}**")
        lines.append(f"- Large-integer mod-1000 matches (>=1000): **{len(cross_file_int_mod)}**")
    out_md.write_text("\n".join(lines), encoding="utf-8")
    print(f"Scanned {len(files)} file(s). Saved {out_json} and {out_md}")


if __name__ == "__main__":
    main()
