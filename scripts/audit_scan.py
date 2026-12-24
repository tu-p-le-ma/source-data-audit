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
        s = f"{v:.15g}"
        if "e" in s or "E" in s:
            s = format(Decimal(s).normalize(), "f")
        if "." in s:
            s = s.rstrip("0").rstrip(".")
        return s
    except Exception:
        return str(raw)


def sig_digits_str(raw) -> str:
    s = clean_str(raw)
    if s.startswith("-"):
        s = s[1:]
    return s.replace(".", "").lstrip("0").rstrip("0")


def detect_small_rational_denom(vals):
    """Return smallest denominator d in 2..100 if >=70% of 3-4dp values fit k/d."""
    dec_vals = []
    for v in vals:
        _, fp = split_dec(v)
        if 3 <= len(fp) <= 4:
            dec_vals.append(abs(v))
    if len(dec_vals) < 4:
        return None
    for d in range(2, 101):
        hits = sum(1 for x in dec_vals if abs(x * d - round(x * d)) < 5e-3 * d and abs(x - round(x * d) / d) < 1.5e-4)
        if hits / len(dec_vals) >= 0.70:
            return d
    return None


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


_ROUTINE_FUNCS = {
    "AVERAGE", "AVERAGEA", "SUM", "STDEV", "STDEVP", "STDEV.S", "STDEV.P",
    "VAR", "VARP", "VAR.S", "VAR.P", "MEDIAN", "MIN", "MAX", "COUNT", "COUNTA",
    "SQRT", "TTEST", "T.TEST", "FTEST", "F.TEST", "ZTEST", "Z.TEST", "CHITEST",
    "LOG", "LOG10", "LN", "EXP", "POWER", "ABS", "ROUND", "ROUNDUP", "ROUNDDOWN",
    "CORREL", "PEARSON", "SLOPE", "INTERCEPT", "RSQ", "RANK", "PERCENTILE",
    "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC",
    "GEOMEAN", "HARMEAN", "DEVSQ", "PRODUCT", "SUMSQ", "SUMPRODUCT", "PI",
}
_RANDOM_RE = re.compile(r"\b(RAND|RANDBETWEEN|RANDARRAY)\s*\(", re.I)
_LOGIC_RE = re.compile(r"\b(IF|IFS|AND|OR|NOT|XOR|SWITCH|CHOOSE|IFERROR|IFNA)\s*\(", re.I)
_CELL_REF = r"(?:(?:'[^']+'|[A-Za-z0-9_.\-]+)!)?\$?[A-Z]{1,3}\$?\d+"
_DIRECT_COPY_RE = re.compile(rf"^\s*[+=]?\s*{_CELL_REF}\s*$")
_OFFSET_SCALE_RE = re.compile(
    rf"^\s*(?:{_CELL_REF}\s*([+\-*/])\s*([0-9]+(?:\.[0-9]+)?)|([0-9]+(?:\.[0-9]+)?)\s*([+\-*/])\s*{_CELL_REF})\s*$"
)
_PURE_LITERAL_OP_RE = re.compile(r"^\s*[\d.\s()+\-*/^]+\s*$")
_POW10_FACTORS = {10.0, 100.0, 1000.0, 10000.0, 100000.0, 1e6, 0.1, 0.01, 0.001}


def classify_residual_formula(f_s: str):
    """Return a list of suspicious residual-formula tags, or [] if routine."""
    s = f_s.strip()
    if s.startswith("="):
        s = s[1:].strip()
    tags = []
    if _RANDOM_RE.search(s):
        tags.append("random_generator")
    if _LOGIC_RE.search(s):
        tags.append("logical_conditional")
    if _DIRECT_COPY_RE.match(s):
        tags.append("direct_cell_copy")
    m_os = _OFFSET_SCALE_RE.match(s)
    if m_os:
        op = m_os.group(1) or m_os.group(4)
        num_str = m_os.group(2) or m_os.group(3)
        try:
            num_val = float(num_str)
        except ValueError:
            num_val = None
        if op in ("+", "-"):
            tags.append("hardcoded_offset")
        elif op in ("*", "/") and num_val not in _POW10_FACTORS and num_val != 1.0:
            tags.append("hardcoded_scale")
    elif not re.search(r"[A-Za-z]", s) and re.search(r"[+\-*/^]", s) and _PURE_LITERAL_OP_RE.match(s):
        tags.append("hardcoded_literal_arithmetic")
    if not tags:
        funcs = {m.group(1).upper() for m in re.finditer(r"\b([A-Z][A-Z0-9._]*)\s*\(", s, re.I)}
        unknown = sorted(funcs - _ROUTINE_FUNCS)
        if unknown:
            tags.append(f"non_standard_func:{','.join(unknown[:3])}")
    return tags


def scan_single(wb):
    findings = {
        "file": wb["file"],
        "sheets_overview": [wb["sheets"][n]["info"] for n in wb["order"]],
        "media_count": wb["media_count"],
        "formula_errors": [],
        "formula_omissions": [],
        "suspicious_residual_formulas": [],
        "hardcoded_summary_mismatches": [],
        "arithmetic_progressions": [],
        "fixed_ratio_templates": [],
        "back_calculated_means": [],
        "exact_duplicates": [],
        "trailing_sig_suffix_matches": [],
        "fractional_tail_matches": [],
        "col_offsets_or_high_r": [],
        "col_row_offset_blocks": [],
        "decimal_01_mult_col_shifts": [],
        "row_pair_offsets": [],
        "doubled_or_mirrored_rows": [],
        "horizontal_vector_dups": [],
        "large_int_mod1000": [],
        "last_nonzero_digit_skew": [],
        "two_dp_digit_patterns": [],
        "uniform_quantization": [],
        "floor_values_001": [],
        "sorted_rows_summary": [],
        "row_precision_shifts": [],
        "orphan_or_alignment_issues": [],
        "benign_dual_stratifications": [],
        "discrete_rational_cols": [],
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
    tail_dp_counts = Counter()
    sig_suffix_map = defaultdict(list)
    large_int_mod = defaultdict(list)
    sheet_col_vectors = {}  # (sheet, col) -> [(r, float_val, clean_s)]
    raw_entries = []  # for cross-file pooling
    large_int_entries = []  # (file, sheet, ref, int_val) for cross-file mod-1000 pooling

    for n in wb["order"]:
        sd = wb["sheets"][n]
        cmap = {c["ref"]: c for c in sd["cells"]}
        grid_r = defaultdict(dict)
        grid_c = defaultdict(dict)
        nz_digits = Counter()
        two_dp_fps = []
        sheet_raw_nz = []
        floor001 = []
        ratio_sigs = defaultdict(list)
        backcalc = []
        row_dps = defaultdict(list)
        col_headers = defaultdict(list)  # col -> [(r, lower_text)]
        for c in sd["cells"]:
            if c["t"] == "str" and c["raw"]:
                col_headers[c["c"]].append((c["r"], str(c["raw"]).strip().lower()))

        for c in sd["cells"]:
            f_s = c["f_res"]
            if f_s:
                if "#REF!" in f_s or "#DIV/0!" in f_s or c["t"] == "err":
                    findings["formula_errors"].append({"sheet": n, "ref": c["ref"], "formula": f_s, "cached": c["raw"], "issue": "error"})
                else:
                    rtags = classify_residual_formula(f_s)
                    if rtags:
                        findings["suspicious_residual_formulas"].append({
                            "sheet": n, "ref": c["ref"], "tags": rtags,
                            "formula": f_s[:120], "cached": c["raw"],
                        })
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
            if len(fp) == 2:
                two_dp_fps.append(fp)
            if v not in (0.0, 1.0, 100.0):
                val_map[sv].append({"sheet": n, "ref": c["ref"], "ip": ip, "fp": fp, "raw": sv})
                if len(fp) >= 3:
                    tail_dp_counts[len(fp)] += 1
                    if not fp.startswith("3333") and not fp.startswith("6666"):
                        tail_map[fp].append({"sheet": n, "ref": c["ref"], "c": c["c"], "ip": ip, "raw": sv})
                    raw_entries.append((wb["file"], n, c["ref"], sv, ip, fp))
                sd_s = sig_digits_str(c["raw"])
                if len(sd_s) >= 6 and not ("33333" in sd_s or "66666" in sd_s or "99999" in sd_s or "00000" in sd_s):
                    sig_suffix_map[sd_s[-6:]].append({"sheet": n, "ref": c["ref"], "raw": sv, "sig": sd_s})
                if not fp and abs(v) >= 1000 and v == int(v):
                    iv = int(v)
                    large_int_mod[iv % 1000].append({"sheet": n, "ref": c["ref"], "r": c["r"], "c": c["c"], "val": iv})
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

        # Two-decimal consecutive / repeated digit pattern check (keyboard-walk screening)
        if len(two_dp_fps) >= 20:
            n2 = len(two_dp_fps)
            asc_c = sum(1 for fp_ in two_dp_fps if int(fp_[1]) == int(fp_[0]) + 1)
            desc_c = sum(1 for fp_ in two_dp_fps if int(fp_[1]) == int(fp_[0]) - 1)
            rep_c = sum(1 for fp_ in two_dp_fps if fp_[0] == fp_[1])
            for kind, obs in (("asc_consecutive", asc_c), ("desc_consecutive", desc_c), ("repeated_digits", rep_c)):
                p0 = 0.10
                z = (obs - n2 * p0) / math.sqrt(n2 * p0 * (1.0 - p0))
                if obs / n2 >= 0.22 and z >= 3.0:
                    findings["two_dp_digit_patterns"].append({
                        "sheet": n, "kind": kind, "obs": obs, "n": n2,
                        "pct": round(100.0 * obs / n2, 1), "z": round(z, 2),
                    })

        # Discrete rational denominator detection per column (for CP6 false-positive filtering)
        for cc, rd in grid_c.items():
            if len(rd) >= 4:
                d_rat = detect_small_rational_denom(list(rd.values()))
                if d_rat is not None:
                    findings["discrete_rational_cols"].append({"sheet": n, "col": idx_to_col(cc), "denom": d_rat, "n": len(rd)})
            if len(rd) >= 10:
                sheet_col_vectors[(n, cc)] = [(r_, rd[r_], clean_str(cmap[f"{idx_to_col(cc)}{r_}"]["raw"])) for r_ in sorted(rd)]

        # Hardcoded (value-only) Mean/SD verification against adjacent horizontal or vertical replicates
        mean_hdr_re = re.compile(r"^(mean|avg|average)(\b|\s*\()", re.I)
        sd_hdr_re = re.compile(r"^(sd|stdev|std\.?\s*dev)(\b|\s*\()", re.I)
        for cc, hdrs in col_headers.items():
            hdrs_sorted = sorted(hdrs)
            if not any(mean_hdr_re.match(txt) for _, txt in hdrs_sorted):
                continue
            sd_hdrs_next = sorted(col_headers.get(cc + 1, []))
            for r_val in sorted(grid_c.get(cc, {})):
                ref_m = f"{idx_to_col(cc)}{r_val}"
                if cmap[ref_m]["f_res"]:
                    continue
                # Nearest preceding string header in column cc MUST be a Mean header (prevents cross-panel bleed)
                prev_hdrs = [(r_, txt) for r_, txt in hdrs_sorted if r_ < r_val]
                if not prev_hdrs or not mean_hdr_re.match(prev_hdrs[-1][1]):
                    continue
                hdr_row = prev_hdrs[-1][0]
                prev_sd = [(r_, txt) for r_, txt in sd_hdrs_next if r_ < r_val]
                sd_col = (cc + 1) if (prev_sd and abs(prev_sd[-1][0] - hdr_row) <= 1 and sd_hdr_re.match(prev_sd[-1][1])) else None
                rep_mean = grid_c[cc][r_val]
                # Case B: stacked vertical replicate block in column cc-1 starting at r_val
                v_vals = []
                if (cc - 1) in grid_c and r_val in grid_c[cc - 1] and (r_val + 1) in grid_c[cc - 1] and (r_val + 1) not in grid_c[cc]:
                    rr_cur = r_val
                    while rr_cur in grid_c[cc - 1] and (rr_cur == r_val or rr_cur not in grid_c[cc]):
                        v_vals.append(grid_c[cc - 1][rr_cur])
                        rr_cur += 1
                        if len(v_vals) >= 12:
                            break
                # Case A: horizontal replicate block immediately to the left on row r_val
                h_vals = []
                if len(v_vals) < 2:
                    cc_cur = cc - 1
                    while cc_cur >= 1 and cc_cur in grid_r[r_val]:
                        p_left = [txt for r_, txt in col_headers.get(cc_cur, []) if r_ <= r_val]
                        if p_left and (mean_hdr_re.match(p_left[-1]) or sd_hdr_re.match(p_left[-1])):
                            break
                        h_vals.append(grid_r[r_val][cc_cur])
                        cc_cur -= 1
                    h_vals.reverse()
                reps = v_vals if len(v_vals) >= 2 else h_vals
                orient = "vertical" if len(v_vals) >= 2 else "horizontal"
                if len(reps) >= 2:
                    t_mean = sum(reps) / len(reps)
                    tol = max(0.02, 0.01 * abs(t_mean))
                    if abs(rep_mean - t_mean) > tol:
                        omit0 = (len(reps) >= 3 and abs(rep_mean - sum(reps[1:]) / (len(reps) - 1)) < 1e-4)
                        findings["hardcoded_summary_mismatches"].append({
                            "sheet": n, "ref": ref_m, "kind": "Mean_omit_rep1" if omit0 else "Mean_mismatch",
                            "orient": orient, "n_reps": len(reps),
                            "reported": round(rep_mean, 6), "calc": round(t_mean, 6),
                        })
                    if sd_col and r_val in grid_c.get(sd_col, {}) and not cmap[f"{idx_to_col(sd_col)}{r_val}"]["f_res"]:
                        rep_sd = grid_c[sd_col][r_val]
                        if rep_sd >= 0 and len(reps) >= 2:
                            sd_s = math.sqrt(sum((x - t_mean) ** 2 for x in reps) / (len(reps) - 1))
                            sd_p = math.sqrt(sum((x - t_mean) ** 2 for x in reps) / len(reps))
                            sd_tol = max(0.02, 0.02 * max(sd_s, sd_p, 1e-9))
                            if min(abs(rep_sd - sd_s), abs(rep_sd - sd_p)) > sd_tol:
                                findings["hardcoded_summary_mismatches"].append({
                                    "sheet": n, "ref": f"{idx_to_col(sd_col)}{r_val}", "kind": "SD_mismatch",
                                    "orient": orient, "n_reps": len(reps),
                                    "reported": round(rep_sd, 6), "calc_sample": round(sd_s, 6), "calc_pop": round(sd_p, 6),
                                })

        # Orphan numeric cells separated by >=2 completely blank rows (no string headers in gap, <=2 cells on orphan row)
        str_rows = {c["r"] for c in sd["cells"] if c["t"] == "str" and c["raw"]}
        for cc, rd in grid_c.items():
            rs_s = sorted(rd)
            if len(rs_s) >= 8:
                for idx_g in range(len(rs_s) - 2, max(len(rs_s) - 4, 0), -1):
                    gap_r1, gap_r2 = rs_s[idx_g] + 1, rs_s[idx_g + 1] - 1
                    if rs_s[idx_g + 1] - rs_s[idx_g] >= 3 and (len(rs_s) - 1 - idx_g) <= 2:
                        if not any(rr_ in str_rows for rr_ in range(gap_r1, gap_r2 + 1)):
                            tail_rows = rs_s[idx_g + 1:]
                            if all(len(grid_r[tr_]) <= 3 and tr_ not in str_rows for tr_ in tail_rows):
                                orphans = [f"{idx_to_col(cc)}{r_}={clean_str(cmap[f'{idx_to_col(cc)}{r_}']['raw'])}" for r_ in tail_rows]
                                findings["orphan_or_alignment_issues"].append({
                                    "sheet": n, "kind": "orphan_cells_below_table", "col": idx_to_col(cc),
                                    "table_end_row": rs_s[idx_g], "orphans": orphans,
                                })
                        break

        # Benign dual-stratification check: 4 adjacent columns (A1, A2, B1, B2) with Counter(A1+A2) == Counter(B1+B2)
        cols_s = sorted(grid_c)
        for ci in range(len(cols_s) - 3):
            c0, c1_, c2_, c3_ = cols_s[ci], cols_s[ci + 1], cols_s[ci + 2], cols_s[ci + 3]
            if c1_ == c0 + 1 and c2_ == c1_ + 1 and c3_ == c2_ + 1:
                g0 = [round(v, 9) for v in grid_c[c0].values()]
                g1 = [round(v, 9) for v in grid_c[c1_].values()]
                g2 = [round(v, 9) for v in grid_c[c2_].values()]
                g3 = [round(v, 9) for v in grid_c[c3_].values()]
                if len(g0) >= 3 and len(g1) >= 3 and (len(g0) + len(g1)) >= 8 and Counter(g0 + g1) == Counter(g2 + g3):
                    findings["benign_dual_stratifications"].append({
                        "sheet": n,
                        "cols": f"{idx_to_col(c0)}:{idx_to_col(c3_)}",
                        "counts": [len(g0), len(g1), len(g2), len(g3)],
                        "total_n": len(g0) + len(g1),
                    })

        # Intra-column fixed row-offset (+k) block duplications and constant-step shifts (for cohort cols n>=20)
        for cc, rd in grid_c.items():
            if len(rd) < 20:
                continue
            by_v = defaultdict(list)
            for r_, v_ in rd.items():
                sv_ = clean_str(cmap[f"{idx_to_col(cc)}{r_}"]["raw"])
                if len(split_dec(sv_)[1]) >= 3 or len(sig_digits_str(sv_)) >= 4:
                    by_v[round(v_, 9)].append(r_)
            off_hits = defaultdict(list)
            for v_, rlist in by_v.items():
                if 2 <= len(rlist) <= 8:
                    rlist.sort()
                    for a_i in range(len(rlist)):
                        for b_i in range(a_i + 1, len(rlist)):
                            k_off = rlist[b_i] - rlist[a_i]
                            if k_off >= 5:
                                off_hits[k_off].append((rlist[a_i], rlist[b_i]))
            for k_off, pairs in sorted(off_hits.items(), key=lambda kv: -len(kv[1]))[:2]:
                if len(pairs) < 8:
                    continue
                pairs.sort()
                max_run = cur_run = 1
                for pi in range(1, len(pairs)):
                    if pairs[pi][0] == pairs[pi - 1][0] + 1:
                        cur_run += 1
                        max_run = max(max_run, cur_run)
                    else:
                        cur_run = 1
                adj_int_matches = adj_tot = 0
                if (cc + 1) in grid_c:
                    for r1_, r2_ in pairs:
                        if r1_ in grid_c[cc + 1] and r2_ in grid_c[cc + 1]:
                            adj_tot += 1
                            df = grid_c[cc + 1][r2_] - grid_c[cc + 1][r1_]
                            if abs(df - round(df)) < 1e-6:
                                adj_int_matches += 1
                r_min, r_max = pairs[0][0], pairs[-1][0]
                step_hits = 0
                for rr_ in range(r_min, r_max + 1):
                    if rr_ in rd and (rr_ + k_off) in rd:
                        df = rd[rr_ + k_off] - rd[rr_]
                        if abs(df) > 1e-9 and abs(df / 0.0025 - round(df / 0.0025)) < 1e-5:
                            step_hits += 1
                findings["col_row_offset_blocks"].append({
                    "sheet": n, "col": idx_to_col(cc), "offset": k_off,
                    "exact_pairs": len(pairs), "max_contiguous_run": max_run,
                    "step_0025_pairs_in_window": step_hits,
                    "adj_col_int_diffs": f"{adj_int_matches}/{adj_tot}" if adj_tot else "n/a",
                    "sample_range": f"{idx_to_col(cc)}{pairs[0][0]}:{idx_to_col(cc)}{pairs[-1][0]} vs +{k_off}",
                })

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
                        # Doubled or mirrored half-row cohort check (check exact even run or standard prefix 8/10/12/16/20)
                        if len(run) >= 8:
                            cand_lens = [L for L in (len(run), 20, 16, 12, 10, 8) if L <= len(run) and L % 2 == 0 and L >= 8]
                            seen_L = set()
                            for L in cand_lens:
                                if L in seen_L:
                                    continue
                                seen_L.add(L)
                                half = L // 2
                                rvs = [cd[x] for x in run[:L]]
                                left, right = rvs[:half], rvs[half:]
                                if len(set(left)) >= 3:
                                    kind_dm = None
                                    if left == right:
                                        kind_dm = "exact_doubled"
                                    elif left == right[::-1]:
                                        kind_dm = "exact_mirrored"
                                    elif Counter(left) == Counter(right):
                                        kind_dm = "multiset_doubled"
                                    if kind_dm:
                                        findings["doubled_or_mirrored_rows"].append({
                                            "sheet": n, "row": r,
                                            "rng": f"{idx_to_col(run[0])}{r}:{idx_to_col(run[L - 1])}{r}",
                                            "n": L, "kind": kind_dm, "half_vals": left[:6],
                                        })
                                        break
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
                    if 3 <= len(run) <= 20:
                        bvals = [grid_c[cc][r] for r in run]
                        dp4 = sum(1 for r in run if len(split_dec(cmap[f"{idx_to_col(cc)}{r}"]["raw"])[1]) >= 4)
                        dp5 = sum(1 for r in run if len(split_dec(cmap[f"{idx_to_col(cc)}{r}"]["raw"])[1]) >= 5)
                        if (len(run) == 3 and dp5 == 3 and len(set(bvals)) == 3) or (len(run) >= 4 and dp4 >= max(4, int(0.6 * len(run))) and len(set(bvals)) >= 3):
                            col_blocks.append((f"{idx_to_col(cc)}{run[0]}:{idx_to_col(cc)}{run[-1]}", len(run), bvals, dp5 == len(run)))
                    if rn is not None:
                        run = [rn]
        if len(col_blocks) <= 250:
            for i in range(len(col_blocks)):
                n1, l1, v1, hp1 = col_blocks[i]
                for j in range(i + 1, len(col_blocks)):
                    n2, l2, v2, hp2 = col_blocks[j]
                    if l1 != l2:
                        continue
                    m01 = sum(1 for a, b in zip(v1, v2) if abs(b - a) > 1e-9 and abs((b - a) * 10 - round((b - a) * 10)) < 1e-6)
                    if (l1 == 3 and hp1 and hp2 and m01 == 3) or (l1 >= 4 and m01 >= 4 and m01 / l1 >= 0.65):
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

        # Row-pair exact copy (n >= 4): pre-filter rows with >=4 numeric cols to avoid O(R^2) on huge 1-2 col omics tables
        rows = [r for r in sorted(grid_r) if len(grid_r[r]) >= 4]
        if len(rows) <= 600:
            for i in range(len(rows)):
                ra = rows[i]
                ga = grid_r[ra]
                for j in range(i + 1, len(rows)):
                    rb = rows[j]
                    gb = grid_r[rb]
                    sc = [c for c in ga if c in gb]
                    if len(sc) < 4:
                        continue
                    v1 = [ga[c] for c in sc]; v2 = [gb[c] for c in sc]
                    if len(set(v1)) < 2 or len(set(v2)) < 2:
                        continue
                    if all(abs(a - b) < 1e-9 for a, b in zip(v1, v2)):
                        findings["row_pair_offsets"].append({"sheet": n, "r1": ra, "r2": rb, "n": len(sc), "kind": "exact_copy"})
        else:
            # Fast O(R) exact full-row hash fallback for large >=4-col tables
            row_sig = defaultdict(list)
            for ra in rows:
                sc = sorted(grid_r[ra])
                vals_t = tuple(round(grid_r[ra][c], 9) for c in sc)
                if len(set(vals_t)) >= 2:
                    row_sig[(tuple(sc), vals_t)].append(ra)
            for (sc_t, _), rlist in row_sig.items():
                if len(rlist) >= 2:
                    findings["row_pair_offsets"].append({"sheet": n, "r1": rlist[0], "r2": rlist[1], "n": len(sc_t), "kind": "exact_copy"})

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

    # Fractional tail matches (>=4 dp with different integer parts), with discrete-rational & birthday-paradox filters
    rational_col_set = {(x["sheet"], col_to_idx(x["col"])) for x in findings["discrete_rational_cols"]}
    raw_4dp_hits = []
    for fp, recs in tail_map.items():
        if len(recs) < 2 or len(fp) < 4:
            continue
        non_rat = [r for r in recs if (r["sheet"], r["c"]) not in rational_col_set]
        if len(non_rat) < 2:
            continue
        ips = set(r["ip"] for r in non_rat)
        if len(ips) >= 2:
            rec_obj = {"tail": f".{fp}", "dp": len(fp), "count": len(non_rat), "locs": [f"{r['sheet']}!{r['ref']}={r['raw']}" for r in non_rat[:8]]}
            if len(fp) == 4 and len(non_rat) == 2:
                raw_4dp_hits.append(rec_obj)
            else:
                findings["fractional_tail_matches"].append(rec_obj)
    n4 = tail_dp_counts[4]
    exp_4dp = (n4 * (n4 - 1) / 2.0) / 10000.0
    if raw_4dp_hits and (len(raw_4dp_hits) > max(2.0, 1.5 * exp_4dp) or exp_4dp < 0.2):
        for obj in raw_4dp_hits:
            obj["exp_4dp_random"] = round(exp_4dp, 2)
            findings["fractional_tail_matches"].append(obj)
    findings["fractional_tail_matches"].sort(key=lambda x: (-x["dp"], -x["count"]))

    # Leading-digit edits / trailing significant-digit suffix matches (>=6 digits; adaptive >=8 on large omics tables)
    # Exclude single-column huge omics tables (>=500 rows, e.g., RNA-seq log2FC where log2(p/q)+int repeats naturally)
    huge_omics_sheets = {info["name"] for info in findings["sheets_overview"] if info["num_cells"] >= 2000 and info["max_r"] >= 500}
    total_sig_non_omics = sum(
        len([r for r in recs if r["sheet"] not in huge_omics_sheets])
        for recs in sig_suffix_map.values()
    )
    min_suf_len = 6 if total_sig_non_omics <= 1000 else 7
    for suf6, recs in sig_suffix_map.items():
        clean_recs = [r for r in recs if r["sheet"] not in huge_omics_sheets]
        distinct_raws = set(r["raw"] for r in clean_recs)
        if len(distinct_raws) < 2:
            continue
        max_lcp = 6
        for i_s in range(len(clean_recs)):
            for j_s in range(i_s + 1, len(clean_recs)):
                if clean_recs[i_s]["raw"] == clean_recs[j_s]["raw"]:
                    continue
                s1, s2 = clean_recs[i_s]["sig"], clean_recs[j_s]["sig"]
                k_ = 0
                while k_ < len(s1) and k_ < len(s2) and s1[-1 - k_] == s2[-1 - k_]:
                    k_ += 1
                if k_ > max_lcp:
                    max_lcp = k_
        if max_lcp >= min_suf_len:
            findings["trailing_sig_suffix_matches"].append({
                "suffix6": f"...{suf6}", "max_trailing_digits": max_lcp,
                "n_distinct": len(distinct_raws), "count": len(clean_recs),
                "locs": [f"{r['sheet']}!{r['ref']}={r['raw']}" for r in clean_recs[:8]],
            })
    findings["trailing_sig_suffix_matches"].sort(key=lambda x: (-x["max_trailing_digits"], -x["count"]))
    findings["trailing_sig_suffix_matches"] = findings["trailing_sig_suffix_matches"][:60]
    findings["exact_duplicates"] = findings["exact_duplicates"][:100]
    findings["fractional_tail_matches"] = findings["fractional_tail_matches"][:100]

    # Large-integer mod-1000 matches: BOTH cross-sheet AND intra-sheet (distinct columns)
    intra_mod_by_sheet = defaultdict(list)
    for mval, recs in large_int_mod.items():
        if len(recs) < 2 or mval == 0:
            continue
        sh_set = set(r["sheet"] for r in recs)
        if len(sh_set) >= 2:
            findings["large_int_mod1000"].append({"scope": "cross_sheet", "mod1000": mval, "n_sheets": len(sh_set), "count": len(recs), "locs": [f"{r['sheet']}!{r['ref']}={r['val']}" for r in recs[:8]]})
        else:
            sh_only = next(iter(sh_set))
            col_set = set(r["c"] for r in recs)
            if len(col_set) >= 2:
                same_row = len(set(r["r"] for r in recs)) < len(recs)
                intra_mod_by_sheet[sh_only].append((mval, same_row, recs))
    for sh_only, items in intra_mod_by_sheet.items():
        row_aligned = sum(1 for _, sr_, _ in items if sr_)
        if len(items) >= 3 or row_aligned >= 2:
            for mval, sr_, recs in items[:15]:
                findings["large_int_mod1000"].append({
                    "scope": "intra_sheet", "sheet": sh_only, "mod1000": mval,
                    "row_aligned": sr_, "count": len(recs),
                    "locs": [f"{r['sheet']}!{r['ref']}={r['val']}" for r in recs[:8]],
                })
    findings["large_int_mod1000"].sort(key=lambda x: (0 if x.get("row_aligned") else 1, -x["count"]))

    # Cross-sheet shared-cohort alignment check (detect row shifts / value typos in shared patient columns)
    sc_keys = list(sheet_col_vectors.keys())
    for i_k in range(len(sc_keys)):
        sh1, c1 = sc_keys[i_k]
        v1_list = sheet_col_vectors[(sh1, c1)]
        if len(v1_list) < 15:
            continue
        c1_mult = Counter(round(x[1], 6) for x in v1_list)
        if len(c1_mult) < 10:
            continue
        for j_k in range(i_k + 1, len(sc_keys)):
            sh2, c2 = sc_keys[j_k]
            if sh1 == sh2:
                continue
            v2_list = sheet_col_vectors[(sh2, c2)]
            if len(v2_list) < 15 or abs(len(v1_list) - len(v2_list)) > 3:
                continue
            c2_mult = Counter(round(x[1], 6) for x in v2_list)
            ov = sum((c1_mult & c2_mult).values())
            denom = max(len(v1_list), len(v2_list))
            if ov / denom >= 0.85:
                m1 = {r_: round(v_, 6) for r_, v_, _ in v1_list}
                m2 = {r_: round(v_, 6) for r_, v_, _ in v2_list}
                common_r = sorted(set(m1) & set(m2))
                exact_pos = sum(1 for r_ in common_r if m1[r_] == m2[r_])
                if len(v1_list) != len(v2_list) or (common_r and exact_pos / len(common_r) < 0.95):
                    findings["orphan_or_alignment_issues"].append({
                        "kind": "shared_cohort_row_shift_or_diff",
                        "col1": f"{sh1}!{idx_to_col(c1)} (n={len(v1_list)})",
                        "col2": f"{sh2}!{idx_to_col(c2)} (n={len(v2_list)})",
                        "multiset_overlap": f"{ov}/{denom}",
                        "row_aligned_exact": f"{exact_pos}/{len(common_r)}",
                    })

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
        for key in ("formula_errors", "formula_omissions", "suspicious_residual_formulas",
                    "hardcoded_summary_mismatches", "arithmetic_progressions",
                    "fixed_ratio_templates", "back_calculated_means", "col_offsets_or_high_r",
                    "col_row_offset_blocks", "decimal_01_mult_col_shifts", "row_pair_offsets",
                    "doubled_or_mirrored_rows", "horizontal_vector_dups", "large_int_mod1000",
                    "trailing_sig_suffix_matches", "exact_duplicates", "fractional_tail_matches",
                    "sorted_rows_summary", "row_precision_shifts", "last_nonzero_digit_skew",
                    "two_dp_digit_patterns", "uniform_quantization", "floor_values_001",
                    "orphan_or_alignment_issues", "benign_dual_stratifications", "discrete_rational_cols"):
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
