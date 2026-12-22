---
name: source-data-audit
description: "Manual- or path-triggered CP0–CP9 research Source Data (.xlsx) integrity and statistical consistency audit skill using a portable local Python OOXML engine (stdlib + lxml) plus expert review. Supports single .xlsx files or entire folders (with cross-file comparison), preserves all original values, formulas, styles, and embedded media byte-for-byte via zipfile+lxml, highlights flagged cells, adds right-side horizontal explanation tables, builds a Data Integrity Review Report, safely prefixes Severe/High tabs with ⚠️, runs CP9 byte-exact validation, and saves <name>_Audited.xlsx inside a new `audited/` subfolder next to the original file(s). Trigger whenever the user supplies .xlsx path(s) or a folder and asks to audit Source Data, run CP0–CP9 checks, or screen experimental spreadsheets for numerical or statistical anomalies."
license: MIT
compatibility: "Requires Python 3.9+ with lxml"
---

# Source Data Integrity Audit (CP0–CP9)

Execute a rigorous, non-interactive, lossless **CP0 → CP9** research data integrity audit on one or more `.xlsx` workbooks using the bundled local Python engine (`zipfile + lxml`, zero re-encoding loss for TIFF/PNG media, charts, and Excel OOXML extensions).

## Prerequisites & Bundled Scripts

All scripts are bundled inside this skill's `scripts/` directory (resolve paths relative to the directory containing this `SKILL.md`). Requires Python 3 with `lxml` (`python3 -B` is recommended so bytecode caches are never written into read-only skill directories).

- **CP0–CP5 Scanner (single file or folder batch + cross-file comparison):**
  `scripts/audit_scan.py`
  ```bash
  python3 -B <skill_dir>/scripts/audit_scan.py <file_or_folder> --out <work_dir>
  ```
  Outputs compact `scan_summary.json` and `scan_summary.md` so large workbooks never bloat agent context.

- **CP7–CP9 Lossless OOXML Annotator + Built-in CP9 Validator:**
  `scripts/audit_annotate.py`
  ```bash
  python3 -B <skill_dir>/scripts/audit_annotate.py <src_xlsx> <findings_json> --out-dir <parent_dir>/audited
  ```
  Writes `<parent_dir>/audited/<stem>_Audited.xlsx` and automatically executes CP9 byte-exact integrity validation.

## Output Folder Rule (Mandatory)

- **Never modify or overwrite the original `.xlsx` file(s).**
- Create a subfolder named **`audited/`** inside the **original file's parent directory** (reuse if it already exists) and save all **`<stem>_Audited.xlsx`** outputs (plus `batch_summary.json` when auditing multiple files) inside `<parent_dir>/audited/`.
- If `<parent_dir>` is restricted by an execution sandbox, stage input files in a writable scratch/temp directory, run all scanning and annotation locally, and transfer only the validated `*_Audited.xlsx` files to `<parent_dir>/audited/`.

## Execution Controller (Rules 0.1–0.4)

Execute **CP0 → CP1 → CP2 → CP3 → CP4 → CP5 → CP6 → CP7 → CP8 → CP9** sequentially in one automatic run.

- **0.1 Non-Interactive Rule:**
  - Do not ask whether to continue, which worksheet to analyze, which anomaly type to inspect, whether to add annotations, whether to create the summary worksheet, or which analysis option to choose.
  - Do not pause after one worksheet or checkpoint; do not ask multiple-choice confirmation questions between checkpoints.
- **0.2 Ambiguity Handling Rule:**
  - Apply the most conservative reasonable interpretation, record uncertainty, downgrade confidence/risk when appropriate, and continue.
  - Use the exact phrase when warranted:
    `Cannot be determined from the current workbook alone; manual verification recommended.`
- **0.3 Hard-Failure Rule:**
  - Stop before CP9 only on an unrecoverable technical failure (workbook unreadable, all workbook operations blocked, output cannot be saved). If a single operation fails, log it, apply the safest fallback, and continue.
- **0.4 Checkpoint Status:**
  - Internally assign each checkpoint `PASS`, `PASS_WITH_WARNINGS`, or `FAILED`. `PASS_WITH_WARNINGS` proceeds automatically to the next checkpoint.

## Original-Data Protection Baseline

Strictly read-only protected components: original values, original formulas, cached values, displayed precision, `numFmtId`/number formats, fonts, borders, fills (except cloned highlight style on flagged cells), row heights, column widths, merged cells, filters, frozen panes, charts, comments, data validation, conditional formatting, drawings, embedded TIFF/PNG media, `sharedStrings.xml`, and existing worksheet layout.

Never insert or delete rows/columns, move or overwrite original cells, or alter column widths inside original data regions.

## Checkpoints (CP0–CP9)

### CP0 — Workbook Initialization & Protection Baseline
Run `scripts/audit_scan.py`. Map every worksheet (name, UTF-16 length, used range, numeric/string/formula counts, merges, filters, frozen panes, conditional formatting, data validation, drawings/media). Distinguish numeric worksheets from image-only/drawing worksheets.

### CP1 — Data-Region & Experimental-Structure Mapping
Classify numeric regions into:
- **Raw-like measurements** (qPCR Ct, Western blot densitometry, Transwell counts, CCK-8/viability, animal experiments/body weight/tumor volume, flow cytometry, RNA-seq, ELISA, IHC/ImageJ, luciferase assays);
- **Formula-derived values** (analyze separately to check whether repetition follows from the formula);
- **Summary statistics** (Mean, SD, SEM, percentages, fold change, normalized values, ratios);
- **Identifiers / dates / indices** (exclude from anomaly screening unless they represent measurements).

### CP2 — Duplicate & Decimal-Pattern Screening
- **Exact duplicates:** intra-sheet, cross-sheet, and **cross-file** (when given a folder), comparing raw XML float strings first. Record adjacency, group/sample/timepoint/batch context, and formula status.
- **Horizontal vector duplicates:** screen 3+ adjacent-column exact row-vector matches across distinct rows/groups (e.g., multi-gene patient profiles).
- **Decimal-place anomalies:** screen (1) exact duplicates; (2–5) same integer + first 1–4+ decimal digits; (6–8) different integers + identical consecutive 2–4+ decimal digits; (9) different integers + identical full fractional part; (10) repeated decimal templates across samples.
- **Expected-frequency reference:** use `~10^-k` for a specified `k`-digit sequence under a uniform-digit reference, adjusted for `C(N,2)` comparisons, rounding, instrument precision, and formula dependence.
- **Empirical checks:**
  - *Row-clustered precision shifts* (e.g., row 1 has 0–2 dp while subsequent rows have 3–9 dp).
  - *Uniform quantization* (e.g., all values exact multiples of `0.2` or `0.5`) — usually `Low`.
  - *Repeated floor placeholders* (e.g., exact `0.01` mixed among high-precision floats).
  - *Trailing-zero-aware last-digit check:* Excel/XML drops trailing zeros; **exclude `'0'` and test digits `1–9` only** (`χ² > 20.09`, df=8, p < 0.01) both per sheet and per assay sub-block.

### CP3 — Arithmetic, Formula, Copy-Trace & Relationship Screening
- Test fixed additive/subtractive offsets (`A = B ± c`), multiplicative/divisive scaling (`A = B × c` or `÷ c`), uniform offsets, mirror/shifted relationships, repeated residuals/noise, high correlation (`r > 0.999`), and overlap after sorting/rank matching.
- **Empirical checks:**
  - *Arithmetic progressions* across rows/columns (constant step `< 1e-4`).
  - *Fixed multiplicative ratio templates* across replicate rows without scaling formulas (e.g., `[0.85, 0.95, 1.05, 1.15, 1.00] × mean`).
  - *Back-calculated replicates:* high-precision (9–16 dp) inputs whose `AVERAGE` equals an exact short decimal (0–6 dp) or simple fraction.
  - *Integer-shifted fractional tails:* `≥4–5 dp` tails differing by exact integers across distinct metrics/groups/sheets/files.
  - *0.1-multiple decimal-tail shifts:* paired columns of `≥4 dp` values differing by exact multiples of `0.1` (identical final 3 of 4 decimal digits, e.g., `1.8568 → 0.8568`, `5.4169 → 4.8169`).
  - *Large-integer `mod 1000` / `mod 100` shifts:* integers `≥ 1,000` (e.g., flow cytometry cell counts) sharing identical last 3 (or 2) digits across distinct groups, panels, or files (exact multiples of 1,000 or 100).
  - *Per-day monotonic ascending sorting* in longitudinal animal/tumor cohorts.
- High correlation alone is not evidence of an anomaly; inspect biological, normalization, and formula explanations first.

### CP4 — Statistical Consistency Review
- Expand Excel shared formulas (`t="shared"`). Check `#REF!`, `#DIV/0!`, wrong row/column references, cached vs recalculated discrepancies, and **silent omission of adjacent populated numeric replicates in `AVERAGE(...)`**.
- Verify Mean/SD/SEM, totals, ratios, fold changes, `TTEST` formulas, and unusually low replicate variance where raw values are present.
- **Domain-formula check:** when linked sheets exist, verify implied biological formulas (e.g., cytotoxicity specific lysis `(Co-culture − T alone) / (100 − T alone) × 100`).
- Do not infer significance, statistical test type, sample size, or paired structure unless supported by the workbook.

### CP5 — Biological & Experimental-Logic Review (and Optional Targeted PDF Check)
- Review group ordering, control baselines, time/dose-response trends, impossible jumps, label swaps, and scale discrepancies.
- Distinguish: (1) directly demonstrated numerical inconsistency; (2) statistically unusual pattern; (3) biologically unusual but possible pattern; (4) pattern that cannot be assessed from the workbook alone.
- **Token-saving PDF rule:** never process whole PDFs blindly; inspect only targeted suspect pages/figures if provided by the user.

### CP6 — Evidence Consolidation & Risk Classification
Build `findings.json` using neutral, cautious wording (**never allege fabrication, falsification, manipulation, or research misconduct**).

- **Evidence hierarchy:** (1) directly verifiable calculation inconsistency; (2) repeated numerical relationship; (3) repeated structural anomaly; (4) statistically unlikely pattern; (5) isolated coincidence.
- **Multi-anomaly cells:** consolidate into one primary record where appropriate, list all anomaly tags, highlight by highest risk level.
- **Mandatory false-positive filter before escalating:**
  - Exclude within-column repeating decimal substrings caused by per-donor normalization to a common control denominator.
  - Exclude low-significant-digit scientific notation repeats (e.g., 2-sig-fig qPCR `2^-ΔCt` values like `1.5e-7`, `3.7e-7`).
  - Exclude short-tail collisions within random expectation `C(N,2) × 10^-k`.
  - Downgrade row-clustered export precision, fixed integer denominators (`0.2%`), and 1-dp small-N ties to `Low`/`Medium`.
  - Note clearly when cross-panel overlap could represent an intentional shared reference cohort.
- **Risk tiers:**
  - `Low`: weak pattern, plausibly chance, rounding, or format difference.
  - `Medium`: unusual pattern (e.g., systematic row-1 precision shift, widespread per-day ascending sorting, unexplained control ties) warranting manual verification.
  - `High`: multiple/repeated observations giving substantial non-random evidence (e.g., severe terminal-digit skew across assay blocks, repeated 3-variable row duplicates, cross-model 7-dp duplicates, linked-sheet formula mismatches, back-calculated replicates).
  - `Severe`: strong, directly demonstrable problems (definite calculation errors materially affecting results, arithmetic progressions, widespread fixed-ratio templates, full-block/full-column exact duplicates, systematic cross-panel `0.1`-multiple or `mod 1000` shifts).
- **`findings.json` schema:**
  ```json
  {
    "overall_assessment": "...",
    "limitations": "...",
    "anomalies": [
      {
        "sheet": "exact original sheet name",
        "anchor_row": 5,
        "atype": "concise anomaly category",
        "location": "human-readable cell/range description",
        "ranges_to_hl": ["A1:B5", "D10"],
        "values": "exact original values",
        "pattern": "concise pattern summary",
        "risk": "Severe|High|Medium|Low",
        "evidence": "factual numeric evidence",
        "explanation": "possible benign/technical explanations",
        "verification": "recommended raw-data verification step",
        "manual": "Yes|No"
      }
    ]
  }
  ```

### CP7 — Annotate Original Worksheets
Run `scripts/audit_annotate.py`.
- Highlight colors: `Low` → `#FFF2CC` (light yellow), `Medium` → `#F8CBAD` (light orange), `High` → `#FFA6A6` (light red), `Severe` → `#C00000` (dark red with cloned white font preserving original font face/size/bold/italic).
- Insert **horizontal local explanation tables** (10 fixed columns, 1 anomaly per row, never vertical cards) in verified blank right-side space (`≥2` blank-column buffer; auto-shifts past empty formatted cells; omits and logs if no blank space exists):
  `No. | Anomaly type | Original location | Involved values | Anomaly pattern | Risk level | Evidence / rationale | Possible reasonable explanation | Recommended verification method | Manual review required`
- Adjust column widths only on newly created explanation-table columns.

### CP8 — Master Summary Report & Worksheet-Level Flags
`scripts/audit_annotate.py` creates/rebuilds **`Data Integrity Review Report`** with:
- 11 fixed columns, 1 anomaly per row, sorted `Severe → High → Medium → Low`, frozen header, autoFilter, borders, wrapped text, and risk color coding:
  `No. | Worksheet name | Anomaly type | Original location | Involved values | Anomaly pattern | Risk level | Evidence / rationale | Possible reasonable explanation | Recommended verification method | Manual review required`
- Top KPI summary (overall assessment, risk counts, worksheets reviewed/with anomalies, exact duplicates, decimal-pattern anomalies, arithmetic/relationship anomalies, definite calculation errors, major limitations), verbatim CP9.6 disclaimer, 4-category synthesis, and full worksheet coverage matrix.
- Prepend `⚠️` to original worksheet names containing `Severe` or `High` issues (enforcing Excel's **UTF-16 length ≤ 31**, never double-prefixing, never flagging the report sheet or image-only/Low/Medium-only sheets).

### CP9 — Final Validation Gate
`scripts/audit_annotate.py` validates automatically:
- All XML/rels well-formed; all media, drawings, and `sharedStrings.xml` SHA-256 byte-identical; original `cellXfs` intact; every original cell's value, type, formula, `numFmtId`, border, and alignment byte-identical; no overwrites; local tables horizontal; master report sorted and consistent; verbatim disclaimer present:
  > This review is intended only for research data quality control and anomaly-pattern detection. The findings represent data-anomaly risks or clues requiring further verification and cannot independently establish research misconduct. Potential technical explanations may include measurement precision, rounding, formula-based calculations, instrument export formats, small sample size, experimental design, normalization procedures, or other legitimate analytical factors.
- Re-review all `Severe` and `High` classifications before finishing and downgrade any unsupported escalations.

## Final Response Format

Only after CP9 passes, return a concise completion summary containing:
- checkpoints completed (`CP0–CP9`) and CP9 validation status;
- worksheets reviewed (numeric vs image-only);
- anomaly counts by risk level (`Severe / High / Medium / Low`);
- whether any definite calculation errors were found;
- worksheets marked with `⚠️`;
- key verified anomalies (with exact coordinates and values) and major technical limitations;
- confirmation and clickable path/link to `<parent_dir>/audited/<stem>_Audited.xlsx`;
- non-accusatory quality-control disclaimer.
