#!/usr/bin/env python3
"""Generate a purely synthetic .xlsx workbook for end-to-end smoke testing of source-data-audit.

Contains no real publication data. Uses Python stdlib (zipfile) only.
Synthetic patterns included:
  - Sheet 'Fig 1 Demo':
      1) F4 formula AVERAGE(B4:D4) silently omitting populated adjacent replicate E4 (CP4)
      2) B8:B13 vs C8:C13: 5/6 exact 0.1-multiple decimal-tail shifts at 4 dp (CP3)
  - Sheet 'Fig 2 Demo':
      3) B4:D4 vs B8:D8: exact 3-cell horizontal row-vector duplicate at 4 dp (CP2)
"""
import argparse
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

WORKBOOK_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Fig 1 Demo" sheetId="1" r:id="rId1"/>
    <sheet name="Fig 2 Demo" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"""

WORKBOOK_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"""


def make_cell(ref: str, val):
    if isinstance(val, tuple) and val[0] == "formula":
        _, expr, cached = val
        return f'<c r="{ref}"><f>{escape(expr)}</f><v>{cached}</v></c>'
    if isinstance(val, str):
        return f'<c r="{ref}" t="inlineStr"><is><t>{escape(val)}</t></is></c>'
    return f'<c r="{ref}"><v>{val}</v></c>'


def build_sheet(rows_dict):
    row_xml = []
    for r in sorted(rows_dict):
        cells = "".join(make_cell(ref, val) for ref, val in rows_dict[r])
        row_xml.append(f'<row r="{r}">{cells}</row>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(row_xml)}</sheetData>'
        '</worksheet>'
    )


def generate(out_path: Path):
    sheet1 = {
        2: [("A2", "Synthetic Assay A (Formula Omission Demo)")],
        3: [("A3", "Group"), ("B3", "Rep1"), ("C3", "Rep2"), ("D3", "Rep3"), ("E3", "Rep4"), ("F3", "Mean")],
        4: [("A4", "Control"), ("B4", 1.1245), ("C4", 1.2816), ("D4", 1.1939), ("E4", 1.8421), ("F4", ("formula", "AVERAGE(B4:D4)", 1.2))],
        5: [("A5", "Treated"), ("B5", 2.0412), ("C5", 2.1853), ("D5", 2.0947), ("E5", 2.2108), ("F5", ("formula", "AVERAGE(B5:E5)", 2.133))],
        7: [("A7", "Synthetic Assay B (0.1-Multiple Shift Demo)"), ("B7", "Cond_A"), ("C7", "Cond_B")],
        8: [("A8", "S1"), ("B8", 2.4183), ("C8", 1.4183)],
        9: [("A9", "S2"), ("B9", 2.6749), ("C9", 1.8749)],
        10: [("A10", "S3"), ("B10", 2.1536), ("C10", 1.5921)],
        11: [("A11", "S4"), ("B11", 2.8392), ("C11", 1.8392)],
        12: [("A12", "S5"), ("B12", 2.5217), ("C12", 1.7217)],
        13: [("A13", "S6"), ("B13", 2.7904), ("C13", 1.7904)],
    }

    sheet2 = {
        2: [("A2", "Synthetic 3-Gene Panel (Horizontal Vector Duplicate Demo)")],
        3: [("A3", "Sample"), ("B3", "Gene_X"), ("C3", "Gene_Y"), ("D3", "Gene_Z")],
        4: [("A4", "Patient_01"), ("B4", 0.1427), ("C4", 0.2819), ("D4", 0.0643)],
        5: [("A5", "Patient_02"), ("B5", 0.1984), ("C5", 0.3125), ("D5", 0.0912)],
        6: [("A6", "Patient_03"), ("B6", 0.0873), ("C6", 0.2241), ("D6", 0.0458)],
        7: [("A7", "Patient_04"), ("B7", 0.2316), ("C7", 0.1754), ("D7", 0.1187)],
        8: [("A8", "Patient_05"), ("B8", 0.1427), ("C8", 0.2819), ("D8", 0.0643)],
    }

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("xl/workbook.xml", WORKBOOK_XML)
        z.writestr("xl/_rels/workbook.xml.rels", WORKBOOK_RELS)
        z.writestr("xl/styles.xml", STYLES_XML)
        z.writestr("xl/worksheets/sheet1.xml", build_sheet(sheet1))
        z.writestr("xl/worksheets/sheet2.xml", build_sheet(sheet2))
    print(f"Generated synthetic demo workbook: {out_path}")


def main():
    ap = argparse.ArgumentParser(description="Generate synthetic demo .xlsx for source-data-audit.")
    ap.add_argument("--out", default=str(Path(__file__).resolve().parent / "demo_source_data.xlsx"))
    args = ap.parse_args()
    generate(Path(args.out))


if __name__ == "__main__":
    main()
