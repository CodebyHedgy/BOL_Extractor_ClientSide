"""Build patterns/bol_patterns.xlsx from pattern_definitions.py.

Each sheet holds one Excel table (ListObject) so Power Automate for desktop
can read it with "Read from Excel worksheet" and the first row as headers.

Usage:  python build_pattern_workbook.py [--out ../patterns/bol_patterns.xlsx]
"""

import argparse
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.table import Table, TableStyleInfo

import pattern_definitions as d

SHEETS = [
    ("Settings", "tblSettings", ["Key", "Value", "Notes"], d.SETTINGS, [24, 60, 90]),
    ("Carriers", "tblCarriers", ["CarrierCode", "CarrierName", "SCAC", "DetectRegex", "Priority", "Active", "Notes"],
     d.CARRIERS, [12, 26, 8, 60, 9, 7, 50]),
    ("Patterns", "tblPatterns", ["PatternID", "Active", "CarrierCode", "Field", "Priority", "MultiMatch",
                                 "Regex", "PostProcess", "Notes"],
     [(p[0], "Y", p[1], p[2], p[3], p[4], p[5], p[6], p[7]) for p in d.PATTERNS],
     [14, 7, 12, 18, 9, 11, 110, 14, 70]),
    ("LineItemPatterns", "tblLineItemPatterns", ["PatternID", "Active", "CarrierCode", "Priority",
                                                 "SectionStartRegex", "SectionEndRegex", "RowRegex", "Notes"],
     [(p[0], "Y", p[1], p[2], p[3], p[4], p[5], p[6]) for p in d.LINE_PATTERNS],
     [12, 7, 12, 9, 70, 60, 110, 50]),
    ("CodeMap", "tblCodeMap", ["Category", "RawValue", "Normalized"], d.CODEMAP, [12, 24, 14]),
    ("ValidationRules", "tblValidationRules", ["RuleID", "Field", "Check", "Parameter", "Severity", "Message"],
     d.VALIDATION, [8, 20, 15, 60, 9, 60]),
    ("OcrCleanup", "tblOcrCleanup", ["Order", "Active", "Find", "Replace", "Notes"], d.OCR_CLEANUP, [8, 7, 70, 10, 80]),
    ("Changelog", "tblChangelog", ["Version", "Date", "Change", "ChangedBy"], d.CHANGELOG, [10, 12, 80, 18]),
]


def build(out: Path):
    wb = Workbook()
    wb.remove(wb.active)
    for name, tname, headers, rows, widths in SHEETS:
        ws = wb.create_sheet(name)
        ws.append(headers)
        for r in rows:
            ws.append(list(r))
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = w
        for cell in ws[1]:
            cell.font = Font(bold=True)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=False)
                cell.number_format = "@"  # store everything as text: no auto-formatting of regex or IDs
                if cell.value is not None and not isinstance(cell.value, str):
                    cell.value = str(cell.value)
        ref = f"A1:{ws.cell(1, len(headers)).column_letter}{len(rows) + 1}"
        t = Table(displayName=tname, ref=ref)
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(t)
        ws.freeze_panes = "A2"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print(f"Wrote {out}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(Path(__file__).resolve().parent.parent / "patterns" / "bol_patterns.xlsx"))
    build(Path(ap.parse_args().out))
