"""Render patterns/bol_patterns.xlsx as docs/PATTERNS.md (readable reference, regenerated on every change).

Usage: python render_patterns_md.py
"""

from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent


def rows(wb, name):
    it = wb[name].iter_rows(values_only=True)
    head = next(it)
    return [dict(zip(head, ["" if v is None else str(v) for v in r])) for r in it if any(r)]


def main():
    wb = load_workbook(ROOT / "patterns" / "bol_patterns.xlsx", read_only=True)
    s = {r["Key"]: r["Value"] for r in rows(wb, "Settings")}
    out = [f"# Pattern reference (workbook version {s['PatternVersion']})", "",
           "Generated from `patterns/bol_patterns.xlsx` by `tools/render_patterns_md.py`. "
           "Do not edit by hand: edit the workbook, then regenerate.", "",
           "Patterns are shown in code blocks because many contain `|`, which would break a Markdown table.", ""]

    out += ["## Carriers", ""]
    for c in rows(wb, "Carriers"):
        out += [f"**{c['CarrierCode']}**: {c['CarrierName']} (SCAC {c['SCAC']}, priority {c['Priority']}). {c['Notes']}",
                "", "```regex", c["DetectRegex"], "```", ""]

    out += ["## Header field patterns", "",
            "Single-value fields: the carrier's patterns run first, then GENERIC, each in priority order; "
            "the first match wins. Multi-value fields (MultiMatch = Y) collect every match from every pattern.", ""]
    pats = rows(wb, "Patterns")
    for field in dict.fromkeys(p["Field"] for p in pats):
        out += [f"### {field}", ""]
        for p in sorted([p for p in pats if p["Field"] == field],
                        key=lambda p: (p["CarrierCode"] != "GENERIC", p["CarrierCode"], int(p["Priority"]))):
            out += [f"**{p['PatternID']}**: carrier `{p['CarrierCode']}`, priority {p['Priority']}, "
                    f"multi `{p['MultiMatch']}`, post-process `{p['PostProcess']}`. {p['Notes']}",
                    "", "```regex", p["Regex"], "```", ""]

    out += ["## Line-item patterns", "",
            "Applied by `powershell/ExtractLineItems.ps1` to the whitespace-collapsed section between the start "
            "and end patterns. Named groups: `pcs`, `type`, `wt`, `hm`, `desc`, `nmfc`, `cls`.", ""]
    for p in rows(wb, "LineItemPatterns"):
        out += [f"### {p['PatternID']} (carrier `{p['CarrierCode']}`, priority {p['Priority']})", "", p["Notes"], "",
                "Section start:", "", "```regex", p["SectionStartRegex"], "```", "",
                "Section end:", "", "```regex", p["SectionEndRegex"], "```", "",
                "Row:", "", "```regex", p["RowRegex"], "```", ""]

    out += ["## Validation rules", "", "| Rule | Field | Check | Severity | Message |", "|---|---|---|---|---|"]
    for r in rows(wb, "ValidationRules"):
        out.append(f"| {r['RuleID']} | `{r['Field'].replace('|', ' or ')}` | {r['Check']} | {r['Severity']} | {r['Message']} |")
    out += ["", "Parameters (lists, ranges, regexes) are in the workbook's `Parameter` column.", ""]

    out += ["## Code map", "", "| Category | Raw value | Normalised |", "|---|---|---|"]
    for r in rows(wb, "CodeMap"):
        out.append(f"| {r['Category']} | `{r['RawValue']}` | {r['Normalized']} |")
    out.append("")
    (ROOT / "docs" / "PATTERNS.md").write_text("\n".join(out), encoding="utf-8")
    print("Wrote docs/PATTERNS.md")


if __name__ == "__main__":
    main()
