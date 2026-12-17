"""Check that every pattern returns the same matches in .NET and in Python.

Power Automate for desktop runs patterns on the .NET regex engine; the
reference extractor uses the Python `regex` module. This script runs every
header-field pattern and every line-item pattern over a folder of debug text
files in both engines and reports any difference.

Requires PowerShell 7 (`pwsh`) on PATH, or pass --pwsh.

Usage:
  python check_parity.py --texts ../out/debug_text [--pwsh /path/to/pwsh]
"""

import argparse
import csv
import json
import subprocess
import sys
import tempfile
from pathlib import Path

import regex as re
from openpyxl import load_workbook

PS = r'''
param($PatternsCsv, $LinesCsv, $TextsDir)
$res = @{}
$pats = Import-Csv $PatternsCsv
$lps = Import-Csv $LinesCsv
foreach ($f in Get-ChildItem $TextsDir -Filter *.txt) {
  $t = [IO.File]::ReadAllText($f.FullName)
  foreach ($p in $pats) {
    $res["$($f.Name)|$($p.PatternID)"] = @([regex]::Matches($t, $p.Regex) | ForEach-Object { $_.Value })
  }
  foreach ($p in $lps) {
    $s = [regex]::Match($t, $p.SectionStartRegex)
    $rows = @()
    if ($s.Success) {
      $rest = $t.Substring($s.Index + $s.Length)
      $e = [regex]::Match($rest, $p.SectionEndRegex)
      $sec = if ($e.Success) { $rest.Substring(0, $e.Index) } else { $rest }
      $sec = ([regex]::Replace($sec, '\s+', ' ')).Trim()
      $rows = @([regex]::Matches($sec, $p.RowRegex) | ForEach-Object {
        "$($_.Groups['pcs'].Value)~$($_.Groups['type'].Value)~$($_.Groups['wt'].Value)~$($_.Groups['hm'].Value)~$($_.Groups['desc'].Value)~$($_.Groups['nmfc'].Value)~$($_.Groups['cls'].Value)" })
    }
    $res["$($f.Name)|$($p.PatternID)"] = $rows
  }
}
$res | ConvertTo-Json -Depth 4 -Compress
'''


def sheet_rows(wb, name):
    it = wb[name].iter_rows(values_only=True)
    head = next(it)
    return [dict(zip(head, ["" if v is None else str(v) for v in r])) for r in it if any(r)]


def main():
    root = Path(__file__).resolve().parent.parent
    ap = argparse.ArgumentParser()
    ap.add_argument("--texts", required=True)
    ap.add_argument("--patterns", default=str(root / "patterns" / "bol_patterns.xlsx"))
    ap.add_argument("--pwsh", default="pwsh")
    a = ap.parse_args()
    wb = load_workbook(a.patterns, read_only=True)
    pats, lps = sheet_rows(wb, "Patterns"), sheet_rows(wb, "LineItemPatterns")
    tmp = Path(tempfile.mkdtemp())
    for name, rows in (("p.csv", pats), ("l.csv", lps)):
        with open(tmp / name, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, rows[0].keys())
            w.writeheader()
            w.writerows(rows)
    (tmp / "run.ps1").write_text(PS)
    out = subprocess.run([a.pwsh, "-NoProfile", "-File", str(tmp / "run.ps1"), str(tmp / "p.csv"),
                          str(tmp / "l.csv"), a.texts], capture_output=True, text=True, check=True).stdout
    dotnet = json.loads(out)

    diffs, checks = 0, 0
    for f in sorted(Path(a.texts).glob("*.txt")):
        t = f.read_text(encoding="utf-8")
        for p in pats:
            py = [m.group(0) for m in re.finditer(p["Regex"], t)]
            net = dotnet.get(f"{f.name}|{p['PatternID']}") or []
            net = [net] if isinstance(net, str) else net
            checks += 1
            if py != net:
                diffs += 1
                print(f"DIFF {f.name} {p['PatternID']}\n  py : {py}\n  net: {net}")
        for p in lps:
            s = re.search(p["SectionStartRegex"], t)
            py = []
            if s:
                rest = t[s.end():]
                e = re.search(p["SectionEndRegex"], rest)
                sec = re.sub(r"\s+", " ", rest[: e.start()] if e else rest).strip()
                py = ["~".join((m.groupdict().get(k) or "") for k in ("pcs", "type", "wt", "hm", "desc", "nmfc", "cls"))
                      for m in re.finditer(p["RowRegex"], sec)]
            net = dotnet.get(f"{f.name}|{p['PatternID']}") or []
            net = [net] if isinstance(net, str) else net
            checks += 1
            if py != net:
                diffs += 1
                print(f"DIFF {f.name} {p['PatternID']}\n  py : {py}\n  net: {net}")
    print(f"{checks} pattern/text checks, {diffs} differences")
    sys.exit(1 if diffs else 0)


if __name__ == "__main__":
    main()
