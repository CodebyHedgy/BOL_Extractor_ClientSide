"""Reference extractor: a Python mirror of the Power Automate desktop flow.

It reads the same pattern workbook, applies the same steps in the same order
(text or OCR -> split -> carrier detection -> fields -> line items ->
validation) and scores the result against the generator's answer key.

Use it to test pattern changes in seconds before touching the flow, and to
check the flow: run both on the same samples and compare the CSVs.

It is NOT a substitute for testing the flow itself: Power Automate's
"Extract text from PDF" and Windows OCR can order text differently from
pypdf/pdftotext and Tesseract. Patterns must be confirmed on the PC
(guide section 10).

Requirements: pip install -r tools/requirements.txt ; Tesseract on PATH;
ImageMagick (`magick` or `convert`) for --preprocess.

Examples:
  python reference_extractor.py --samples ../samples --out ../out
  python reference_extractor.py --samples ../samples --out ../out --psm 3 --pdf-text pdftotext
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import shutil
import subprocess
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

import regex as re  # .NET-compatible look-behind and named groups
from openpyxl import load_workbook

# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------


def load_config(xlsx: Path) -> dict:
    wb = load_workbook(xlsx, read_only=True, data_only=True)

    def rows(sheet):
        it = wb[sheet].iter_rows(values_only=True)
        head = [str(h) for h in next(it)]
        return [{h: ("" if v is None else str(v)) for h, v in zip(head, r)} for r in it if any(r)]

    cfg = {
        "settings": {r["Key"]: r["Value"] for r in rows("Settings")},
        "carriers": sorted([r for r in rows("Carriers") if r["Active"] == "Y"], key=lambda r: int(r["Priority"])),
        "patterns": [r for r in rows("Patterns") if r["Active"] == "Y"],
        "lines": [r for r in rows("LineItemPatterns") if r["Active"] == "Y"],
        "codemap": defaultdict(dict),
        "rules": rows("ValidationRules"),
        "ocr_cleanup": sorted([r for r in rows("OcrCleanup") if r["Active"] == "Y"], key=lambda r: int(r["Order"])),
    }
    for r in rows("CodeMap"):
        cfg["codemap"][r["Category"]][r["RawValue"].upper()] = r["Normalized"]
    return cfg


# ----------------------------------------------------------------------------
# Text acquisition (flow sections 6.3 - 6.6)
# ----------------------------------------------------------------------------

def normalise(text: str) -> str:
    """Flow step: Replace text x4. Must match the flow exactly."""
    text = text.replace("\r", "")
    text = re.sub(r"[ \t\u00a0]+", " ", text)
    text = re.sub(r"(?m)^ | $", "", text)
    text = re.sub(r"(?<=\n)\n+", "", text)
    return text.strip()


def ocr_cleanup(text: str, cfg: dict) -> str:
    """Flow step: loop over the OcrCleanup table, one Replace text per row (OCR pages only)."""
    for r in cfg["ocr_cleanup"]:
        text = re.sub(r["Find"], r["Replace"], text)
    return text.strip()


def pdf_page_texts(pdf: Path, engine: str) -> list[str]:
    if engine == "pdftotext":
        out = subprocess.run(["pdftotext", str(pdf), "-"], capture_output=True, text=True).stdout
        return out.split("\f")[:-1] if "\f" in out else [out]
    import pypdf

    return [p.extract_text() or "" for p in pypdf.PdfReader(str(pdf)).pages]


def magick_cmd() -> list[str]:
    return ["magick"] if shutil.which("magick") else ["convert"]


def ocr_image(img_path: Path, cfg: dict, psm: int, preprocess: bool, kind: str) -> str:
    """kind = 'Scan' or 'Photo': picks PreprocessScanArgs or PreprocessPhotoArgs."""
    import pytesseract
    from PIL import Image

    src = img_path
    pre = cfg["settings"][f"Preprocess{kind}Args"].strip()
    if preprocess and pre.upper() != "NONE":
        tmp = Path(tempfile.mkdtemp()) / "pre.png"
        args = pre.split()
        subprocess.run(magick_cmd() + [str(img_path)] + args + [str(tmp)], check=True, capture_output=True)
        src = tmp
    return pytesseract.image_to_string(Image.open(src), config=f"--psm {psm} -l eng")


def file_pages(path: Path, cfg: dict, args) -> list[tuple[str, str]]:
    """Return [(normalised_text, method)] per page."""
    min_chars = int(cfg["settings"]["MinTextCharsPerPage"])
    pages = []
    work = Path(tempfile.mkdtemp())
    if path.suffix.lower() == ".pdf":
        texts = pdf_page_texts(path, args.pdf_text)
        import pypdfium2 as pdfium

        doc = pdfium.PdfDocument(str(path))
        for i, t in enumerate(texts):
            if len(t.strip()) >= min_chars:
                pages.append((normalise(t), "PDF_TEXT"))
            else:
                img = work / f"p{i + 1:03d}.png"
                doc[i].render(scale=int(cfg["settings"]["RasterDpi"]) / 72).to_pil().save(img)
                pages.append((ocr_cleanup(normalise(ocr_image(img, cfg, args.psm, args.preprocess, "Scan")), cfg), f"OCR_PSM{args.psm}"))
    elif path.suffix.lower() in (".jpg", ".jpeg", ".png", ".tif", ".tiff", ".heic", ".heif"):
        img = path
        if path.suffix.lower() in (".heic", ".heif"):
            img = work / (path.stem + ".jpg")
            try:  # what the flow does with ImageMagick
                subprocess.run(magick_cmd() + [str(path), "-quality", "92", str(img)], check=True, capture_output=True)
            except subprocess.CalledProcessError:  # this ImageMagick build lacks HEIC: fall back to pillow-heif
                import pillow_heif
                from PIL import Image

                pillow_heif.register_heif_opener()
                Image.open(path).convert("RGB").save(img, quality=92)
        pages.append((ocr_cleanup(normalise(ocr_image(img, cfg, args.psm, args.preprocess, "Photo")), cfg), f"OCR_PSM{args.psm}"))
    return pages


# ----------------------------------------------------------------------------
# Extraction (flow sections 6.7 - 6.10)
# ----------------------------------------------------------------------------

def detect_carrier(text: str, cfg: dict) -> str:
    for c in cfg["carriers"]:
        if re.search(c["DetectRegex"], text):
            return c["CarrierCode"]
    return "GENERIC"


def ordered_patterns(cfg, field, profile):
    pats = [p for p in cfg["patterns"] if p["Field"] == field]
    first = sorted([p for p in pats if p["CarrierCode"] == profile], key=lambda p: int(p["Priority"]))
    generic = sorted([p for p in pats if p["CarrierCode"] == "GENERIC"], key=lambda p: int(p["Priority"]))
    return first + generic if profile != "GENERIC" else generic


def find_field(text, cfg, field, profile):
    """Return (value, pattern_id) for single fields or (list, ids) for multi."""
    pats = ordered_patterns(cfg, field, profile)
    if pats and pats[0]["MultiMatch"] == "Y":
        vals, ids = [], []
        for p in pats:
            for m in re.finditer(p["Regex"], text):
                v = m.group(0).strip()
                if v and v not in vals:
                    vals.append(v)
                    ids.append(p["PatternID"])
        return vals, ids
    for p in pats:
        m = re.search(p["Regex"], text)
        if m and m.group(0).strip():
            return m.group(0).strip(), p["PatternID"]
    return "", ""


def parse_date(raw: str, cfg) -> str:
    fmts = {"MM/dd/yyyy": "%m/%d/%Y", "M/d/yyyy": "%m/%d/%Y", "MM/dd/yy": "%m/%d/%y", "M/d/yy": "%m/%d/%y",
            "yyyy-MM-dd": "%Y-%m-%d", "dd-MMM-yyyy": "%d-%b-%Y", "MMM d, yyyy": "%b %d, %Y",
            "MMMM d, yyyy": "%B %d, %Y"}
    for f in cfg["settings"]["DateFormats"].split(";"):
        try:
            return dt.datetime.strptime(raw.strip(), fmts[f.strip()]).date().isoformat()
        except (ValueError, KeyError):
            continue
    return ""


SUBLABEL = re.compile(r"(?i)^(Name|Address|City/State/Zip):\s?")
CSZ = re.compile(r"^(?<city>.+?),?\s(?<state>[A-Z]{2})\s(?<zip>\d{5}(?:-\d{4})?)(?!\d)")


def parse_party(block: str, post: str, stop: str = "") -> dict:
    lines = [re.sub(stop, "", l) if stop else l for l in block.split("\n")]
    if any(SUBLABEL.match(l) for l in lines):
        pick = {SUBLABEL.match(l).group(1).lower(): SUBLABEL.sub("", l) for l in lines if SUBLABEL.match(l)}
        name, addr, csz = pick.get("name", ""), pick.get("address", ""), pick.get("city/state/zip", "")
    else:
        idx = [int(i) - 1 for i in post.split(":")[1].split(",")] if ":" in post else [0, 1, 2]
        got = [lines[i] if i < len(lines) else "" for i in idx]
        name, addr, csz = got
    m = CSZ.match(csz.strip())
    return {"Name": name.strip(), "Address": addr.strip(),
            "City": m["city"] if m else "", "State": m["state"] if m else "", "Zip": m["zip"] if m else ""}


def to_int(s: str) -> str:
    s = s.replace(",", "").strip()
    return s if s.isdigit() else ""


def extract_header(text, cfg, profile) -> dict:
    rec, used = {}, []

    def get(field):
        v, pid = find_field(text, cfg, field, profile)
        if pid:
            used.extend(pid if isinstance(pid, list) else [pid])
        return v

    rec["BOLNumber"] = get("BOL_NUMBER").upper()
    rec["PRONumber"] = get("PRO_NUMBER").upper()
    rec["ShipDate"] = parse_date(get("SHIP_DATE"), cfg)
    for fld, prefix in (("SHIPPER_BLOCK", "Shipper"), ("CONSIGNEE_BLOCK", "Consignee")):
        block = get(fld)
        post = next((p["PostProcess"] for p in ordered_patterns(cfg, fld, profile) if p["PatternID"] in used), "PARTY")
        party = parse_party(block, post, cfg["settings"].get("PartyLineStopRegex", "")) if block else dict.fromkeys(("Name", "Address", "City", "State", "Zip"), "")
        for k, v in party.items():
            rec[prefix + k] = v
    carrier = next((c for c in cfg["carriers"] if c["CarrierCode"] == profile), None)
    rec["CarrierName"] = get("CARRIER_NAME") or (carrier["CarrierName"] if carrier else "")
    rec["SCAC"] = get("SCAC").upper()
    terms_raw = re.sub(r"\s+", " ", get("FREIGHT_TERMS")).upper()
    rec["FreightTerms"] = cfg["codemap"]["TERMS"].get(terms_raw, "")
    rec["PONumbers"] = ";".join(get("PO_NUMBERS"))
    rec["RefNumbers"] = ";".join(get("REF_NUMBERS"))
    rec["TotalPieces"] = to_int(get("TOTAL_PIECES"))
    rec["TotalWeightLbs"] = to_int(get("TOTAL_WEIGHT"))
    rec["CarrierProfile"] = profile
    rec["PatternIDs"] = ";".join(dict.fromkeys(used))
    return rec


def extract_lines(page_texts: list[str], cfg, profile) -> tuple[list[dict], str]:
    pats = [p for p in cfg["lines"] if p["CarrierCode"] == profile]
    pats = sorted(pats, key=lambda p: int(p["Priority"])) + sorted(
        [p for p in cfg["lines"] if p["CarrierCode"] == "GENERIC"], key=lambda p: int(p["Priority"]))
    for p in pats:
        rows = []
        for text in page_texts:
            s = re.search(p["SectionStartRegex"], text)
            if not s:
                continue
            rest = text[s.end():]
            e = re.search(p["SectionEndRegex"], rest)
            section = re.sub(r"\s+", " ", rest[: e.start()] if e else rest).strip()
            for m in re.finditer(p["RowRegex"], section):
                g = m.groupdict()
                rows.append({
                    "Pieces": g["pcs"], "PackageType": cfg["codemap"]["PKG"].get(g["type"].upper(), g["type"].upper()),
                    "Description": g["desc"].strip().upper(), "WeightLbs": to_int(g["wt"]),
                    "FreightClass": g["cls"], "NMFC": g["nmfc"],
                    "Hazmat": cfg["codemap"]["HAZMAT"].get((g.get("hm") or "").upper(), "?"),
                })
        if rows:
            return rows, p["PatternID"]
    return [], ""


# ----------------------------------------------------------------------------
# Validation (flow section 7)
# ----------------------------------------------------------------------------

FIELD_TO_COL = {
    "BOL_NUMBER": "BOLNumber", "PRO_NUMBER": "PRONumber", "SHIP_DATE": "ShipDate",
    "SHIPPER_NAME": "ShipperName", "SHIPPER_ZIP": "ShipperZip", "SHIPPER_STATE": "ShipperState",
    "CONSIGNEE_NAME": "ConsigneeName", "CONSIGNEE_ZIP": "ConsigneeZip", "CONSIGNEE_STATE": "ConsigneeState",
    "CARRIER_NAME": "CarrierName", "SCAC": "SCAC", "FREIGHT_TERMS": "FreightTerms",
    "TOTAL_PIECES": "TotalPieces", "TOTAL_WEIGHT": "TotalWeightLbs",
}


def validate(rec, lines, cfg, history: set, run_date: dt.date) -> list[dict]:
    s = cfg["settings"]
    out = []

    def fail(rule, detail=""):
        out.append({"RuleID": rule["RuleID"], "Field": rule["Field"], "Severity": rule["Severity"],
                    "Message": rule["Message"] + (f" ({detail})" if detail else "")})

    for r in cfg["rules"]:
        f, chk, prm = r["Field"], r["Check"], r["Parameter"]
        if f.startswith("LINE."):
            col = f[5:]
            for i, ln in enumerate(lines, 1):
                v = ln[col]
                bad = ((chk == "RANGE" and not (v.isdigit() and int(prm.split("|")[0]) <= int(v) <= int(prm.split("|")[1])))
                       or (chk == "IN_LIST" and v not in prm.split("|"))
                       or (chk == "REGEX" and not re.match(prm, v)))
                if bad:
                    fail(r, f"line {i}: '{v}'")
                if chk == "HAZMAT_NOTICE" and v == "Y":
                    fail(r, f"line {i}")
                if chk == "HAZMAT_CONSISTENCY" and v != "Y" and re.search(prm, ln["Description"]):
                    fail(r, f"line {i}: '{ln['Description']}'")
            continue
        v = rec.get(FIELD_TO_COL.get(f, ""), "")
        if chk == "REQUIRED" and not v:
            fail(r)
        elif chk == "REGEX" and not re.match(prm, v):
            fail(r, f"'{v}'")
        elif chk == "IN_LIST" and v not in prm.split("|"):
            fail(r, f"'{v}'")
        elif chk == "ANY_REQUIRED" and not any(rec.get(FIELD_TO_COL[x]) for x in f.split("|")):
            fail(r)
        elif chk == "DATE_WINDOW" and v:
            d = dt.date.fromisoformat(v)
            past, fut = (int(s[k]) for k in prm.split("|"))
            if not (run_date - dt.timedelta(days=past) <= d <= run_date + dt.timedelta(days=fut)):
                fail(r, v)
        elif chk == "UNIQUE" and v and v in history:
            fail(r, v)
        elif chk == "MIN_LINES" and len(lines) < int(prm):
            fail(r)
        elif chk == "PROFILE_SCAC" and rec["CarrierProfile"] != "GENERIC" and v and v != rec["CarrierProfile"]:
            fail(r, f"{v} vs {rec['CarrierProfile']}")
        elif chk == "SUM_MATCH" and v:
            col, tol_key = prm.split("|")
            tol = float(s.get(tol_key, tol_key)) / 100
            total = sum(int(l[col]) for l in lines if l[col].isdigit())
            if abs(total - int(v)) > int(v) * tol:
                fail(r, f"lines {total} vs printed {v}")
    return out


# ----------------------------------------------------------------------------
# Pipeline
# ----------------------------------------------------------------------------

def split_documents(pages, cfg):
    """Flow section 6.7: a page whose BOL number differs from the previous one starts a new document."""
    docs = []
    for text, method in pages:
        profile = detect_carrier(text, cfg)
        bol, _ = find_field(text, cfg, "BOL_NUMBER", profile)
        if not docs or (bol and bol.upper() != docs[-1]["bol"]):
            docs.append({"bol": bol.upper(), "pages": [], "methods": []})
        docs[-1]["pages"].append(text)
        docs[-1]["methods"].append(method)
    return docs


def score_only(args):
    """Score CSVs written by the desktop flow (bol_headers.csv, bol_lines.csv in --out)."""
    out = Path(args.out)
    headers = list(csv.DictReader(open(out / "bol_headers.csv", encoding="utf-8-sig")))
    lines_out = list(csv.DictReader(open(out / "bol_lines.csv", encoding="utf-8-sig")))
    report = score(Path(args.samples), headers, lines_out, only_present=True)
    (out / "score.json").write_text(json.dumps(report, indent=2))
    print_report(report)


def run(args):
    if args.score_only:
        return score_only(args)
    cfg = load_config(Path(args.patterns))
    samples, out = Path(args.samples), Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    (out / "debug_text").mkdir(exist_ok=True)
    run_date = dt.date.fromisoformat(args.run_date)
    files = sorted(p for p in samples.rglob("*") if p.is_file() and p.suffix.lower() != ".csv")
    headers, lines_out, review = [], [], []
    histories: dict[str, set[str]] = defaultdict(set)
    for f in files:
        rel = f.relative_to(samples).as_posix()
        # Each top-level sample folder is treated as a separate run: the scanned and photo
        # copies reuse the digital originals' BOL numbers and would otherwise fail V-03.
        history = histories[rel.split("/")[0]]
        pages = file_pages(f, cfg, args)
        for di, doc in enumerate(split_documents(pages, cfg), 1):
            text = "\n".join(doc["pages"])
            (out / "debug_text" / f"{rel.replace('/', '__')}__{di}.txt").write_text(text, encoding="utf-8")
            profile = detect_carrier(text, cfg)
            rec = extract_header(text, cfg, profile)
            lines, lpid = extract_lines(doc["pages"], cfg, profile)
            issues = validate(rec, lines, cfg, history, run_date)
            status = "REVIEW" if any(i["Severity"] == "FAIL" for i in issues) else "PASSED"
            if rec["BOLNumber"]:
                history.add(rec["BOLNumber"])
            rec.update({"SourceFile": rel, "DocIndex": di, "Pages": len(doc["pages"]),
                        "ExtractionMethod": "+".join(sorted(set(doc["methods"]))), "LinePatternID": lpid,
                        "LineCount": len(lines), "Status": status,
                        "Issues": " | ".join(f"{i['RuleID']} {i['Message']}" for i in issues)})
            headers.append(rec)
            for n, ln in enumerate(lines, 1):
                lines_out.append({"SourceFile": rel, "DocIndex": di, "BOLNumber": rec["BOLNumber"], "LineNo": n, **ln})
            for i in issues:
                review.append({"SourceFile": rel, "DocIndex": di, "BOLNumber": rec["BOLNumber"],
                               "CarrierProfile": profile, **i})
        print(f"  {rel}: {len(pages)} page(s)", file=sys.stderr)

    write_csv(out / "bol_headers.csv", headers)
    write_csv(out / "bol_lines.csv", lines_out)
    write_csv(out / "review_log.csv", review)
    if (samples / "answer_key_headers.csv").exists():
        report = score(samples, headers, lines_out)
        (out / "score.json").write_text(json.dumps(report, indent=2))
        print_report(report)


def write_csv(path, rows):
    if not rows:
        path.write_text("")
        return
    cols = list(dict.fromkeys(k for r in rows for k in r))
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, cols)
        w.writeheader()
        w.writerows(rows)


# ----------------------------------------------------------------------------
# Scoring against the answer key (guide section 10)
# ----------------------------------------------------------------------------

SCORED = ["BOLNumber", "PRONumber", "ShipDate", "ShipperName", "ShipperAddress", "ShipperCity",
          "ShipperState", "ShipperZip", "ConsigneeName", "ConsigneeAddress", "ConsigneeCity",
          "ConsigneeState", "ConsigneeZip", "CarrierName", "SCAC", "FreightTerms", "PONumbers",
          "RefNumbers"]
LINE_SCORED = ["Pieces", "PackageType", "Description", "WeightLbs", "FreightClass", "NMFC", "Hazmat"]


def norm(v) -> str:
    return re.sub(r"\s+", " ", str(v)).strip().upper()


def score(samples: Path, headers, lines_out, only_present: bool = False):
    """Compare extracted rows with the answer key.

    Rows are matched on (SourceFile, DocIndex). The flow writes bare file names,
    so a SourceFile without a folder is matched on the file name (unique in the
    generated set). With only_present, answer-key documents whose file is not in
    the output are skipped (scoring a flow run over part of the samples).
    """
    key_h = list(csv.DictReader(open(samples / "answer_key_headers.csv", encoding="utf-8")))
    key_l = list(csv.DictReader(open(samples / "answer_key_lines.csv", encoding="utf-8")))
    base = lambda f: f.replace("\\", "/").split("/")[-1]
    got = {(base(h["SourceFile"]), str(h["DocIndex"])): h for h in headers}
    got_lines = defaultdict(list)
    for l in lines_out:
        got_lines[(base(l["SourceFile"]), str(l["DocIndex"]))].append(l)
    if only_present:
        present = {k[0] for k in got}
        key_h = [k for k in key_h if base(k["SampleFile"]) in present]
    by_variant = defaultdict(lambda: {"fields": 0, "correct": 0, "docs": 0, "flagged": 0,
                                      "silent_errors": 0, "fully_correct": 0})
    field_miss = defaultdict(int)
    for k in key_h:
        key = (k["SampleFile"], k["DocIndex"])
        g = got.get((base(k["SampleFile"]), k["DocIndex"]), {})
        v = by_variant[k["Variant"].split("-")[0] if k["Variant"].startswith(("scan", "photo")) else k["Variant"]]
        v["docs"] += 1
        wrong = 0
        for f in SCORED:
            v["fields"] += 1
            if norm(g.get(f, "")) == norm(k[f]):
                v["correct"] += 1
            else:
                wrong += 1
                field_miss[f] += 1
        exp_lines = [l for l in key_l if (l["SampleFile"], l["DocIndex"]) == key]
        got_l = got_lines.get((base(k["SampleFile"]), k["DocIndex"]), [])
        for i, el in enumerate(exp_lines):
            gl = got_l[i] if i < len(got_l) else {}
            for f in LINE_SCORED:
                v["fields"] += 1
                if norm(gl.get(f, "")) == norm(el[f]):
                    v["correct"] += 1
                else:
                    wrong += 1
                    field_miss["Line." + f] += 1
        if len(got_l) > len(exp_lines):
            wrong += 1
            field_miss["Line.(extra rows)"] += 1
        flagged = g.get("Status") == "REVIEW" or not g
        v["flagged"] += flagged
        v["fully_correct"] += wrong == 0
        v["silent_errors"] += (wrong > 0 and not flagged)
    tot = {"fields": 0, "correct": 0, "docs": 0, "flagged": 0, "silent_errors": 0, "fully_correct": 0}
    for v in by_variant.values():
        for k2 in tot:
            tot[k2] += v[k2]
    res = {"overall": tot, "by_variant": dict(by_variant), "misses_by_field": dict(sorted(field_miss.items(), key=lambda x: -x[1]))}
    for v in [tot, *by_variant.values()]:
        v["field_accuracy_pct"] = round(100 * v["correct"] / v["fields"], 2) if v["fields"] else 0
    # Accuracy of what reaches SharePoint: only documents that passed validation
    passed = [h for h in headers if h.get("Status") == "PASSED"]
    res["passed_docs"] = len(passed)
    return res


def print_report(r):
    print("\nVariant          Docs  FieldAcc%  FullyCorrect  Flagged  SilentErrors")
    for name, v in sorted(r["by_variant"].items()) + [("OVERALL", r["overall"])]:
        print(f"{name:<16}{v['docs']:>5}{v['field_accuracy_pct']:>10}{v['fully_correct']:>13}"
              f"{v['flagged']:>9}{v['silent_errors']:>13}")
    print("\nMost-missed fields:", ", ".join(f"{k}={v}" for k, v in list(r["misses_by_field"].items())[:10]))


if __name__ == "__main__":
    root = Path(__file__).resolve().parent.parent
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--samples", default=str(root / "samples"))
    ap.add_argument("--patterns", default=str(root / "patterns" / "bol_patterns.xlsx"))
    ap.add_argument("--out", default=str(root / "out"))
    ap.add_argument("--psm", type=int, default=6, help="Tesseract page segmentation mode (6 = CLI setting in the guide)")
    ap.add_argument("--pdf-text", choices=["pypdf", "pdftotext"], default="pypdf")
    ap.add_argument("--no-preprocess", dest="preprocess", action="store_false")
    ap.add_argument("--run-date", default=dt.date.today().isoformat())
    ap.add_argument("--score-only", action="store_true",
                    help="score existing bol_headers.csv / bol_lines.csv in --out (e.g. the flow's Output folder)")
    run(ap.parse_args())
