# Bill of Lading OCR Extraction: Build Guide

A step-by-step guide to building a low-cost tool that extracts data from domestic trucking (VICS and straight) bills of lading with Power Automate for desktop, and loads validated records into SharePoint.

| | |
|---|---|
| Audience | One builder (you), building a portfolio project on your own Microsoft 365 tenant |
| Build time | 3 to 5 days for the core flow; 1 to 2 days for the cloud flows; 1 day for the AI fallback |
| Running cost | £0/$0 beyond Microsoft 365 Business Basic (or equivalent) and the free Azure AI Document Intelligence F0 tier |
| Companion documents | [`DESIGN-DECISIONS.md`](DESIGN-DECISIONS.md) (architecture and design record), [`PATTERNS.md`](PATTERNS.md) (every starter pattern, generated from the workbook) |

All sample data in this repository is synthetic. Carrier names, SCAC codes, companies and numbers are invented; any resemblance to a real carrier's code is accidental.

---

## Contents

1. [Requirements and decisions](#1-requirements-and-decisions)
2. [How it works](#2-how-it-works)
3. [Prerequisites and installation](#3-prerequisites-and-installation)
4. [Folder layout](#4-folder-layout)
5. [The pattern workbook](#5-the-pattern-workbook)
6. [Desktop flow: step by step](#6-desktop-flow-step-by-step)
7. [Validation, review and logging](#7-validation-review-and-logging)
8. [Output files and the handoff contract](#8-output-files-and-the-handoff-contract)
9. [SharePoint and the cloud flows](#9-sharepoint-and-the-cloud-flows)
10. [Testing against sample bills of lading](#10-testing-against-sample-bills-of-lading)
11. [Maintenance, retention and change control](#11-maintenance-retention-and-change-control)
12. [Optional AI fallback: Azure AI Document Intelligence](#12-optional-ai-fallback-azure-ai-document-intelligence)
13. [Known limitations](#13-known-limitations)
14. [Portfolio upgrade path: cloud flow, Dataverse, canvas app](#14-portfolio-upgrade-path)
15. [Troubleshooting](#15-troubleshooting)

---

## 1. Requirements and decisions

### 1.1 Business requirements (as agreed)

| Requirement | Decision |
|---|---|
| Purpose | Portfolio project for prospective employers. Public GitHub repository. |
| Output | SharePoint lists (one header list, one line-item list) and a document library for source files. Local CSV files are kept as the record of each run. |
| Approved tools | Own tenant, so no employer DLP. The design still uses only standard connectors so it would survive a typical corporate DLP policy. Local file storage is permitted. |
| Licences | No premium licence. Power Automate for desktop runs are started by hand (attended). Cloud flows use standard connectors only. |
| Volume and turnaround | Under 50 pages a day. An attended run on one Windows PC, started by hand, is acceptable. |
| Accuracy | At least 95% of fields correct, measured against an answer key (section 10). No wrong value may pass validation silently. |
| Review | Documents that fail validation stay in a local review folder. They reach SharePoint only after they pass. The reviewer is the project owner, alerted by a daily email digest. |
| Retention | 90 days for local files and logs, then purged by the flow. SharePoint is the system of record and is not purged. |
| Maintenance owner | The project owner updates the pattern workbook, following section 11. |
| Paid AI | Optional fallback for documents that fail validation, using Azure AI Document Intelligence on the free F0 tier, behind an on/off setting. |

### 1.2 Technical decisions (summary)

The full record, with alternatives and trade-offs, is in [`DESIGN-DECISIONS.md`](DESIGN-DECISIONS.md).

| Area | Decision |
|---|---|
| Text from digital PDFs | `Extract text from PDF`, page by page |
| Text from scans and photos | OCR. Three engines are compared on your PC (section 10.3): the Tesseract command line (`--psm 6`), PAD's built-in Tesseract, and Windows OCR. The starter configuration uses the Tesseract command line, which scored best in testing because it keeps table rows on one line. |
| Scanned or digital? | Decided per page: fewer than 200 extracted characters means the page is scanned |
| Images | Captured with a scanner app (OneDrive Scan or iOS Notes/Files Scan Documents) wherever possible. ImageMagick converts stray HEIC files and prepares photos for OCR. |
| Parsing | Regular expressions anchored on field labels, stored in an Excel workbook. Carrier patterns run first, then generic ones. |
| Line items | A PowerShell script applying .NET regular expressions with named groups (PAD's `Parse text` cannot return groups) |
| Multi-BOL PDFs | A page with a new BOL number starts a new document; pages without one are continuation pages |
| Hand-off to the cloud | JSON file per document in a OneDrive-synced folder; a standard cloud flow writes it to SharePoint |

---

## 2. How it works

```mermaid
flowchart LR
    A[Inbox folder<br/>PDF, JPG, PNG, HEIC] --> B[Desktop flow<br/>attended run]
    W[(bol_patterns.xlsx)] --> B
    B -->|passed| H[OneDrive\BOL-Handoff\ready<br/>JSON + source file]
    B -->|failed| R[Local Review folder<br/>+ review-queue JSON]
    B --> C[Local CSVs and logs]
    H -->|OneDrive sync| CF1[Cloud flow:<br/>Import to SharePoint]
    CF1 --> SP[(SharePoint:<br/>BOL Headers, BOL Line Items,<br/>BOL Source Documents)]
    R -.->|review-queue JSON syncs| CF2[Cloud flow:<br/>Daily review digest]
    CF2 --> E[Email to reviewer]
    R -->|corrected by reviewer| B
    B -.->|optional, failures only| AI[Azure AI Document<br/>Intelligence F0]
```

Per document, the desktop flow does the following:

1. Get text: PDF text for digital pages, OCR for scanned pages and images.
2. Normalise the text (and apply OCR clean-up rules to OCR text).
3. Split multi-BOL files into documents.
4. Detect the carrier profile from the carrier name or SCAC.
5. Extract header fields with label-anchored patterns (carrier first, then generic).
6. Extract line items with the carrier's table pattern.
7. Validate: required fields, formats, ranges, cross-checks (line totals against printed totals, hazmat consistency, duplicate BOL numbers).
8. Passed: write CSV rows and a JSON handoff file. Failed: optionally try the AI fallback; otherwise send to review.

---

## 3. Prerequisites and installation

### 3.1 Microsoft 365 tenant and licences

You need a **work or school** account. A personal Microsoft account cannot use SharePoint, OneDrive for Business or cloud flows.

| Need | What to use | Cost |
|---|---|---|
| SharePoint, OneDrive for Business, Outlook | Your own tenant, e.g. Microsoft 365 Business Basic | Paid per user per month |
| Cloud flows with standard connectors | Included with Microsoft 365 | Included |
| Power Automate for desktop, started by hand | Included with Windows 10/11 for a work or school account | Free |
| Dataverse and canvas app (upgrade path only) | Power Apps Developer Plan | Free, for development only |
| AI fallback | Azure subscription, Document Intelligence F0 | Free tier |

Licensing changes often. Check the current terms on Microsoft's pricing pages before you rely on this table.

**Not needed:** Power Automate Premium is needed only to start a desktop flow from a cloud flow. This design avoids that: you start the desktop flow by hand.

### 3.2 Software on the Windows PC

Install in this order. Note each install path; the workbook's Settings sheet needs them.

1. **Power Automate for desktop** (Microsoft Store or the Microsoft download page). Sign in with your work account. Install the browser extensions only if you plan other automations; this flow needs none.
2. **Microsoft Excel** (desktop). The flow reads the pattern workbook with the Excel actions.
3. **OneDrive for Business sync client.** Sign in and confirm that `%OneDrive%` points to your business OneDrive (open a command prompt and run `echo %OneDrive%`).
4. **Tesseract OCR for Windows** (the UB Mannheim build). Default path: `C:\Program Files\Tesseract-OCR\tesseract.exe`. Include the English language data.
5. **ImageMagick 7 for Windows** (the Q16 HDRI build). During setup, tick *Add application directory to your system path*. Note the folder, e.g. `C:\Program Files\ImageMagick-7.1.1-Q16-HDRI\`.
6. **Ghostscript** (needed by ImageMagick to turn PDF pages into images). Use the 64-bit Windows build.
7. **Python 3.11 or later** (only for the sample generator and the reference extractor; the flow does not need Python).

Check the command-line tools in a new command prompt:

```bat
tesseract --version
magick -version
magick -list format | findstr /i "HEIC PDF"
```

`HEIC` must show `r` (read) or `rw`. If it is missing, install the HEIF Image Extensions from the Microsoft Store and reinstall ImageMagick, or set HEIC photos aside for manual conversion.

### 3.3 PowerShell execution policy

The flow runs three scripts from `C:\BOL\scripts`. Allow local scripts for your user and unblock the downloaded files:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
Get-ChildItem C:\BOL\scripts\*.ps1 | Unblock-File
```

### 3.4 Get the repository files onto the PC

Copy these from the repository:

| From repository | To |
|---|---|
| `patterns/bol_patterns.xlsx` | `C:\BOL\Config\bol_patterns.xlsx` |
| `powershell/*.ps1` | `C:\BOL\scripts\` |
| `samples/` | `C:\BOL\TestSamples\` (for testing only) |

Then open `bol_patterns.xlsx`, sheet **Settings**, and set `TesseractExe`, `MagickExe` and `HandoffFolder` to your paths.

---

## 4. Folder layout

The flow creates any missing folder at the start of each run.

```
C:\BOL\
├─ Inbox\                     Drop files here. The flow takes every file in this folder.
├─ Work\<RunID>\              Scratch space for the current run (deleted at the end)
├─ Processed\<yyyy-MM>\       Original files after successful processing
├─ Review\
│  ├─ Pending\<ReviewID>\     One folder per failed document: source, extracted.json, corrections.csv
│  ├─ Corrected\              Reviewer moves a folder here after filling in corrections.csv
│  └─ Rejected\               Reviewer moves a folder here for documents that are not usable
├─ Error\                     Files that could not be processed at all (unreadable, unsupported type)
├─ Output\                    bol_headers.csv, bol_lines.csv (cumulative, one row per BOL / per line)
├─ Logs\                      run_log, review_log, error_log, processed_history, ai_usage files
├─ Debug\<RunID>\             Normalised text per page (for writing and fixing patterns)
├─ Config\bol_patterns.xlsx
└─ scripts\*.ps1

%OneDrive%\BOL-Handoff\        Synced to OneDrive for Business
├─ ready\                     JSON + source file per passed document (cloud flow input)
├─ imported\                  Moved here by the cloud flow after a successful import
├─ failed\                    Moved here by the cloud flow when an import fails
└─ review-queue\              One small JSON per document awaiting review (digest input)
```

---

## 5. The pattern workbook

`bol_patterns.xlsx` holds everything that changes when a carrier changes its form. The flow reads it at the start of every run, so a pattern fix needs no change to the flow. Each sheet holds one Excel table; every cell is stored as text.

### 5.1 Sheets and columns

| Sheet | Columns | Purpose |
|---|---|---|
| **Settings** | Key, Value, Notes | Paths, thresholds, OCR choice, AI switch, pattern version |
| **Carriers** | CarrierCode, CarrierName, SCAC, DetectRegex, Priority, Active, Notes | Carrier detection. First active row (by Priority) whose `DetectRegex` matches the document wins. No match means profile `GENERIC`. |
| **Patterns** | PatternID, Active, CarrierCode, Field, Priority, MultiMatch, Regex, PostProcess, Notes | Header-field patterns (section 5.3) |
| **LineItemPatterns** | PatternID, Active, CarrierCode, Priority, SectionStartRegex, SectionEndRegex, RowRegex, Notes | Line-item table patterns (section 5.4) |
| **CodeMap** | Category, RawValue, Normalized | Maps printed values to codes: package types (`PALLETS` → `PLT`), freight terms (`PPD` → `PREPAID`), hazmat (`X` → `Y`) |
| **ValidationRules** | RuleID, Field, Check, Parameter, Severity, Message | Validation (section 7.1) |
| **OcrCleanup** | Order, Active, Find, Replace, Notes | Find/replace regexes applied, in order, to OCR text only |
| **Changelog** | Version, Date, Change, ChangedBy | One row per pattern release |

### 5.2 Rules for writing patterns

1. **The regex dialect is .NET.** Power Automate for desktop uses .NET regular expressions. The repository's `tools/check_parity.py` confirms that every pattern gives identical results in .NET and in the Python reference extractor (2,640 checks, 0 differences on the sample set).
2. **The whole match is the value.** The `Parse text` action returns the whole match, not capture groups. Put the label in a look-behind `(?<=...)` and any trailing context in a look-ahead `(?=...)`. Example: `(?<=\bPRO[ ]?:[ ]?)\d{3}-\d{7}\b` returns only the number.
3. **Write patterns against normalised text.** Before matching, the flow removes `\r`, collapses runs of spaces and tabs into one space, trims each line and drops blank lines. So use `[ ]?` or a single space, and `\n` for line breaks. Never write `\r\n` or `\s{2,}`.
4. **Put flags inline.** Use `(?i)` for case-insensitive matching and `(?m)` when `^` and `$` must match at line starts and ends. Leave the `Ignore case` option in the action off, so the workbook alone decides.
5. **Require a digit in identifiers.** `(?=[A-Z0-9-]*\d)` stops labels such as `BOL Ref` or `STRAIGHT BILL OF LADING - NOT NEGOTIABLE` from being read as a BOL number.
6. **Do not let a single-line value cross a line.** Use `[^\n]+` or `[ ]` instead of `.*` or `\s+` between label and value.
7. **Test before activating.** Run the reference extractor on the samples (section 10.2) and confirm that no score drops.

### 5.3 Header fields: starter patterns

There are 22 generic and 15 carrier-specific patterns. The complete list with every regex is in [`PATTERNS.md`](PATTERNS.md); the generic set is reproduced here because it is the fallback for any unknown carrier.

How patterns are applied:

- **Single-value fields:** the carrier's patterns run first, then the GENERIC patterns, each group in `Priority` order. The first non-empty match wins, and its `PatternID` is recorded in the output.
- **Multi-value fields** (`MultiMatch = Y`: PO and reference numbers): every active pattern for the carrier and GENERIC runs. All matches are kept, de-duplicated, in order of appearance, and joined with `;`.

| Field | Output columns | PostProcess |
|---|---|---|
| BOL_NUMBER | BOLNumber | UPPER |
| PRO_NUMBER | PRONumber | UPPER |
| SHIP_DATE | ShipDate (yyyy-MM-dd) | DATE: tries each format in `Settings.DateFormats` |
| SHIPPER_BLOCK | ShipperName, ShipperAddress, ShipperCity, ShipperState, ShipperZip | PARTY (section 6.10) |
| CONSIGNEE_BLOCK | Consignee… (same five) | PARTY |
| CARRIER_NAME | CarrierName (falls back to the profile's CarrierName) | TRIM |
| SCAC | SCAC | UPPER |
| FREIGHT_TERMS | FreightTerms (PREPAID, COLLECT, THIRD_PARTY) | MAP:TERMS via CodeMap |
| PO_NUMBERS | PONumbers | multi |
| REF_NUMBERS | RefNumbers | multi |
| TOTAL_PIECES, TOTAL_WEIGHT | TotalPieces, TotalWeightLbs (cross-checks) | INT (commas removed) |

Generic starter patterns:

**BOL number**: label and value on one line, then value on the next line:

```regex
(?i)(?<=\b(?:Bill\s+of\s+Lading|B\s*/\s*L|BOL)[ ]?(?:Number|No\.?|Num\.?|#)?[ ]?[:#.]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,24}\b
(?i)(?<=\b(?:Bill\s+of\s+Lading|BOL)[ ]?(?:Number|No\.?|#)[ ]?[:#]?\n)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,24}\b
```

**PRO number**:

```regex
(?i)(?<=\b(?:PRO\b|Freight\s+Bill)[ ]?(?:Number|No\.?|Num\.?|#)?[ ]?[:#.]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{5,20}\b
```

**Ship date** (numeric US, ISO, `01-Dec-2026`, `Dec 1, 2026`):

```regex
(?i)(?<=\b(?:Ship(?:ment)?\s+Date|Date\s+Shipped|Pick\s?up\s+Date|Tendered|Date)[ ]?[:.]?[ ]?)(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}-\d{2}-\d{2}|\d{1,2}-[A-Z]{3}-\d{4}|[A-Z]{3,9}\.?\s\d{1,2},\s?\d{4})
```

**Shipper block** (three lines: name, address, city/state/ZIP). Three alternatives, tried in order: VICS sub-labels, label on its own line, label on the same line as the name:

```regex
(?i)(?<=\bSHIP\s+FROM\b(?:(?!\bSHIP\s+TO\b)[\s\S]){0,400}?)Name:[^\n]*\n(?:[^\n]*\n){0,3}?Address:[^\n]*\n(?:[^\n]*\n){0,3}?City/State/Zip:[^\n]*
(?im)(?<=^(?:SHIP\s+FROM|SHIPPER(?:\s+NAME\s*&\s*ADDRESS)?|FROM|ORIGIN)[ ]?:?\n)(?!(?:DESTINATION|CONSIGNEE|SHIP\s+TO)\b)[^\n]+\n[^\n]+\n[^\n]+
(?im)(?<=^(?:Ship\s+From|Shipper|From)[ ]?:[ ])[^\n]+\n[^\n]+\n[^\n]+
```

**Consignee block**: the same three shapes with `SHIP TO`, `CONSIGNEE`, `TO`, `DESTINATION`, `DELIVER TO` (see `PATTERNS.md`).

**Carrier name and SCAC**:

```regex
(?im)(?<=\bCarrier(?:\s+Name)?[ ]?:[ ]?)[^\n]+?(?=\sSCAC\b|$)
(?i)(?<=\bSCAC[ ]?[:#]?[ ]?)[A-Z]{2,4}\b
```

**Freight terms**: ticked box before the option, ticked box after it, then label and word:

```regex
(?i)(?<=[\[(|][ ]?X[ ]?[\])|][ .]?)(?:Prepaid|Collect|3rd\s+Party|Third\s+Party)
(?i)\b(?:PPD|COL|3RD|Prepaid|Collect)(?=[ ]?[\[(|][ ]?X[ ]?[\])|])
(?i)(?<=\b(?:Freight\s+(?:Charge\s+)?Terms|Terms|Payment|Charges)[ ]?:[ ]?)(?:Prepaid|Collect|(?:Bill\s+To\s+)?(?:3rd|Third)\s+Party|PPD|COL)
```

**PO numbers** (multi) and **reference numbers** (multi):

```regex
(?i)(?<=\b(?:P\.?\s?O\.?|Purchase\s+Order(?:\(s\))?|Cust(?:omer)?\s+PO)[ ]?(?:Number|No\.?|#)?[ ]?[:#]?[ ]?)\d{6,12}\b
(?i)(?<=\bPurchase\s+Order(?:\(s\))?[ ]?:[^\n]*,[ ]?)\d{6,12}\b
(?i)(?<=\b(?:Shipper\s+Ref(?:erence)?|BOL\s+Ref|Ref(?:erence)?|Load\s?(?:#|No\.?))[ ]?[:#]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,20}\b
```

**Printed totals** (used only for cross-checks): see `G-TPC-01` and `G-TWT-01` to `G-TWT-03` in `PATTERNS.md`.

### 5.4 Line items: starter patterns

A table row needs seven values from one match, so line items use named groups and run in PowerShell (`ExtractLineItems.ps1`), which uses the same .NET regex engine. For each line-item pattern of the carrier profile (then GENERIC), the script:

1. finds `SectionStartRegex` (the table heading) in each page;
2. takes the text up to `SectionEndRegex` (the totals line, a signature block or the page footer);
3. **collapses all whitespace, including line breaks, into single spaces**, so it no longer matters whether the PDF text puts a row on one line or one cell per line (both happen);
4. applies `RowRegex` repeatedly.

The first pattern that returns at least one row wins. Named groups: `pcs`, `type`, `wt`, `hm` (optional), `desc`, `nmfc`, `cls`.

The building blocks shared by every row pattern:

| Group | Regex | Notes |
|---|---|---|
| pieces | `(?<pcs>\d{1,3})` | |
| package type | `(?<type>[A-Z]{2,8})` | Normalised through CodeMap |
| weight | `(?<wt>(?:\d{1,3}(?:,\d{3})+\|\d{1,6}))` | With or without thousands separators |
| hazmat | `(?:(?<hm>X) )?` or `(?<hm>YES\|NO)` or `(?<hm>[YN])` | Depends on the layout |
| description | `(?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?)` | Lazy: stops at the first column that fits |
| NMFC | `(?<nmfc>\d{5,6}(?:-\d{1,2})?)` | Item and optional sub |
| class | `(?<cls>500\|400\|300\|250\|200\|175\|150\|125\|110\|100\|92\.5\|85\|77\.5\|70\|65\|60\|55\|50)` | The 18 NMFC classes, longest first |

(In the table above `\|` is Markdown escaping; the workbook has a plain `|`.)

The generic VICS row (QTY, TYPE, WEIGHT, HM, DESCRIPTION, NMFC, CLASS):

```regex
(?i)(?<pcs>\d{1,3}) (?<type>[A-Z]{2,8}) (?<wt>(?:\d{1,3}(?:,\d{3})+|\d{1,6})) (?:(?<hm>X) )?(?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?) (?<nmfc>\d{5,6}(?:-\d{1,2})?) (?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50)\b
```

When the description is the **last** column, the row ends where the next row begins, so the pattern ends with a look-ahead for the next row's start or the end of the section. From `CPLQ-LI-01`:

```regex
... (?<hm>YES|NO) (?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?)(?= \d{1,3} [A-Z]{2,8} \d|$)
```

Headings use a tolerant separator, `[\W_]*\s*`, between words, so OCR punctuation (`Class.`, `NMFCitem`, `_H.M.[X]`) does not break the match.

### 5.5 Adding a new carrier

1. Put 3 to 5 real or synthetic examples of the carrier's BOL in `C:\BOL\Inbox` and run the flow. They will most likely fail and go to review. That is expected.
2. Open `C:\BOL\Debug\<RunID>\` and read the normalised text. Write patterns against **this** text, not against what you see on the paper.
3. Add a row to **Carriers** with a `DetectRegex` that matches the printed carrier name or `SCAC <code>`.
4. Add carrier-specific rows to **Patterns** only for fields the generic set misses. Give them `Priority` 10, 20, and so on.
5. Add a **LineItemPatterns** row for the carrier's table.
6. Test (section 10.2), bump `PatternVersion` in Settings, and add a Changelog row.

---

## 6. Desktop flow: step by step

Action names below are as they appear in Power Automate for desktop (2.5x releases). Microsoft occasionally renames options. If a name differs in your version, search the actions pane for the key word.

**Conventions:** variables use `PascalCase` (`%RunID%`, `%PageText%`). Subflows are named after what they do (`ExtractHeader`). Each subflow states its inputs and outputs at the top in a `Comment` action. See `DESIGN-DECISIONS.md` section 5 for all naming rules.

Create a new desktop flow named **BOL Extractor** with these subflows (right-click **Subflows → New subflow**):

| Subflow | Called from | Purpose |
|---|---|---|
| Main | (entry) | Orchestration and per-file error handling |
| Init | Main | Run ID, folders, variables |
| LoadConfig | Main | Read all workbook sheets |
| Purge | Main | Delete local files older than `RetentionDays` |
| ProcessCorrections | Main | Re-import documents the reviewer corrected |
| GetPages | Main | One file → list of normalised page texts and methods |
| OcrImage | GetPages | One image → OCR text |
| SplitDocuments | Main | Pages → documents |
| DetectCarrier | Main | Text → carrier profile |
| ExtractHeader | Main | Text + profile → header record |
| ParseParty | ExtractHeader | Block text → name, address, city, state, ZIP |
| ExtractLines | Main | Pages + profile → line-item table |
| Validate | Main, ProcessCorrections | Record + lines → issues, status |
| AIFallback | Main | Optional AI retry for a failed document |
| WriteOutputs | Main, ProcessCorrections | CSVs, handoff JSON, history |
| SendToReview | Main | Review folder, corrections.csv, review-queue JSON, review log |
| WriteRunLog | Main | Run summary |

### 6.1 Main

| # | Action | Key settings |
|---|---|---|
| 1 | Run subflow | `Init` |
| 2 | Run subflow | `LoadConfig` |
| 3 | Run subflow | `Purge` |
| 4 | Run subflow | `ProcessCorrections` |
| 5 | Get files in folder | Folder `%Root%\Inbox`; File filter `*.pdf;*.jpg;*.jpeg;*.png;*.tif;*.tiff;*.heic;*.heif`; Include subfolders **off**; Sort by **Creation time**, ascending. Output `%InboxFiles%` |
| 6 | Get files in folder | Folder `%Root%\Inbox`; filter `*`. Output `%AllInboxFiles%`. Any file in this list but not in `%InboxFiles%` has an unsupported type: move it to `%Root%\Error` and add an `error_log` row (steps 6a to 6c, a `For each` with an `If`) |
| 7 | For each | `%InboxFiles%` → `%CurrentFile%` |
| 8 | ↳ On block error (wrap steps 9 to 22 in a block) | **Continue flow run**, **Go to beginning of next loop iteration**, and on error run subflow-less actions: `Move file(s)` `%CurrentFile%` to `%Root%\Error`; `Get last error` → `%LastError%`; append an `error_log` row with `%LastError.Message%` |
| 9 | ↳ Set variable | `%FileStem%` = `%CurrentFile.NameWithoutExtension%` |
| 10 | ↳ Move file(s) | `%CurrentFile%` → `%RunDir%\in` (locks the file for this run). Output `%WorkFile%` |
| 11 | ↳ Run subflow | `GetPages` (input `%WorkFile%` → output `%Pages%`, a data table with columns `PageNo, Text, Method`) |
| 12 | ↳ Run subflow | `SplitDocuments` (→ `%Docs%`, a list of custom objects `{DocIndex, FirstPage, LastPage, Text}`) |
| 13 | ↳ For each | `%Docs%` → `%Doc%` |
| 14 | ↳↳ Run subflow | `DetectCarrier` (`%Doc['Text']%` → `%Profile%`) |
| 15 | ↳↳ Run subflow | `ExtractHeader` (→ `%Rec%`, a custom object; section 6.9) |
| 16 | ↳↳ Run subflow | `ExtractLines` (→ `%Lines%` data table, `%LinePatternID%`) |
| 17 | ↳↳ Run subflow | `Validate` (→ `%Issues%` data table, `%Status%` = `PASSED` or `REVIEW`) |
| 18 | ↳↳ If | `%Status% = 'REVIEW'` and `%Settings['AIFallbackEnabled']% = 'TRUE'` → Run subflow `AIFallback`, which may update `%Rec%`, `%Lines%`, `%Issues%` and `%Status%` |
| 19 | ↳↳ If / Else | `%Status% = 'PASSED'` → Run subflow `WriteOutputs`; Else → Run subflow `SendToReview` |
| 20 | ↳↳ Increase variable | `%CountPassed%` or `%CountReview%` |
| 21 | ↳ Create folder | `%Root%\Processed\%RunMonth%` (no error if it exists) |
| 22 | ↳ Move file(s) | `%WorkFile%` → `%Root%\Processed\%RunMonth%`; If file exists: **Add sequential suffix** |
| 23 | Run subflow | `WriteRunLog` |
| 24 | Delete folder | `%RunDir%` |
| 25 | Display message | Title `BOL Extractor`; message `Run %RunID%: %CountFiles% files, %CountPassed% passed, %CountReview% to review, %CountError% errors.` |

### 6.2 Init

| # | Action | Key settings |
|---|---|---|
| 1 | Get current date and time | → `%Now%` |
| 2 | Convert datetime to text | `%Now%`, custom format `yyyyMMdd-HHmmss` → `%RunID%` |
| 3 | Convert datetime to text | `%Now%`, custom format `yyyy-MM` → `%RunMonth%` |
| 4 | Set variable | `%Root%` = `C:\BOL` (the only hard-coded path; everything else comes from Settings) |
| 5 | Set variable | `%RunDir%` = `%Root%\Work\%RunID%` |
| 6 | Create folder (×n) | `Inbox`, `Work\%RunID%\in`, `Processed`, `Review\Pending`, `Review\Corrected`, `Review\Rejected`, `Error`, `Output`, `Logs`, `Debug\%RunID%` under `%Root%` |
| 7 | Set variable (×4) | `%CountFiles%`, `%CountPassed%`, `%CountReview%`, `%CountError%` = 0 |

### 6.3 LoadConfig

| # | Action | Key settings |
|---|---|---|
| 1 | Copy file(s) | `%Root%\Config\bol_patterns.xlsx` → `%RunDir%` (read a copy, so the workbook can stay open in Excel while the flow runs) |
| 2 | Launch Excel | **and open the following document** `%RunDir%\bol_patterns.xlsx`; Make instance visible **off**; Open as read-only **on** → `%ExcelCfg%` |
| 3 | Set active Excel worksheet | Name `Settings` |
| 4 | Read from Excel worksheet | Retrieve **All available values from worksheet**; Advanced: First line of range contains column names **on** → `%SettingsTable%` |
| 5 | Set variable | `%Settings%` = `%{}%` (empty custom object) |
| 6 | For each | `%SettingsTable%` → `%Row%`: Set variable `%Settings[Row['Key']]%` = `%Row['Value']%` |
| 7 | Repeat steps 3 to 4 | For `Carriers` → `%Carriers%`, `Patterns` → `%Patterns%`, `LineItemPatterns` → `%LinePatterns%`, `CodeMap` → `%CodeMap%`, `ValidationRules` → `%Rules%`, `OcrCleanup` → `%OcrCleanup%` |
| 8 | Close Excel | **Do not save document** |
| 9 | Write to CSV file | `%LinePatterns%` → `%RunDir%\line_patterns.csv`; Encoding UTF-8; Include column names **on** (input for `ExtractLineItems.ps1`) |
| 10 | Replace text | `%Settings['HandoffFolder']%`, find `%OneDrive%` (Use regular expressions **off**), replace with the value from `Get Windows environment variable` `OneDrive` → `%HandoffDir%` |

Sort order matters. Sort the **Carriers** and **Patterns** tables in Excel by `CarrierCode`, `Field`, `Priority` before saving, so the flow can process rows in table order. (Or add the action `Sort data table` if your version has it.)

### 6.4 Purge (retention)

| # | Action | Key settings |
|---|---|---|
| 1 | Add to datetime | `%Now%`, add `-%Settings['RetentionDays']%` days → `%PurgeBefore%` |
| 2 | Get files in folder | `%Root%\Processed`, Include subfolders **on** → `%Old%` |
| 3 | For each | `%Old%` → `%F%`: If `%F.LastModified% < %PurgeBefore%` → Delete file(s) `%F%` |
| 4 | Repeat 2 to 3 | For `%Root%\Review\Rejected`, `%Root%\Error`, `%Root%\Debug`, `%Root%\Logs` (log files are monthly, so whole months age out), and `%HandoffDir%\imported` |
| 5 | Get subfolders in folder | `%Root%\Debug`, `%Root%\Review\Rejected` → delete empty folders older than `%PurgeBefore%` |

`Review\Pending` and `Review\Corrected` are **never** purged automatically. Open review items are work in progress; the digest keeps reporting them.

### 6.5 GetPages (text or OCR, per page)

Inputs: `%WorkFile%`. Output: data table `%Pages%` with columns `PageNo`, `Text`, `Method`.

| # | Action | Key settings |
|---|---|---|
| 1 | Set variable | `%Pages%` = `%{^['PageNo','Text','Method']}%` (data table with headers, no rows) |
| 2 | Switch | `%WorkFile.Extension%` (lower-cased with `Change text case`) |
| 3 | Case `.pdf` | steps 4 to 16 |
| 4 | ↳ Loop | `%PageNo%` from 1 to `%Settings['MaxPagesPerFile']%`, step 1 |
| 5 | ↳↳ Extract text from PDF | PDF file `%WorkFile%`; Pages to extract **Single**; Single page number `%PageNo%`; Optimize for structured data **off** (test both, section 10.3) → `%RawText%`. **On error:** Continue flow run, **Go to label** `EndPages`. Going past the last page raises the error that ends the loop. PAD has no page-count action, so this is the reliable stop. |
| 6 | ↳↳ Run subflow `Normalise` (or inline steps 6a to 6d) | 6a Replace text `\r` → empty (regex on). 6b Replace text `[ \t\u00a0]+` → single space (regex on). 6c Replace text `(?m)^ \| $` → empty (regex on; written here with a Markdown-escaped bar, type a plain `\|`). 6d Replace text `(?<=\n)\n+` → empty (regex on). 6e Trim text. → `%PageText%` |
| 7 | ↳↳ Get length of text | `%PageText%` → `%Len%` (or use `%PageText.Length%`) |
| 8 | ↳↳ If | `%Len% >= %Settings['MinTextCharsPerPage']%` → add row `[%PageNo%, %PageText%, 'PDF_TEXT']` to `%Pages%`; **Next loop** |
| 9 | ↳↳ Else: scanned page | |
| 10 | ↳↳ Run DOS command | `"%Settings['MagickExe']%" -density %Settings['RasterDpi']% "%WorkFile%[%PageNo - 1%]" -colorspace Gray "%RunDir%\p%PageNo%.png"` (ImageMagick page numbers start at 0). Working folder `%RunDir%`. → `%CmdOut%`, `%CmdErr%`. If `%CmdErr%` is not empty → throw an error (`Throw error` action) with the text. |
| 11 | ↳↳ Set variable | `%ImageKind%` = `Scan` |
| 12 | ↳↳ Run subflow | `OcrImage` (`%RunDir%\p%PageNo%.png` → `%OcrText%`) |
| 13 | ↳↳ Add row to data table | `[%PageNo%, %OcrText%, %Settings['OcrEngine']%]` |
| 14 | ↳ Label | `EndPages` |
| 15 | ↳ If | `%Pages.RowsCount% = 0` → Throw error `No readable pages` (the file goes to `Error`) |
| 16 | Case `.heic`, `.heif` | Run DOS command `"%Settings['MagickExe']%" "%WorkFile%" -quality 92 "%RunDir%\photo.jpg"` → then treat `%RunDir%\photo.jpg` as below |
| 17 | Case `.jpg`, `.jpeg`, `.png`, `.tif`, `.tiff` | Set `%ImageKind%` = `Photo`; Run subflow `OcrImage`; add row `[1, %OcrText%, %Settings['OcrEngine']%]` |
| 18 | (all cases) For each `%Pages%` row | Write text to file `%Root%\Debug\%RunID%\%FileStem%_p%PageNo%.txt`, encoding UTF-8 (this debug text is what you write patterns against) |

**Alternative to step 10:** `Extract images from PDF` (Pages **Single**, `%PageNo%`) saves the embedded scan image without ImageMagick or Ghostscript. It works for most scanner PDFs (one image per page), but not for PDFs whose scan is split into strips or layers. Use the ImageMagick command if pages come out blank or fragmented.

### 6.6 OcrImage

Inputs: `%ImagePath%`, `%ImageKind%` (`Scan` or `Photo`). Output: `%OcrText%`.

| # | Action | Key settings |
|---|---|---|
| 1 | Set variable | `%PreArgs%` = `%Settings['Preprocess' + ImageKind + 'Args']%` (`PreprocessScanArgs` or `PreprocessPhotoArgs`) |
| 2 | If | `%PreArgs% <> 'NONE'` → Run DOS command `"%Settings['MagickExe']%" "%ImagePath%" %PreArgs% "%RunDir%\pre.png"` and set `%ImagePath%` = `%RunDir%\pre.png` |
| 3 | Switch | `%Settings['OcrEngine']%` |
| 4 | Case `TESSERACT_CLI` | Run DOS command `"%Settings['TesseractExe']%" "%ImagePath%" stdout %Settings['TesseractArgs']%` → `%OcrText%` (standard output). Advanced: set the command's output encoding to **UTF-8** (or add `-c tessedit_char_whitelist=` rules only after testing). |
| 5 | Case `PAD_TESSERACT` | Extract text with OCR: OCR engine type **Tesseract engine**; Search in **Image**; Image file `%ImagePath%`; Language **English**; Image width multiplier **1**; Image height multiplier **1** (try 2 for small text) → `%OcrText%` |
| 6 | Case `PAD_WINDOWS` | Extract text with OCR: OCR engine type **Windows OCR engine**; Search in **Image**; Windows OCR language **English** → `%OcrText%` |
| 7 | Normalise | The same four Replace text steps as 6.5 step 6 |
| 8 | For each | `%OcrCleanup%` row (table order = `Order`) with `Active = 'Y'`: Replace text `%OcrText%`, Text to find `%Row['Find']%`, Use regular expressions **on**, Replace with `%Row['Replace']%` |
| 9 | Trim text | → `%OcrText%` |

Why the Tesseract command line is the default: its `--psm 6` mode ("assume a single uniform block of text") keeps each table row on one line. In testing, Tesseract's default mode (psm 3) split the line-item table into separate column blocks, which made rows impossible to reassemble. Check whether your PAD version's Tesseract action exposes a page segmentation setting; if it does, set it to 6 and compare again.

### 6.7 SplitDocuments (multi-BOL files)

Rule: **a page whose BOL number differs from the current document's BOL number starts a new document. A page with no BOL number belongs to the current document.**

| # | Action | Key settings |
|---|---|---|
| 1 | Set variable | `%Docs%` = `%[]%`; `%CurBOL%` = empty; `%DocIndex%` = 0 |
| 2 | For each | `%Pages%` → `%P%` |
| 3 | ↳ Run subflow | `DetectCarrier` (`%P['Text']%` → `%PageProfile%`) |
| 4 | ↳ Run subflow | `FindField` with Field `BOL_NUMBER`, Profile `%PageProfile%`, Text `%P['Text']%` → `%PageBOL%` |
| 5 | ↳ If | `%DocIndex% = 0` **or** (`%PageBOL%` is not empty **and** `%PageBOL% <> %CurBOL%`) |
| 6 | ↳↳ Increase variable | `%DocIndex%` by 1; Set `%CurBOL%` = `%PageBOL%`; add a new custom object `{DocIndex, FirstPage: P.PageNo, LastPage: P.PageNo, Text: P.Text, PageTexts: [P.Text]}` to `%Docs%` |
| 7 | ↳ Else | Update the last document: `LastPage` = `%P['PageNo']%`; `Text` = `Text` + newline + `%P['Text']%`; append to `PageTexts` |

Then, for each document of a PDF with more than one document, run **Extract PDF file pages to new PDF file** (Page selection `%Doc['FirstPage']%-%Doc['LastPage']%`, output `%RunDir%\%FileStem%_doc%DocIndex%.pdf`). That per-document PDF is the file uploaded to SharePoint and sent to the AI fallback.

### 6.8 DetectCarrier

| # | Action | Key settings |
|---|---|---|
| 1 | Set variable | `%Profile%` = `GENERIC` |
| 2 | For each | `%Carriers%` row (sorted by Priority) with `Active = 'Y'` |
| 3 | ↳ Parse text | Text `%Text%`; Text to find `%Row['DetectRegex']%`; Is regular expression **on**; First occurrence only **on** → `%M%` |
| 4 | ↳ If | `%M%` is not empty → Set `%Profile%` = `%Row['CarrierCode']%`; **Exit loop** |

### 6.9 ExtractHeader and FindField

**FindField** (helper subflow). Inputs: `%Field%`, `%Profile%`, `%Text%`. Outputs: `%Value%` (text, or a list for multi fields) and `%UsedIDs%`.

| # | Action | Key settings |
|---|---|---|
| 1 | Set variable | `%Value%` = empty; `%Values%` = `%[]%`; `%UsedIDs%` = empty |
| 2 | Set variable | `%Passes%` = `%[Profile, 'GENERIC']%` (or just `['GENERIC']` when the profile is GENERIC) |
| 3 | For each | `%Passes%` → `%Pass%` |
| 4 | ↳ For each | `%Patterns%` → `%Row%` (table sorted by CarrierCode, Field, Priority) |
| 5 | ↳↳ If | `%Row['Active']% = 'Y'` and `%Row['Field']% = %Field%` and `%Row['CarrierCode']% = %Pass%` |
| 6 | ↳↳↳ If `%Row['MultiMatch']% = 'Y'` | Parse text: Is regular expression **on**; First occurrence only **off** → `%Matches%`. For each match not already in `%Values%`: Add item to list. Append `%Row['PatternID']%` to `%UsedIDs%` if anything matched. |
| 7 | ↳↳↳ Else | Parse text: First occurrence only **on** → `%Match%`. If `%Match%` is not empty: Set `%Value%` = `%Match%`; `%UsedIDs%` = `%Row['PatternID']%`; **Exit loop** (both loops: set a flag `%Found%` and test it after the inner loop) |

**ExtractHeader**. Inputs: `%Doc%`, `%Profile%`. Output: custom object `%Rec%`.

| # | Action | Key settings |
|---|---|---|
| 1 | Set variable | `%Rec%` = `%{'SourceFile': CurrentFile.Name, 'DocIndex': Doc['DocIndex'], 'RunID': RunID, 'CarrierProfile': Profile, 'PatternVersion': Settings['PatternVersion']}%` |
| 2 | FindField `BOL_NUMBER` | Change text case → upper case → `%Rec['BOLNumber']%` |
| 3 | FindField `PRO_NUMBER` | upper case → `%Rec['PRONumber']%` |
| 4 | FindField `SHIP_DATE` | Then for each format in `%Settings['DateFormats']%` split on `;`: Convert text to datetime, **Date is represented in custom format**, custom format = the item. **On error:** Continue, next loop iteration. On success: Convert datetime to text `yyyy-MM-dd` → `%Rec['ShipDate']%`; Exit loop. If no format works, `ShipDate` stays empty, and rule V-06 fails the document. |
| 5 | FindField `SHIPPER_BLOCK` | Run subflow `ParseParty` → `%Rec['ShipperName']%`, `ShipperAddress`, `ShipperCity`, `ShipperState`, `ShipperZip` |
| 6 | FindField `CONSIGNEE_BLOCK` | `ParseParty` → `Consignee…` |
| 7 | FindField `CARRIER_NAME` | If empty and `%Profile% <> 'GENERIC'`: use the Carriers row's `CarrierName` |
| 8 | FindField `SCAC` | upper case |
| 9 | FindField `FREIGHT_TERMS` | Replace text `\s+` → single space; upper case; look up in `%CodeMap%` (Category `TERMS`) → `PREPAID`, `COLLECT` or `THIRD_PARTY`; empty if not mapped |
| 10 | FindField `PO_NUMBERS`, `REF_NUMBERS` | Join text with `;` |
| 11 | FindField `TOTAL_PIECES`, `TOTAL_WEIGHT` | Replace text `,` → empty |
| 12 | Set variable | `%Rec['PatternIDs']%` = all `%UsedIDs%` joined with `;` (each output row records which patterns produced it, for auditing) |

### 6.10 ParseParty

Input: `%Block%` (three or more lines) and the `PostProcess` value of the winning pattern (`PARTY`, or `PARTY:1,3,5` for interleaved layouts). Outputs: name, address, city, state, ZIP.

| # | Action | Key settings |
|---|---|---|
| 1 | Split text | `%Block%`, Separator **New line** → `%Lines%` |
| 2 | For each line | Replace text with `%Settings['PartyLineStopRegex']%` → empty (cuts text that OCR pulled in from the right-hand column, e.g. `Reno, NV 89502 Trailer number: TR73829`) |
| 3 | If | Any line starts with `Name:` (Parse text `(?i)^Name:`) → VICS mode: take the lines starting `Name:`, `Address:` and `City/State/Zip:`, and remove those labels with Replace text `(?i)^(Name\|Address\|City/State/Zip):\s?` |
| 4 | Else | Take the lines given by PostProcess (default 1, 2, 3; `PARTY:1,3,5` takes lines 1, 3 and 5) |
| 5 | Parse text (×3) on the city/state/ZIP line | City `^.+?(?=,?\s[A-Z]{2}\s\d{5})`; State `(?<=\s)[A-Z]{2}(?=\s\d{5}(?:-\d{4})?(?!\d))`; ZIP `(?<=\s[A-Z]{2}\s)\d{5}(?:-\d{4})?(?!\d)` |

### 6.11 ExtractLines

| # | Action | Key settings |
|---|---|---|
| 1 | Create folder | `%RunDir%\doc_%DocIndex%` |
| 2 | For each | `%Doc['PageTexts']%`: Write text to file `page_001.txt`, `page_002.txt` and so on (UTF-8) |
| 3 | Run PowerShell script | `& 'C:\BOL\scripts\ExtractLineItems.ps1' -PatternsCsv '%RunDir%\line_patterns.csv' -CarrierProfile '%Profile%' -PagesDir '%RunDir%\doc_%DocIndex%' -OutCsv '%RunDir%\doc_%DocIndex%\lines.csv'` → `%LinePatternID%` (trim it), `%PsErrors%`. If `%PsErrors%` is not empty → Throw error |
| 4 | Read from CSV file | `lines.csv`, encoding UTF-8, First line contains column names **on** → `%RawLines%` |
| 5 | For each row | Map `TypeRaw` with CodeMap `PKG` → `PackageType` (unmapped values are kept as printed, so validation fails them visibly); map `HazmatRaw` with CodeMap `HAZMAT` (empty → `N`); `WeightRaw` without commas → `WeightLbs`; add `LineNo`. Build `%Lines%` with columns `LineNo, Pieces, PackageType, Description, WeightLbs, FreightClass, NMFC, Hazmat`. |

### 6.12 Validate

Covered in section 7.1. Implement each `Check` type as a `Switch` case over `%Rules%`, adding a row `[RuleID, Field, Severity, Message, Value]` to `%Issues%` for each failure. `%Status%` = `REVIEW` if any issue has Severity `FAIL`, else `PASSED`.

### 6.13 WriteOutputs

| # | Action | Key settings |
|---|---|---|
| 1 | Set variable | `%Rec['Status']%` = `PASSED`; `%Rec['Warnings']%` = WARN messages joined with ` \| `; `%Rec['ProcessedAt']%` = now in `yyyy-MM-ddTHH:mm:ss`; `%Rec['ExtractionMethod']%` |
| 2 | Write to CSV file | One-row data table built from `%Rec%` in the fixed column order of section 8.1 → `%Root%\Output\bol_headers.csv`; **If file exists: Append**; include column names only when the file is new (check with `If file exists` first) |
| 3 | Write to CSV file | `%Lines%` plus `BOLNumber`, `SourceFile`, `DocIndex` columns → `bol_lines.csv`, same rules |
| 4 | Copy file(s) | The per-document source file → `%HandoffDir%\ready\%Rec['BOLNumber']%_%FileStem%.<ext>` (copy the **source first**) |
| 5 | Set variable | `%Handoff%` = `%{'schemaVersion': '1.0', 'header': Rec, 'lines': Lines, 'sourceFileName': ...}%` |
| 6 | Convert custom object to JSON | `%Handoff%` → `%Json%` |
| 7 | Write text to file | `%HandoffDir%\ready\%Rec['BOLNumber']%_%RunID%_%DocIndex%.json`; Encoding **UTF-8** (written **last**, because the JSON file is what starts the cloud flow) |
| 8 | Write to CSV file (append) | `%Root%\Logs\processed_history.csv`: `BOLNumber, SourceFile, DocIndex, RunID, ProcessedAt, Status`. Rule V-03 (duplicate BOL) reads this file. |

---

## 7. Validation, review and logging

### 7.1 Validation rules

Rules live in the **ValidationRules** sheet, so thresholds can change without editing the flow. `FAIL` sends the document to review; `WARN` is recorded in the `Warnings` column and the review log, but the document passes.

| Rule | Field | Check | Severity | What it catches |
|---|---|---|---|---|
| V-01 | BOL_NUMBER | REQUIRED | FAIL | Missing BOL number |
| V-02 | BOL_NUMBER | REGEX `^[A-Z0-9][A-Z0-9-]{4,24}$` | FAIL | OCR garbage in the number |
| V-03 | BOL_NUMBER | UNIQUE (processed_history.csv) | FAIL | The same BOL processed twice |
| V-04 | PRO_NUMBER | REGEX (empty or `^[A-Z0-9][A-Z0-9-]{5,20}$`) | FAIL | Malformed PRO number |
| V-05 | PRO_NUMBER | REQUIRED | WARN | PRO numbers are often stickered after pickup |
| V-06 | SHIP_DATE | REQUIRED (parsed) | FAIL | Missing or unparseable date |
| V-07 | SHIP_DATE | DATE_WINDOW (−365 / +30 days) | FAIL | Misread years, swapped digits |
| V-08, V-11 | SHIPPER/CONSIGNEE_NAME | REQUIRED | FAIL | Missing party |
| V-09, V-12 | …_ZIP | REGEX `^\d{5}(-\d{4})?$` | FAIL | Missing or broken ZIP |
| V-10, V-13 | …_STATE | IN_LIST (50 states + DC, PR) | FAIL | Missing or misread state |
| V-14 | CARRIER_NAME or SCAC | ANY_REQUIRED | FAIL | No carrier identified |
| V-15 | SCAC | REGEX `^[A-Z]{2,4}$` | FAIL | Malformed SCAC |
| V-16 | SCAC | PROFILE_SCAC | WARN | SCAC differs from the detected carrier |
| V-17 | FREIGHT_TERMS | IN_LIST | FAIL | Terms not recognised |
| V-18 | LINES | MIN_LINES 1 | FAIL | Line-item table not read |
| V-19 | Line pieces | RANGE 1 to 999 | FAIL | |
| V-20 | Line weight | RANGE 1 to 48,000 lb | FAIL | Merged or misread digits |
| V-21 | Line class | IN_LIST (18 classes) | FAIL | `775` instead of `77.5` |
| V-22 | Line NMFC | REGEX | FAIL | |
| V-23 | Line package type | IN_LIST (CodeMap codes) | FAIL | Unmapped or misread type |
| V-24 | Line hazmat | IN_LIST Y/N | FAIL | |
| V-25 | TOTAL_PIECES | SUM_MATCH (exact) | FAIL | A missed or extra row, or a misread count |
| V-26 | TOTAL_WEIGHT | SUM_MATCH (±1%) | FAIL | A missed row or a misread weight |
| V-27 | Line hazmat | HAZMAT_NOTICE | WARN | Hazmat present: confirm emergency response information on paper |
| V-28 | Line hazmat | HAZMAT_CONSISTENCY | FAIL | Description has a UN/NA number but the hazmat flag is not Y |

V-25, V-26 and V-28 are the most valuable rules. The two sum checks compare independent printed values, so a misread digit in any line weight or count shows up as a mismatch. V-28 exists because testing found one photo where OCR merged the hazmat `X` into the description: the line read as non-hazardous and every other rule passed. Shipping a hazardous line as non-hazardous is the most serious error this tool can make, so this rule is not optional.

What validation **cannot** catch: a misread letter in a name or street address (`Logistics Bivd`). Free text has nothing to check against. See section 13.

### 7.2 The review process

```mermaid
flowchart TD
    F[Document fails validation] --> P[Review\Pending\ReviewID\<br/>source file, extracted.json, corrections.csv]
    F --> Q[review-queue JSON in OneDrive]
    Q --> D[Daily digest email 07:40]
    D --> RV{Reviewer opens the folder}
    RV -->|Pattern problem, repeats across documents| PT[Fix the workbook, test, bump version,<br/>move source back to Inbox]
    RV -->|One-off: bad scan, handwriting| C[Fill in the Corrected column in corrections.csv<br/>move folder to Review\Corrected]
    RV -->|Not a BOL or unreadable| X[Move folder to Review\Rejected,<br/>add a note in corrections.csv]
    C --> N[Next run: ProcessCorrections<br/>re-validates, then outputs with ManualCorrection = Yes]
    PT --> N2[Next run processes it normally]
```

**SendToReview** creates, for each failed document:

| File | Content |
|---|---|
| `Review\Pending\<ReviewID>\<source file>` | The per-document PDF or image. `ReviewID` = `<RunID>_<FileStem>_<DocIndex>`. |
| `extracted.json` | `%Rec%` and `%Lines%` exactly as extracted |
| `corrections.csv` | One row per header field and per line-item value: `Field, Extracted, Corrected, Issue`. The `Issue` column lists the failed rules for that field. Line-item fields are named `LINE.<n>.<Column>`, e.g. `LINE.2.WeightLbs`. To add a missing line, add rows `LINE.4.Pieces`, `LINE.4.PackageType` and so on. |
| `%HandoffDir%\review-queue\<ReviewID>.json` | Summary for the digest: ReviewID, SourceFile, BOLNumber, CarrierProfile, failed rules (structured and as one text field), the local folder path. Exact shape: [`HANDOFF.md`](HANDOFF.md) section 3. |

And appends one row per issue to `Logs\review_log_<yyyyMM>.csv`:
`Timestamp, RunID, ReviewID, SourceFile, DocIndex, BOLNumber, CarrierProfile, RuleID, Field, Severity, Message, ExtractedValue, PatternIDs, PatternVersion`.

This log answers the requirement "log the carrier and field that failed". To see which carrier's patterns need work, filter it by `CarrierProfile` and `Field`: a pivot table in Excel works well.

**ProcessCorrections** runs at the start of every run:

1. For each folder in `Review\Corrected`: read `extracted.json` (Convert JSON to custom object) and `corrections.csv`.
2. For each row with a non-empty `Corrected` value: overwrite the field (or the line value).
3. Run **Validate**. If it still fails, rewrite `corrections.csv` with the new issues, move the folder back to `Review\Pending`, and keep the review-queue JSON.
4. If it passes: set `ManualCorrection` = `Yes` and `ReviewedBy` = `%USERNAME%`, run **WriteOutputs**, delete the review-queue JSON, and move the folder to `Processed\<yyyy-MM>\reviewed\`.

The corrected values and the original extracted values both survive (`extracted.json` and `corrections.csv` are kept for the retention period), so every manual change is auditable.

### 7.3 Logs

| File | One row per | Columns |
|---|---|---|
| `Logs\run_log.csv` | Run | RunID, Start, End, Files, Documents, Passed, Review, Errors, AICalls, PatternVersion, OcrEngine |
| `Logs\review_log_<yyyyMM>.csv` | Validation issue | See 7.2 |
| `Logs\error_log_<yyyyMM>.csv` | File that could not be processed | Timestamp, RunID, SourceFile, Subflow, ErrorMessage |
| `Logs\processed_history.csv` | Passed document | BOLNumber, SourceFile, DocIndex, RunID, ProcessedAt, Status |
| `Logs\ai_usage_<yyyyMM>.txt` | Month | Pages sent to Document Intelligence (enforces the cap) |

`processed_history.csv` is never purged. Without it, the duplicate check could not see BOLs processed more than 90 days ago.

---

## 8. Output files and the handoff contract

### 8.1 `bol_headers.csv` (one row per bill of lading)

`RunID, SourceFile, DocIndex, Pages, BOLNumber, PRONumber, ShipDate, ShipperName, ShipperAddress, ShipperCity, ShipperState, ShipperZip, ConsigneeName, ConsigneeAddress, ConsigneeCity, ConsigneeState, ConsigneeZip, CarrierName, SCAC, FreightTerms, PONumbers, RefNumbers, TotalPieces, TotalWeightLbs, LineCount, HazmatPresent, CarrierProfile, ExtractionMethod, PatternIDs, LinePatternID, PatternVersion, Status, Warnings, ManualCorrection, ReviewedBy, ProcessedAt`

- Dates are `yyyy-MM-dd`; timestamps `yyyy-MM-ddTHH:mm:ss` local time.
- Multi-value fields (`PONumbers`, `RefNumbers`) are separated with `;`.
- `ExtractionMethod`: `PDF_TEXT`, `TESSERACT_CLI`, `PAD_TESSERACT`, `PAD_WINDOWS`, `AI_DOCINTEL`, or a combination joined with `+` for mixed documents.

### 8.2 `bol_lines.csv` (one row per line item)

`RunID, SourceFile, DocIndex, BOLNumber, LineNo, Pieces, PackageType, Description, WeightLbs, FreightClass, NMFC, Hazmat`

`PackageType` holds CodeMap codes (`PLT, SKD, CTN, DRM, BOX, CRT`); `Hazmat` holds `Y` or `N`.

### 8.3 Handoff JSON (`BOL-Handoff\ready\*.json`)

```json
{
  "schemaVersion": "1.0",
  "sourceFileName": "SO-539898_HPFQ_001.pdf",
  "header": {
    "BOLNumber": "SO-539898", "PRONumber": "6241752544", "ShipDate": "2026-11-08",
    "ShipperName": "Bluestem Fixtures Co", "ShipperAddress": "4112 Logistics Blvd",
    "ShipperCity": "Joliet", "ShipperState": "IL", "ShipperZip": "60436",
    "ConsigneeName": "Summit Ridge Supply", "ConsigneeAddress": "1524 Enterprise Ct",
    "ConsigneeCity": "Reno", "ConsigneeState": "NV", "ConsigneeZip": "89502",
    "CarrierName": "Harbor & Pine Freight", "SCAC": "HPFQ", "FreightTerms": "PREPAID",
    "PONumbers": "4500083563", "RefNumbers": "SO-97856",
    "TotalPieces": "3", "TotalWeightLbs": "819", "LineCount": "1", "HazmatPresent": "N",
    "CarrierProfile": "HPFQ", "ExtractionMethod": "PDF_TEXT", "PatternVersion": "1.0.0",
    "Warnings": "", "ManualCorrection": "No", "ReviewedBy": "",
    "RunID": "20261217-093012", "ProcessedAt": "2026-12-17T09:30:15"
  },
  "lines": [
    { "LineNo": "1", "Pieces": "3", "PackageType": "SKD", "Description": "FURNITURE, WOOD, KD",
      "WeightLbs": "819", "FreightClass": "125", "NMFC": "079300-03", "Hazmat": "N" }
  ]
}
```

All values are strings. The cloud flow converts types with `int()` and `formatDateTime()`. A change to this contract requires a new `schemaVersion` and a matching cloud flow change.

---

## 9. SharePoint and the cloud flows

### 9.1 SharePoint site and lists

Create a team or communication site, e.g. `/sites/BOL`. Then create:

**List: BOL Headers**

| Column | Type | Notes |
|---|---|---|
| Title | (rename display name to **BOL Number**) | Enforce unique values: **Yes**, Indexed |
| PRONumber | Single line of text | |
| ShipDate | Date only | |
| ShipperName, ShipperAddress, ShipperCity | Single line of text | |
| ShipperState | Single line of text | Max 2 |
| ShipperZip | Single line of text | Text, not number: keeps leading zeros (`08837`) |
| Consignee… (same five) | as above | |
| CarrierName | Single line of text | |
| SCAC | Single line of text | Max 4 |
| FreightTerms | Choice | PREPAID, COLLECT, THIRD_PARTY |
| PONumbers, RefNumbers | Multiple lines of text (plain) | |
| TotalPieces, TotalWeightLbs, LineCount | Number (0 decimals) | |
| HazmatPresent | Yes/No | |
| CarrierProfile, ExtractionMethod, PatternVersion, RunID | Single line of text | |
| Warnings | Multiple lines of text (plain) | |
| ManualCorrection | Yes/No | |
| ReviewedBy | Single line of text | |
| ProcessedAt | Date and time | |
| SourceDocument | Hyperlink | Link to the file in the library |

**List: BOL Line Items**

| Column | Type | Notes |
|---|---|---|
| Title | (rename to **Line Key**) | `<BOLNumber>-<LineNo>`; enforce unique values |
| BOL | Lookup → BOL Headers (Title) | Relationship behaviour: **cascade delete** (deleting a header removes its lines) |
| LineNo, Pieces, WeightLbs | Number | |
| PackageType | Choice | PLT, SKD, CTN, DRM, BOX, CRT |
| Description | Single line of text | |
| FreightClass | Single line of text | Text, so `77.5` and `92.5` stay exact |
| NMFC | Single line of text | Leading zeros |
| Hazmat | Yes/No | |

**Library: BOL Source Documents**, with columns `BOLNumber` (single line of text, indexed) and `CarrierCode`. Store files in folders `yyyy/MM`.

Turn on **versioning** for both lists (Settings → Versioning settings → Create a version each time you edit an item). Any manual edit in SharePoint then leaves a history.

### 9.2 Cloud flow 1: BOL – Import to SharePoint (standard connectors only)

| # | Action | Key settings |
|---|---|---|
| 1 | **Trigger:** OneDrive for Business, *When a file is created (properties only)* | Folder `/BOL-Handoff/ready`; Include subfolders **No**. Settings → **Trigger conditions:** `@endsWith(triggerOutputs()?['body/Name'], '.json')`. Settings → **Concurrency control on, degree 1** (one import at a time, so no races on the same BOL) |
| 2 | OneDrive: Get file content | File: trigger `Id` |
| 3 | Compose `JsonText` | `replace(string(body('Get_file_content')), decodeUriComponent('%EF%BB%BF'), '')` (strips a UTF-8 byte-order mark, which PAD may write) |
| 4 | Parse JSON | Content `json(outputs('JsonText'))`; Schema: generate from the sample in 8.3 |
| 5 | **Scope: Import** | steps 6 to 13 |
| 6 | ↳ Do until | Get file metadata using path `/BOL-Handoff/ready/@{body('Parse_JSON')?['sourceFileName']}` succeeds (Configure run after: has failed → Delay 1 minute). Limit count 10. (OneDrive may sync the JSON before the source file.) |
| 7 | ↳ Get file content using path | The source file |
| 8 | ↳ SharePoint: Create file | Site `/sites/BOL`; Folder `/BOL Source Documents/@{formatDateTime(utcNow(),'yyyy')}/@{formatDateTime(utcNow(),'MM')}`; File name `sourceFileName`; File content from step 7 |
| 9 | ↳ SharePoint: Get items | List **BOL Headers**; Filter query `Title eq '@{body('Parse_JSON')?['header']?['BOLNumber']}'`; Top count 1 |
| 10 | ↳ Condition | `length(body('Get_items')?['value'])` is greater than 0 → **Yes:** Update item (same fields) and delete its existing line items (Get items on BOL Line Items filtered by `BOL/Id`, then Apply to each → Delete item). **No:** Create item. (Idempotent: re-importing the same JSON updates rather than duplicates.) |
| 11 | ↳ Create item / Update item | Map every header field. `ShipDate`: `if(empty(...), null, ...)`. Numbers: `int(...)`. Yes/No fields: `equals(..., 'Y')` or `equals(..., 'Yes')`. `SourceDocument`: `concat('https://<tenant>.sharepoint.com', outputs('Create_file')?['body/Path'])` |
| 12 | ↳ Apply to each | `body('Parse_JSON')?['lines']` → Create item in **BOL Line Items**: Title `concat(BOLNumber,'-',LineNo)`; `BOL Id` = the header item's ID |
| 13 | ↳ OneDrive: Move or rename a file (×2) | JSON and source → `/BOL-Handoff/imported/` |
| 14 | **Scope: OnFailure** (Configure run after: Import **has failed** or **has timed out**) | Move the JSON to `/BOL-Handoff/failed/`; Office 365 Outlook *Send an email (V2)* to you with the file name and `result('Import')` errors |

### 9.3 Cloud flow 2: BOL – Daily review digest

| # | Action | Key settings |
|---|---|---|
| 1 | Trigger: Recurrence | Daily, 07:40, your time zone |
| 2 | OneDrive: List files in folder | `/BOL-Handoff/review-queue` |
| 3 | Filter array | `endsWith(item()?['Name'], '.json')` |
| 4 | Initialize variable `Rows` | Array, empty |
| 5 | Apply to each (filtered files) | Get file content → Parse JSON (review-queue schema) → Append to array: `{ Received, SourceFile, BOLNumber, Carrier, FailedRules, Folder }` |
| 6 | SharePoint: Get items | BOL Headers, Filter `Created ge '@{addDays(utcNow(),-1)}'` (imports in the last 24 hours, for the summary line) |
| 7 | Create HTML table | From `Rows` |
| 8 | Condition | `length(variables('Rows'))` > 0 → Send an email (V2): subject `BOL review: @{length(variables('Rows'))} pending, @{length(body('Get_items')?['value'])} imported in 24 h`; body: the HTML table plus the path `C:\BOL\Review\Pending`. Else: no email (or a one-line "nothing pending" email, if you prefer a daily confirmation that the flow is running). |

---

## 10. Testing against sample bills of lading

### 10.1 Generate the samples

```bash
pip install -r tools/requirements.txt
python generator/generate_bols.py --out samples --count 36 --seed 42 --base-date 2026-12-15
```

This produces 60 synthetic bills of lading with 165 line items:

| Folder | Content | Path tested |
|---|---|---|
| `digital/` | 36 text PDFs, 6 per layout | Extract text from PDF |
| `scanned/` | 12 image-only PDFs (one clean and one poor per layout) | Rasterise + OCR |
| `photos/` | 6 photos (4 JPG, 2 HEIC) with perspective, rotation and shadow | HEIC conversion, photo preprocessing, OCR |
| `multi/batch_3_bols.pdf` | 3 BOLs in one PDF | Splitting |
| `multi/one_bol_two_pages.pdf` | 1 BOL, 9 lines over 2 pages | Continuation (must **not** split) |
| `multi/scanned_batch_2_bols.pdf` | 2 scanned BOLs in one PDF | Splitting with OCR |
| `answer_key_headers.csv`, `answer_key_lines.csv` | Expected values | Scoring |

The six layouts: a generic VICS form (carrier `LKCQ`, deliberately absent from the Carriers sheet to exercise the generic fallback), and one layout per configured carrier: `HPFQ` (stacked blocks), `CPLQ` (label beside the block, description last), `GRCQ` (side-by-side origin/destination, the hardest case), `SBXQ` (PRO printed as Freight Bill No.) and `TWMQ` (checkbox terms, 2-digit year).

Add your own material too:
- **Handwriting:** print 5 samples, hand-write the PRO number, pieces and weight on them, then scan them.
- **Real phone capture:** photograph 5 printed samples with the OneDrive Scan mode and 5 with the plain camera, and compare.
- **Blank carrier VICS forms** filled with fake data (private testing only; keep them out of the public repository).

Add each new file's expected values to the answer-key CSVs, so it is scored like the rest.

### 10.2 Score patterns quickly with the reference extractor

`tools/reference_extractor.py` mirrors the flow's logic in Python and reads the same workbook. Use it to test a pattern change in seconds before touching the flow.

```bash
python tools/reference_extractor.py --samples samples --out out --run-date 2026-12-17
```

It writes `out/bol_headers.csv`, `out/bol_lines.csv`, `out/review_log.csv`, `out/debug_text/` and `out/score.json`, and prints:

| Measure | Meaning |
|---|---|
| FieldAcc% | Share of scored values (18 header fields plus 7 per line) that match the answer key exactly |
| FullyCorrect | Documents with every value correct |
| Flagged | Documents sent to review |
| **SilentErrors** | Documents with at least one wrong value that **passed** validation. **This must be 0.** |

Then run the .NET parity check, which needs PowerShell 7 (`pwsh`):

```bash
python tools/check_parity.py --texts out/debug_text
```

### 10.3 Results on the starter configuration, and the OCR engine comparison

Reference extractor, starter workbook v1.0.0, Tesseract 5.3 command line with `--psm 6`, no preprocessing for scans, `-lat` preprocessing for photos:

| Input | Documents | Field accuracy | Fully correct | Flagged | Silent errors |
|---|---|---|---|---|---|
| Digital PDFs | 36 | 100.0% | 36 | 0 | 0 |
| Multi-BOL digital + continuation | 4 | 100.0% | 4 | 0 | 0 |
| Scans (clean and poor) | 12 | 65.9% | 5 | 7 | 0 |
| Scanned multi-BOL | 2 | 83.1% | 0 | 2 | 0 |
| Phone photos | 6 | 90.3% | 4 | 2 | 0 |
| **All** | **60** | **91.9%** | **49** | **11** | **0** |

**Every one of the 49 documents that passed validation was fully correct.** All errors were caught and sent to review.

What tuning showed (each row is a measured change on the OCR subset):

| Change | Effect |
|---|---|
| Tesseract psm 3 (default) → psm 6 | Table rows stay on one line; OCR subset 46.7% → 52.3% |
| General preprocessing (`-normalize -sharpen`, median filter) on scans | **Worse** (52% → 18 to 28%): it amplifies scanner specks, which psm 6 then reads as text |
| OcrCleanup rules (junk tokens, attached symbols, trailing periods, ticked-box variants) and tolerant table headings | OCR subset 52% → 64% |
| `-colorspace Gray -resize 200% -lat 60x60-8% -deskew 40%` on photos only | Photos 52% → 87%: local adaptive thresholding removes shadow and uneven light |
| `PartyLineStopRegex` | Scans 60% → 66%: removes right-hand column text merged into address lines |
| V-28 hazmat consistency | Turned the one silent error found in photos into a flagged document |

**Run the engine comparison on your PC.** Windows OCR and PAD's built-in Tesseract cannot be measured outside Windows, and real scans differ from synthetic ones.

1. Put the `scanned`, `photos` and `multi` sample folders into the Inbox.
2. Run the flow four times, changing only **Settings** between runs:

   | Run | OcrEngine | PreprocessScanArgs | PreprocessPhotoArgs |
   |---|---|---|---|
   | A | TESSERACT_CLI | NONE | (starter value) |
   | B | PAD_TESSERACT | NONE | (starter value) |
   | C | PAD_WINDOWS | NONE | (starter value) |
   | D | the best of A to C | the starter photo value | (starter value) |

3. Before each run, delete `Logs\processed_history.csv`, or the duplicate rule V-03 fails every repeated BOL.
4. Score each run's output against the answer key:

   ```bash
   python tools/reference_extractor.py --score-only --samples samples --out C:\BOL\Output
   ```

   (`--score-only` compares existing CSVs without extracting; see 10.4.)
5. Choose the engine with **zero silent errors** first and the highest field accuracy second. Record the choice and the numbers in the Changelog.

Also test `Extract text from PDF` with **Optimize for structured data** on and off on the digital set. Keep the setting that gives 100%.

### 10.4 Testing the flow itself

The reference extractor proves the patterns; the flow must be tested on its own. Use the sample set and score the flow's CSVs with `--score-only`.

| Test | Expected |
|---|---|
| All 36 digital PDFs | 36 passed, field accuracy 100% |
| `multi/batch_3_bols.pdf` | 3 header rows, DocIndex 1 to 3, 3 separate PDFs in the handoff folder |
| `multi/one_bol_two_pages.pdf` | 1 header row, 9 line rows |
| The same digital PDF twice | Second copy fails V-03 (duplicate) |
| A `.docx` in the Inbox | Moved to `Error`, error_log row |
| A corrupted PDF (rename a `.txt` to `.pdf`) | Moved to `Error`; the run continues with the next file |
| A file the reviewer corrected | Imported with ManualCorrection = Yes; review-queue JSON removed |
| `Settings.AIFallbackEnabled` = FALSE | No `ai_usage` file created |
| Excel workbook left open while running | Run succeeds (the flow reads a copy) |
| OneDrive paused while running | JSON files queue locally; the cloud flow imports them after sync resumes |
| Cloud flow with the same JSON dropped twice | One header item, lines not duplicated |

### 10.5 Acceptance against the 95% target

The 95% target needs a precise definition, because the overall figure depends on the input mix:

- **Data that reaches SharePoint** (passed automatically, or after review) must be at least 95% field-accurate. On the sample set it is 100%, because validation stops every incorrect document.
- **Automatic extraction** (before review) reaches 100% on digital PDFs and 91.9% overall. Scans pull the figure down; a poor-quality scan alone is about 66%.

Report both numbers in the portfolio. The second number tells a reviewer how much manual work the tool saves; the first tells them how far its output can be trusted.

---

## 11. Maintenance, retention and change control

**Pattern changes** (owner: project owner):

1. Reproduce: find the failing documents in `review_log` (filter by `CarrierProfile` and `RuleID`).
2. Read the document's text in `Debug\<RunID>\`.
3. Edit the workbook in a copy. Add a new pattern with a **higher** priority number, rather than editing a working one, unless the old one is wrong.
4. Score the copy with the reference extractor on the full sample set and the failing documents. Accept only if FieldAcc% does not fall for any input type and SilentErrors stays 0.
5. Run `check_parity.py`.
6. Bump `PatternVersion` (patch for a new pattern, minor for a new carrier, major for a change to the handoff contract), add a Changelog row, replace `Config\bol_patterns.xlsx`, and commit. Regenerate `docs/PATTERNS.md` with `tools/render_patterns_md.py`.
7. Re-process the failed documents by moving their source files from `Review\Pending` back to the Inbox.

**Weekly (5 minutes):** read the run log for errors; check that `BOL-Handoff\failed` is empty; check the review backlog.

**Monthly:** look at `review_log` by carrier and field. Any carrier/field pair failing more than about 5% of that carrier's documents deserves a pattern fix.

**Retention:** the Purge subflow deletes local processed files, rejected review items, debug text, error files and monthly logs older than `RetentionDays` (90). `processed_history.csv` and SharePoint are kept. To apply automatic retention in SharePoint, use Microsoft Purview retention labels, which need a licence that Business Basic may not include. Document whatever you choose.

---

## 12. Optional AI fallback: Azure AI Document Intelligence

Used only for documents that fail validation, and only when `AIFallbackEnabled` = `TRUE`.

### 12.1 Costs and limits (check the current pricing page)

- F0 (free) tier: 500 pages a month at the time of writing.
- F0 analyses only the **first two pages** of each request (`AIMaxPagesPerDoc` = 2), so continuation pages beyond page 2 are not read.
- There is no prebuilt bill of lading model, so this uses a **custom extraction model**.
- `Invoke-DocIntelFallback.ps1` refuses to call the service once `AIMonthlyPageCap` (450) pages have been used in the month, so the free tier is never exceeded.

### 12.2 Set up

1. Azure portal → **Create a resource** → *Document Intelligence* → Pricing tier **Free F0**. Note the endpoint and one key.
2. In Document Intelligence Studio, create a **custom extraction model** project. Connect a Blob storage container (a few MB; storage costs pennies).
3. Upload about 5 labelled samples per layout (30 in total) from `samples/digital` and `samples/scanned`.
4. Label fields using exactly these names: `BOLNumber, PRONumber, ShipDate, ShipperName, ShipperAddress, ShipperCityStateZip, ConsigneeName, ConsigneeAddress, ConsigneeCityStateZip, CarrierName, SCAC, FreightTerms, PONumbers, RefNumbers, TotalPieces, TotalWeight`, and a table field `LineItems` with columns `Pieces, PackageType, Description, Weight, FreightClass, NMFC, Hazmat`.
5. Train (choose the **neural** build mode, which handles varying layouts), and set the model ID to `bol-extractor-v1`.
6. On the PC, store the key encrypted for your Windows user (it is never in the workbook, flow or repository):

   ```powershell
   powershell -ExecutionPolicy Bypass -File C:\BOL\scripts\Save-DocIntelKey.ps1
   ```

7. Settings: `AIEndpoint`, `AIModelId`, `AIApiVersion` (check the current GA version), `AIFallbackEnabled` = `TRUE`.

### 12.3 AIFallback subflow

| # | Action | Key settings |
|---|---|---|
| 1 | Run PowerShell script | `& 'C:\BOL\scripts\Invoke-DocIntelFallback.ps1' -File '<per-document file>' -Endpoint '%Settings['AIEndpoint']%' -ModelId '%Settings['AIModelId']%' -ApiVersion '%Settings['AIApiVersion']%' -MonthlyPageCap %Settings['AIMonthlyPageCap']% -MaxPages %Settings['AIMaxPagesPerDoc']% -UsageDir '%Root%\Logs'` → `%AiOut%` |
| 2 | Convert JSON to custom object | `%AiOut%` → `%Ai%` |
| 3 | If | `%Ai['status']% <> 'OK'` → log the reason in the run log and return (the document goes to review unchanged) |
| 4 | For each failed field | If the AI field has `confidence` ≥ 0.80, replace the value **only for fields that are empty or failed a rule**. Values that passed validation are never overwritten. Apply the same post-processing (date parse, CSZ split, CodeMap). |
| 5 | If line rules failed and `%Ai['lines']%` has rows | Replace `%Lines%` with the AI lines when every line's confidence is ≥ 0.80 |
| 6 | Run subflow | **Validate** again. Set `ExtractionMethod` to `<original>+AI_DOCINTEL`. If it now passes, it goes to WriteOutputs with the warning `AI fallback used`; otherwise to review, with both the regex and the AI values recorded in `extracted.json`. |

AI results go through the same validation as regex results. A confident but wrong AI value is caught by the same cross-checks.

---

## 13. Known limitations

| Area | Limitation | Mitigation |
|---|---|---|
| **Line-item tables** | Rows are matched as text, not by column position. A row whose description contains something that looks like the next column (e.g. a number followed by a valid class value) can split in the wrong place. Wrapped descriptions (two lines in one cell) are not supported: the second line is lost or breaks the row. | The sum checks V-25 and V-26 flag almost every such case. For a carrier with wrapped descriptions, write a carrier pattern that allows one extra line, or use the AI fallback. |
| **Side-by-side blocks** | When OCR reads two columns as one line (`Summit Ridge Corp Northgate Paper Co Inc`), the two names cannot be separated by regex. All GRCQ scans fail on this in testing. | They are flagged, not silent. The proper fix is **zonal OCR**: `Extract text with OCR` can read a sub-region of an image, so a `Zones` sheet (carrier, field, X1, Y1, X2, Y2 as page fractions) would read each block separately. Not built; a good next step. |
| **Free-text fields** | Names and addresses cannot be validated, so an OCR letter swap (`Bivd` for `Blvd`) passes. | Targeted OcrCleanup rules for repeated errors; the review queue for low-quality inputs; an address verification API (paid) if needed. |
| **Handwriting** | Tesseract and Windows OCR read handwriting poorly. Handwritten PRO numbers, pieces and weights usually fail. | Expect these documents in review. Document Intelligence custom neural models read handwriting much better: this is the strongest reason to enable the AI fallback. |
| **Poor scans** | Low resolution (below 200 DPI), skew above about 5°, faded toner, stamps or signatures across text. Poor synthetic scans scored about 50 to 70% field accuracy. | Scan at 300 DPI in greyscale. Use a scanner app for photos. Validation catches what OCR misses. |
| **Photos** | Shadows, curved paper, glare, perspective. | OneDrive Scan or iOS Scan Documents (auto crop and flatten), plus the `-lat` photo preprocessing. |
| **Checkboxes** | A ticked box OCR'd as `[%]`, `(X)` or `|X]` is normalised. A box ticked with a check mark (✓) or a circled option is not recognised. | V-17 flags missing terms. Add OcrCleanup rules for the marks your carriers use. |
| **Text order in digital PDFs** | Different PDF producers emit text in different orders, and PAD may order text differently from the Python tools. | Write patterns against PAD's own debug text (section 5.5). Every layout has alternative patterns for stacked and interleaved orders. |
| **Splitting** | A misread BOL number on a continuation page starts a false new document. | The false "document" fails validation (no shipper, no totals) and goes to review. |
| **Dates** | US month/day order is assumed. `03/04/2026` is always March 4. | Change `DateFormats` for other regions. V-07 catches implausible dates. |
| **Volume** | One attended PC, about 10 to 30 seconds per OCR page. Not built for more than a few hundred pages a day. | Unattended RPA (premium licence) or a cloud architecture (section 14). |
| **PAD action names** | Action options change between PAD releases. | Section 6 names the key setting of each action; search the actions pane if a name differs. |
| **Reference extractor** | Uses pypdf and Tesseract on Linux or Windows, not PAD's PDF text engine or Windows OCR. | It proves patterns and logic; the flow test (10.4) proves the flow. |

---

## 14. Portfolio upgrade path

Each step can be built and shown on its own. None is needed for the core tool.

### 14.1 Step 1: Dataverse tables instead of SharePoint lists (Power Apps Developer Plan, free)

1. Sign up for the Power Apps Developer Plan with your work account. It creates a developer environment with Dataverse.
2. Create a **solution** `BOLExtraction` (publisher prefix e.g. `bol`). Build everything below inside it, so it can be exported and shown.
3. Tables:

| Table | Key columns | Notes |
|---|---|---|
| `bol_billoflading` | BOL Number (primary name, **alternate key**), PRO, Ship Date (date only), shipper and consignee columns, Carrier (lookup), Freight Terms (choice), Totals, Status (choice: Passed, Needs Review, Corrected, Rejected), ExtractionMethod, PatternVersion | One row per BOL, **including** failed ones, so review moves into the app |
| `bol_lineitem` | Line No, Pieces, Package Type (choice), Description, Weight (whole number), Freight Class (choice), NMFC, Hazmat (yes/no), BOL (lookup, cascade delete) | |
| `bol_carrier` | Code, Name, SCAC, Active | Replaces the Carriers sheet |
| `bol_validationissue` | BOL (lookup), Rule ID, Field, Severity, Message, Extracted Value, Resolved (yes/no) | Replaces the review log |
| `bol_sourcedocument` | File column on `bol_billoflading` (or a SharePoint library link) | |

4. Turn on **auditing** for the environment and the tables: this gives a field-level change history for free.
5. Change cloud flow 1 to write to Dataverse (an *upsert* on the alternate key replaces the get-then-create-or-update logic). Within a developer environment the Dataverse connector is usable; in production it is premium.

### 14.2 Step 2: canvas review app

Screens:

1. **Queue**: gallery of `bol_billoflading` where Status = Needs Review, sorted by age, with a count by carrier.
2. **Review**: left, the source document (PDF viewer control bound to the file column, or an image control). Right, an edit form with failed fields highlighted (`If(CountRows(Filter(Issues, Field = "ShipperZip")) > 0, Color.MistyRose, Color.White)`). Below, an editable line-item gallery with the sum checks recalculated live (`Sum(LineItems, WeightLbs)` against `TotalWeightLbs`).
3. **Approve** button: runs a Power Fx validation mirroring the critical rules (required fields, ZIP format, sums, hazmat consistency), then sets Status = Corrected and Resolved = true on the issues. **Reject** sets Status = Rejected with a reason.
4. **Dashboard**: pass rate by carrier and week, top failing rules, average time in review.

With this, failed documents also go to Dataverse (Status = Needs Review), the local review folder is no longer needed, and the daily digest links to the app.

### 14.3 Step 3: cloud-side processing

Replace the attended PC with a cloud flow that reacts to a new file in a SharePoint library and calls Document Intelligence directly (HTTP connector: **premium**), or an Azure Function that runs the same regex logic (the reference extractor is a starting point). This removes the PC dependency but adds licensing or Azure cost. Present it as the "what I would do at scale" slide, with the cost comparison, rather than building it.

### 14.4 What to show in the portfolio

- The README architecture diagram and the design-decision record.
- A 3-minute video: drop files in the Inbox, run, show SharePoint filling, show one document going to review, correct it, re-run.
- The test table from 10.3, especially **0 silent errors**, and the tuning history: it shows measurement-driven engineering.
- The pattern workbook and the Changelog.

---

## 15. Troubleshooting

| Symptom | Likely cause | Fix |
|---|---|---|
| Every digital PDF goes to OCR | `MinTextCharsPerPage` too high, or the PDF is image-only | Read `Debug` text length; lower the threshold to about 100 |
| `Parse text` returns nothing for a pattern that works in a regex tester | The tester used `\r\n` text or a different flavour | Test against the `Debug` text file in a .NET tester (e.g. regexstorm.net) or with `check_parity.py` |
| A field takes text from the next line | `\s` used where `[ ]` was needed | Replace `\s*` after labels with `[ ]?` |
| `magick` errors on PDFs | Ghostscript missing | Install Ghostscript; reopen PAD |
| `magick` errors on HEIC | ImageMagick build without HEIC | Check `magick -list format`; set the phone to *Most Compatible* in the meantime |
| PowerShell action errors "running scripts is disabled" | Execution policy | Section 3.3 |
| Cloud flow does not start | Trigger condition or folder wrong; file created in a subfolder | Check the trigger's run history; the JSON must be directly in `/BOL-Handoff/ready` |
| Cloud flow: "Unable to process template language expressions… json" | Byte-order mark at the start of the JSON | The `replace(... '%EF%BB%BF' ...)` step in 9.2, or choose *UTF-8 without BOM* if your PAD version offers it |
| Duplicate SharePoint items | Concurrency not 1, or unique values not enforced | 9.1 and 9.2 step 1 |
| Every repeated test fails V-03 | `processed_history.csv` from earlier runs | Delete it between test runs (never in production) |
| A carrier's documents detected as GENERIC | `DetectRegex` misses OCR'd names | Add a `SCAC\W{0,3}CODE` alternative; check the Debug text |
