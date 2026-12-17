# Handoff: build and connect the BOL Extractor

This is the build order. Work through the phases in sequence and do not start a phase until the previous one meets its **Done when** check. Each phase points to the section of [`BUILD-GUIDE.md`](BUILD-GUIDE.md) that has the detail; this document adds the order, the connections and the checks.

---

## 0. Current state

| Part | State |
|---|---|
| Pattern workbook `patterns/bol_patterns.xlsx` | **Built and tested.** Ready to use. |
| `powershell/ExtractLineItems.ps1` | **Built and tested** in PowerShell 7 on Linux. Not yet run on Windows PowerShell 5.1. |
| `powershell/Invoke-DocIntelFallback.ps1`, `Save-DocIntelKey.ps1` | **Written, not run.** They parse without errors but have never called Azure. |
| Sample set and answer key (`samples/`) | **Built.** 60 BOLs, 165 line items. |
| `tools/reference_extractor.py`, `check_parity.py` | **Built and tested.** Used for every accuracy figure in the README. |
| Desktop flow (17 subflows) | **Not built.** You build it: BUILD-GUIDE section 6. |
| SharePoint site, 2 lists, 1 library | **Not built.** BUILD-GUIDE 9.1. |
| Cloud flow: Import to SharePoint | **Not built.** BUILD-GUIDE 9.2. |
| Cloud flow: Daily review digest | **Not built.** BUILD-GUIDE 9.3 and section 3 below. |
| Azure Document Intelligence resource and custom model | **Not built.** BUILD-GUIDE 12. |

**Not verified:** the action names and option labels in BUILD-GUIDE section 6 were written without access to Power Automate for desktop. Microsoft renames options between releases, so if a label differs, search the actions pane for the key word. The logic does not change.

---

## 1. Connection points: values that must match

Most integration failures come from one of these values differing between two components. Fill in the **Your value** column before you start, and use exactly these values everywhere.

| # | Item | Default | Must match in | Your value |
|---|---|---|---|---|
| 1 | Local root folder | `C:\BOL` | Desktop flow `Init` step 4 (the only hard-coded path) | |
| 2 | Scripts folder | `C:\BOL\scripts` | `ExtractLines` and `AIFallback` PowerShell actions | |
| 3 | Workbook path | `C:\BOL\Config\bol_patterns.xlsx` | `LoadConfig` step 1 | |
| 4 | OneDrive handoff root | `%OneDrive%\BOL-Handoff` | Workbook Settings `HandoffFolder` | |
| 5 | Handoff subfolders | `ready`, `imported`, `failed`, `review-queue` | Desktop flow `WriteOutputs` and `SendToReview`; cloud flow 1 trigger and move actions; cloud flow 2 *List files* | |
| 6 | OneDrive path as cloud flows see it | `/BOL-Handoff/...` | Cloud flow 1 and 2 (relative to the OneDrive root, no `C:\`) | |
| 7 | SharePoint site | `https://<tenant>.sharepoint.com/sites/BOL` | Cloud flow 1 (all SharePoint actions and the `SourceDocument` link), cloud flow 2 | |
| 8 | List names | `BOL Headers`, `BOL Line Items` | Cloud flows 1 and 2 | |
| 9 | Library name | `BOL Source Documents` | Cloud flow 1 *Create file* | |
| 10 | Handoff JSON schema | `schemaVersion` `1.0`, BUILD-GUIDE 8.3 | Desktop flow `WriteOutputs` ↔ cloud flow 1 *Parse JSON* | |
| 11 | Review-queue JSON schema | Section 3 below | Desktop flow `SendToReview` ↔ cloud flow 2 *Parse JSON* | |
| 12 | Digest recipient | your work email | Cloud flow 2 *Send an email (V2)* | |
| 13 | Tesseract path | `C:\Program Files\Tesseract-OCR\tesseract.exe` | Workbook Settings `TesseractExe` | |
| 14 | ImageMagick path | `C:\Program Files\ImageMagick-7.x.x-Q16-HDRI\magick.exe` | Workbook Settings `MagickExe` | |
| 15 | Document Intelligence endpoint and model ID | `https://<resource>.cognitiveservices.azure.com`, `bol-extractor-v1` | Workbook Settings `AIEndpoint`, `AIModelId` | |
| 16 | Document Intelligence key | stored at `%LOCALAPPDATA%\BOL\docintel.key.xml` | Written by `Save-DocIntelKey.ps1`, read by `Invoke-DocIntelFallback.ps1`. Never in the workbook, flow or repository. | (do not write it here) |
| 17 | Model field names | BUILD-GUIDE 12.2 step 4 | Document Intelligence Studio labels ↔ `AIFallback` mapping | |

---

## 2. Build phases

### Phase 1: Accounts (about 1 hour)

1. Confirm you can sign in to `https://www.office.com` with a **work or school** account on your own tenant, and that SharePoint and OneDrive open.
2. Install Power Automate for desktop and sign in with the same account (BUILD-GUIDE 3.2 step 1).
3. Install the OneDrive sync client, sign in, and run `echo %OneDrive%` in a command prompt.
4. In OneDrive (web or Explorer), create `BOL-Handoff` with the subfolders `ready`, `imported`, `failed` and `review-queue`.

**Done when:** a file you drop into `%OneDrive%\BOL-Handoff\ready` on the PC appears in OneDrive on the web within a minute.

### Phase 2: PC software (about 1 hour)

Install Excel, Tesseract (UB Mannheim build), ImageMagick 7 (tick *Add to system path*), Ghostscript 64-bit, and Python 3.11 or later (BUILD-GUIDE 3.2). Set the PowerShell execution policy (BUILD-GUIDE 3.3).

**Done when** all of these work in a **new** command prompt:

```bat
tesseract --version
magick -version
magick -list format | findstr /i "HEIC PDF"
python --version
```

`HEIC` and `PDF` must both be listed. If `PDF` fails, Ghostscript is missing or not on the path.

### Phase 3: Files and configuration (about 30 minutes)

1. Clone or download this repository to the PC.
2. Create `C:\BOL\Config`, `C:\BOL\scripts` and `C:\BOL\TestSamples`. Copy into them the workbook, the three `.ps1` files and the `samples` folder (BUILD-GUIDE 3.4).
3. Run `Get-ChildItem C:\BOL\scripts\*.ps1 | Unblock-File` in PowerShell.
4. Open the workbook, **Settings** sheet, and set `TesseractExe`, `MagickExe` and `HandoffFolder` (connection points 4, 13, 14).

**Done when** the reference extractor runs on the PC and reproduces the published scores:

```bat
cd <repository folder>
pip install -r tools\requirements.txt
python tools\reference_extractor.py --samples samples --out out --run-date 2026-12-17
```

Expected: digital 100%, overall about 92%, **SilentErrors 0**. Small OCR differences on Windows are normal; a large drop points to a Tesseract version or language-data problem. This step proves the workbook and tools on your PC before any flow exists.

### Phase 4: Desktop flow, built in testable slices (2 to 4 days)

Build the subflows in this order and test after each slice. Use only `C:\BOL\TestSamples\digital` in the Inbox until slice 4d.

| Slice | Build (BUILD-GUIDE section) | Done when |
|---|---|---|
| 4a | `Main` skeleton, `Init`, `LoadConfig` (6.1 to 6.3) | A run creates the folders, and a `Display message` after `LoadConfig` shows `%Patterns.RowsCount%` = 37 and `%Settings['PatternVersion']%` = 1.0.0 |
| 4b | `GetPages`, PDF branch only, with the Debug text write (6.5) | `C:\BOL\Debug\<RunID>\` has one text file per page. **Compare one with `out\debug_text\` from phase 3.** If PAD orders text differently, this is where you find out. |
| 4c | `DetectCarrier`, `FindField`, `ExtractHeader`, `ParseParty` (6.8 to 6.10), plus a minimal `WriteOutputs` that writes only `bol_headers.csv` (6.13 steps 1 to 2) | `python tools\reference_extractor.py --score-only --samples C:\BOL\TestSamples --out C:\BOL\Output` shows header fields at 100% for digital. Line fields show as misses until 4d. |
| 4d | `ExtractLines` (6.11) and `bol_lines.csv` | Score-only on digital: **100%, 36 fully correct** |
| 4e | `Validate` (6.12, 7.1) | Re-running the same files fails every one on V-03 (duplicate). Delete `Logs\processed_history.csv` and re-run: all pass. |
| 4f | `SendToReview` (7.2) | Process the same digital PDF in two runs (without deleting `processed_history.csv`): the second copy goes to `Review\Pending\<ReviewID>\` with `extracted.json` and `corrections.csv`, and a JSON appears in `BOL-Handoff\review-queue` |
| 4g | OCR branch: `OcrImage`, scanned-page path, image and HEIC cases (6.5, 6.6) | Score-only on `scanned`, `photos` and `multi`: SilentErrors 0; accuracy near the phase 3 figures |
| 4h | `SplitDocuments` and per-document PDF extraction (6.7) | `batch_3_bols.pdf` gives 3 rows; `one_bol_two_pages.pdf` gives 1 row with 9 lines |
| 4i | Full `WriteOutputs`: handoff JSON and source copy (6.13 steps 4 to 8) | `BOL-Handoff\ready` holds one source file and one JSON per passed document, and the JSON matches BUILD-GUIDE 8.3 |
| 4j | `ProcessCorrections` (7.2) | Fill the `Corrected` column for a pending review item, move its folder to `Review\Corrected`, run: it is output with `ManualCorrection` = Yes and its review-queue JSON is deleted |
| 4k | `Purge`, `WriteRunLog`, per-file error handling (6.1 step 8, 6.4) | A `.docx` and a renamed `.txt` in the Inbox go to `Error` while the other files still process |

**Save a copy of the flow after each slice.** In the flow designer, select all actions in each subflow (Ctrl+A, Ctrl+C) and paste them into a text file under `flows/desktop/` in the repository. This gives you version history and lets you restore a slice.

### Phase 5: SharePoint (about 1 hour)

Build the site, both lists, the library, unique keys, the lookup with cascade delete, and versioning (BUILD-GUIDE 9.1).

**Done when:** you can add a header item by hand, add a line item that looks it up, and deleting the header deletes the line item. Then delete both.

### Phase 6: Cloud flow 1, Import to SharePoint (half a day)

Build BUILD-GUIDE 9.2. For *Parse JSON*, paste the example from BUILD-GUIDE 8.3 into **Generate from sample**.

Test in this order:

1. Copy **one** JSON and its source file from a phase 4i run into `BOL-Handoff\ready`. Check that the header, its lines and the library file appear, the `SourceDocument` link opens the file, and both files move to `imported`.
2. Copy the same pair in again. Check that you still have one header item and the lines are not duplicated.
3. Copy a JSON whose source file is missing. After the wait loop gives up, the JSON should be in `failed` and you should receive an email.

**Done when** all three behave as described.

### Phase 7: End to end (1 hour)

Empty `BOL-Handoff\ready`, `Output` and `Logs\processed_history.csv`. Put all 60 samples in the Inbox and run the desktop flow.

**Done when:**
- The number of passed documents in the run message equals the number of items in **BOL Headers**.
- **BOL Line Items** holds exactly the rows in `bol_lines.csv`.
- `failed` is empty.
- Score-only on `C:\BOL\Output` shows SilentErrors 0.

### Phase 8: Cloud flow 2, Daily review digest (2 hours)

Build BUILD-GUIDE 9.3, using the review-queue schema in section 3 below for *Parse JSON*.

**Done when:** running the flow manually (Test → Manually) sends one email listing every item in `BOL-Handoff\review-queue`, and sends nothing (or your chosen "nothing pending" message) when the folder is empty.

### Phase 9: Settle the OCR engine (half a day)

Run the four-run comparison in BUILD-GUIDE 10.3, and also test **Optimize for structured data** on and off for digital PDFs. Record the winner and its scores in the workbook's Changelog, set `OcrEngine` and the preprocessing settings, and bump `PatternVersion` to 1.0.1.

**Done when:** the chosen configuration has SilentErrors 0 and the Changelog row is committed.

### Phase 10: AI fallback (1 day, optional)

Build BUILD-GUIDE 12.

1. Test the script on its own first, in PowerShell, before wiring it into the flow:

   ```powershell
   & C:\BOL\scripts\Invoke-DocIntelFallback.ps1 -File C:\BOL\TestSamples\scanned\GRCQ_003_clean.pdf `
     -Endpoint '<endpoint>' -ModelId 'bol-extractor-v1' -MonthlyPageCap 450 -MaxPages 2 -UsageDir C:\BOL\Logs
   ```

   Expected: one line of JSON with `"status":"OK"` and filled `fields`. Any error appears in `reason`. These scripts have **never been run against Azure**, so expect to fix something here: the most likely spots are the response field names (`valueString`, `valueArray`, `valueObject`) if the API version differs.

2. Set `AIMonthlyPageCap` to 2 temporarily and run the script twice. The second run should return `SKIPPED`.
3. Wire in the `AIFallback` subflow and set `AIFallbackEnabled` = `TRUE`.

**Done when:** the GRCQ scans, which always fail regex extraction, pass with `ExtractionMethod` ending `+AI_DOCINTEL`, or go to review with both value sets recorded in `extracted.json`.

### Phase 11: Portfolio finish (half a day)

1. Put your name in `LICENSE`.
2. Export the cloud flows (*Export → Package (.zip)*), or put them in a solution, and commit them under `flows/cloud/`. Before committing, remove or replace your tenant URL and email address.
3. Commit the desktop flow text from phase 4 under `flows/desktop/`.
4. Record the 3-minute demo described in BUILD-GUIDE 14.4, and add screenshots of a SharePoint list, a digest email and a review folder to `docs/images/`.
5. Update the README results table with your measured on-PC numbers, and state which OCR engine won.

---

## 3. Review-queue JSON (the digest's input)

BUILD-GUIDE 7.2 describes this file without an example. Use this exact shape: `SendToReview` writes it, and cloud flow 2's *Parse JSON* reads it (generate its schema from this sample).

File: `BOL-Handoff\review-queue\<ReviewID>.json`

```json
{
  "schemaVersion": "1.0",
  "ReviewID": "20261217-093012_GRCQ_003_clean_1",
  "Received": "2026-12-17T09:30:41",
  "SourceFile": "GRCQ_003_clean.pdf",
  "DocIndex": "1",
  "BOLNumber": "6292423",
  "CarrierProfile": "GRCQ",
  "FailedRules": [
    { "RuleID": "V-08", "Field": "SHIPPER_NAME", "Message": "Shipper name not found" },
    { "RuleID": "V-25", "Field": "TOTAL_PIECES", "Message": "Sum of line pieces differs from printed total (lines 13 vs printed 31)" }
  ],
  "FailedRulesText": "V-08 Shipper name not found; V-25 Sum of line pieces differs from printed total (lines 13 vs printed 31)",
  "Folder": "C:\\BOL\\Review\\Pending\\20261217-093012_GRCQ_003_clean_1"
}
```

`FailedRules` keeps the structured detail; `FailedRulesText` is the same information as one string (`RuleID Message`, joined with `; `), built in `SendToReview` with a `Join text` action. The digest's *Append to array* step uses `FailedRulesText` directly, so the cloud flow needs no array handling.

---

## 4. Where things are likely to go wrong

| Where | Risk | Early check |
|---|---|---|
| Slice 4b | PAD's PDF text order differs from pypdf's, so some patterns miss | Compare Debug text with `out\debug_text`. Fix by adding patterns (BUILD-GUIDE 5.5), never by editing the text. |
| Custom-object assignment (`Set variable %Rec['BOLNumber']%`) | Syntax varies by PAD version | Test in 4c with one field before writing them all |
| PowerShell action | Windows PowerShell 5.1 differs from PowerShell 7 in CSV encoding (`Export-Csv -Encoding UTF8` writes a BOM) | `Read from CSV file` handles the BOM. If the first column name reads `ï»¿PatternID`, set the encoding to UTF-8 in that action. |
| Handoff JSON | BOM breaks `json()` in the cloud flow | The `replace(... '%EF%BB%BF' ...)` step in 9.2 |
| OneDrive sync | The JSON arrives before the source file | The Do until loop in 9.2 step 6 |
| Date window V-07 | Samples are dated November and December 2026; after about December 2027 they fail as too old | Regenerate with `--base-date <today>` and rerun phase 3 before testing |
| Azure response shape | The script has never seen a live response | Phase 10 step 1, on its own, before wiring |

---

## 5. Getting help

If a phase's **Done when** check fails and the cause is not obvious, bring:

- the phase and slice number;
- the run's `Debug\<RunID>\` text for one failing document;
- the score-only output, or `review_log` rows for that document;
- for flow errors, the action name and the exact error text (from `Get last error` or the cloud flow's run history).

With those, a pattern, mapping or flow problem can usually be pinned down from text alone, without access to your tenant.
