# Design Decisions

This record follows the five categories of design decisions: **component, data, module, logic and naming**. For each category it gives the artifacts the decisions produce and how they are represented. The representation chosen for each is the lightest one that still carries the information, and every diagram is Mermaid so it renders on GitHub without extra tooling.

| Category | Resulting artifacts in this project | Representation used here | Why this representation |
|---|---|---|---|
| Component | Desktop flow, cloud flows, pattern workbook, PowerShell scripts, OCR tools, SharePoint, Azure service | C4 context and container diagrams | The audience is reviewers and employers. C4 shows responsibilities and boundaries at a glance; full UML component notation would add ceremony without information. |
| Data | SharePoint lists and library, CSV outputs, handoff JSON, workbook tables, logs | Data flow diagram, schemas, data contract | The riskiest part of the design is the hand-offs between components, so the contracts get the most detail. |
| Module | Subflows and scripts | Module table with inputs, outputs and dependencies | Subflows and scripts are not classes, so UML class diagrams don't fit. A design structure matrix is overkill for 17 modules; the dependency column gives the same information. |
| Logic | Per-document processing, field matching, splitting, validation and review | Control flow diagrams for the non-obvious paths; prose for the rest | Diagram only where the order of decisions matters. |
| Naming | Files, folders, subflows, variables, pattern IDs, columns | Conventions table | The table this record follows marks naming as "not applicable" for representation. A short conventions table is still worth having here, because the pattern workbook is maintained by hand and inconsistent IDs break traceability. |

Each decision below is listed as **Decision / Alternatives considered / Reason / Consequence**.

---

## 1. Component decisions

### 1.1 Context (C4 level 1)

```mermaid
flowchart TB
    U([Reviewer / operator<br/>project owner])
    S[(Paper or PDF bills of lading<br/>from carriers and shippers)]
    SYS[[BOL Extraction Tool]]
    M365[(Microsoft 365:<br/>OneDrive, SharePoint, Outlook)]
    AZ[(Azure AI Document Intelligence<br/>optional, F0)]
    S -->|scans, photos, PDFs| SYS
    U -->|starts runs, reviews failures,<br/>maintains patterns| SYS
    SYS -->|validated records| M365
    M365 -->|daily digest| U
    SYS -.->|failed documents only| AZ
```

### 1.2 Containers (C4 level 2)

```mermaid
flowchart LR
    subgraph PC[Windows PC, attended]
        DF[Desktop flow<br/>Power Automate for desktop]
        WB[(Pattern workbook<br/>Excel)]
        PS[PowerShell scripts<br/>line items, AI client]
        OCR[Tesseract CLI / Windows OCR]
        IM[ImageMagick + Ghostscript]
        FS[(Local folders<br/>Inbox, Review, Output, Logs)]
        OD[OneDrive sync client]
    end
    subgraph Cloud[Microsoft 365]
        CF1[Cloud flow:<br/>Import to SharePoint]
        CF2[Cloud flow:<br/>Daily review digest]
        SP[(SharePoint lists<br/>and library)]
        MAIL[Outlook]
    end
    DI[Azure AI Document Intelligence]
    WB --> DF
    DF --> PS & OCR & IM
    DF <--> FS
    DF --> OD
    OD -->|ready/*.json| CF1 --> SP
    OD -->|review-queue/*.json| CF2 --> MAIL
    PS -.-> DI
```

### 1.3 Decisions

**C-1 Attended desktop flow as the extraction engine.**
*Alternatives:* AI Builder document processing; Azure Function; unattended RPA.
*Reason:* the volume (under 50 pages a day) fits an attended run on one PC. A manually started desktop flow costs nothing extra, and label-based layouts suit regex.
*Consequence:* depends on one PC being on and someone starting the run; throughput is limited (section 13 of the guide).

**C-2 Hand-off through a OneDrive-synced folder, not a direct cloud trigger.**
*Alternatives:* start the desktop flow from a cloud flow (needs Premium); write to SharePoint from the desktop flow by browser automation or HTTP calls.
*Reason:* keeps the whole design on standard connectors, so it needs no premium licence. Files are a simple, inspectable interface, and the sync client handles retries and offline periods.
*Consequence:* sync latency (seconds to minutes) and ordering are not guaranteed. The cloud flow waits for the source file (Do until) and is idempotent (upsert by BOL number).

**C-3 Patterns in an Excel workbook, read on every run.**
*Alternatives:* patterns inside the flow; a SharePoint list; JSON files.
*Reason:* pattern changes are frequent and need no flow edit, Excel is familiar to a non-developer maintainer, and the same file is read by the Python reference extractor for testing.
*Consequence:* no built-in change history, so the Changelog sheet, the PatternVersion setting and git provide it. The flow reads a copy so the workbook can stay open.

**C-4 Line items parsed in PowerShell, not with PAD actions.**
*Alternatives:* PAD `Parse text` per column; `Extract tables from PDF`.
*Reason:* a table row needs seven values from one match; PAD's `Parse text` returns whole matches only. PowerShell uses the same .NET regex engine, so the patterns are identical. `Extract tables from PDF` does not work on OCR text.
*Consequence:* one script dependency and an execution-policy setting.

**C-5 Tesseract command line as the default OCR, chosen by measurement.**
*Alternatives:* PAD's built-in Tesseract; Windows OCR.
*Reason:* `--psm 6` keeps table rows intact (measured in guide 10.3). The engine is a setting, so the final choice is made by the on-PC comparison.
*Consequence:* one more install. Windows OCR is never measured outside Windows; the guide requires running that comparison on the PC.

**C-6 Paid AI only as a capped fallback.**
*Alternatives:* AI for every document; no AI.
*Reason:* regex costs nothing per page on stable layouts. AI is reserved for what regex cannot do (handwriting, unknown layouts), and the cap keeps it within the free tier.
*Consequence:* two extraction paths to keep consistent. Both go through the same validation.

---

## 2. Data decisions

### 2.1 Data flow

```mermaid
flowchart LR
    IN[/Source file/] --> P1[Text or OCR<br/>per page]
    P1 --> T[/Normalised page text<br/>Debug/]
    T --> P2[Split, detect carrier,<br/>extract]
    WB[(Workbook)] --> P2
    P2 --> R[/Record + lines<br/>in memory/]
    R --> P3{Validate}
    P3 -->|pass| O1[/bol_headers.csv<br/>bol_lines.csv/]
    P3 -->|pass| O2[/ready/*.json<br/>+ source copy/]
    P3 -->|fail| O3[/Review/Pending/ID/<br/>extracted.json, corrections.csv/]
    P3 -->|fail| O4[/review-queue/*.json/]
    P3 --> L[/review_log, run_log,<br/>processed_history/]
    O2 --> SP[(SharePoint)]
    O3 -->|corrected| P3
```

### 2.2 Decisions

**D-1 One header record and one line record per line item.** This is the shape required by the brief (a BOL CSV and a line-items CSV). SharePoint mirrors it with two lists joined by a lookup with cascade delete.

**D-2 Natural key = BOL number.**
*Alternative:* a surrogate key (file name plus index).
*Reason:* users search by BOL number, and it is the duplicate check (V-03).
*Consequence:* two shippers could, in theory, use the same BOL number. Accepted for this scope; a composite key with the shipper ZIP would be the fix.

**D-3 All handoff values are strings; types are set at the destination.** This avoids locale problems (decimal separators, date formats) between PAD's JSON writer and the cloud flow. Dates are always ISO `yyyy-MM-dd`.

**D-4 ZIP, NMFC and freight class stored as text.** They keep leading zeros (`08837`, `026440`) and exact decimal classes (`77.5`).

**D-5 Failed documents stay local; only validated data reaches SharePoint.**
*Alternative:* write everything with a status column.
*Reason:* the owner chose to keep the system of record clean.
*Consequence:* the review queue lives on one PC, mirrored to OneDrive only as small summary JSON files for the digest. The Dataverse upgrade (guide 14.2) reverses this decision deliberately, once a review app exists.

**D-6 Audit trail.** Every output row carries `PatternIDs`, `LinePatternID`, `PatternVersion`, `ExtractionMethod`, `RunID`, `ManualCorrection` and `ReviewedBy`. Original extractions and corrections are both kept. SharePoint versioning records later edits.

**D-7 Handoff contract versioned** (`schemaVersion`). A breaking change bumps the version and the cloud flow branches on it.

**D-8 Retention:** 90 days locally, purged by the flow. `processed_history.csv` and SharePoint are kept, because the duplicate check needs the full history.

---

## 3. Module decisions

| Module (subflow or script) | Input | Output | Depends on |
|---|---|---|---|
| Main | Inbox files | Run summary | all below |
| Init | – | RunID, folders | – |
| LoadConfig | Workbook | Settings, tables, line_patterns.csv | Excel |
| Purge | Settings | – | – |
| ProcessCorrections | Review\Corrected | Outputs | Validate, WriteOutputs |
| GetPages | File | Page texts and methods | OcrImage, ImageMagick |
| OcrImage | Image | Clean OCR text | Tesseract or PAD OCR, ImageMagick, OcrCleanup table |
| SplitDocuments | Pages | Documents | DetectCarrier, FindField |
| DetectCarrier | Text | Profile | Carriers table |
| FindField | Field, profile, text | Value(s), pattern IDs | Patterns table |
| ExtractHeader | Document, profile | Record | FindField, ParseParty, CodeMap |
| ParseParty | Block | Name, address, city, state, ZIP | Settings |
| ExtractLines | Document, profile | Lines | `ExtractLineItems.ps1`, CodeMap |
| Validate | Record, lines | Issues, status | ValidationRules, processed_history |
| AIFallback | Document, record, issues | Updated record and lines | `Invoke-DocIntelFallback.ps1`, Validate |
| WriteOutputs | Record, lines | CSV rows, handoff JSON | – |
| SendToReview | Record, lines, issues | Review folder, review-queue JSON, log rows | – |
| WriteRunLog | Counters | run_log row | – |

**M-1 One subflow per responsibility, one direction of dependency.** Nothing below `Main` calls `Main`. Only `ProcessCorrections` and `AIFallback` call back into `Validate`, which keeps one validation path for regex, AI and manual corrections.

**M-2 The reference extractor mirrors the modules one to one** (functions `file_pages`, `split_documents`, `detect_carrier`, `find_field`, `extract_header`, `parse_party`, `extract_lines`, `validate`). A behaviour change is therefore made in both places, and `check_parity.py` keeps the regex layer identical.

**M-3 Configuration over code.** Every carrier-specific or threshold value is a workbook row. The flow contains no carrier names.

---

## 4. Logic decisions

### 4.1 Per-document path

```mermaid
flowchart TD
    A[Page] --> B{PDF text length<br/>>= MinTextCharsPerPage?}
    B -->|yes| C[Normalise]
    B -->|no| D[Rasterise 300 DPI] --> E[Preprocess<br/>scan or photo args] --> F[OCR] --> G[Normalise + OcrCleanup]
    C --> H{BOL number differs<br/>from current document?}
    G --> H
    H -->|yes, or first page| I[New document]
    H -->|no or none found| J[Append to current document]
    I --> K[Detect carrier]
    J --> K
    K --> L[Fields: carrier patterns, then GENERIC,<br/>first match wins / multi: all matches]
    L --> M[Line items: carrier table pattern, then GENERIC]
    M --> N{Any FAIL rule?}
    N -->|no| O[Outputs + handoff]
    N -->|yes| P{AI fallback on and<br/>under monthly cap?}
    P -->|yes| Q[AI fills empty or failed fields<br/>with confidence >= 0.80] --> R{Re-validate:<br/>any FAIL?}
    P -->|no| S[Review]
    R -->|no| O
    R -->|yes| S
```

### 4.2 Decisions

**L-1 Scanned-or-digital is decided per page,** so mixed PDFs (a digital BOL with a scanned signed page) work.

**L-2 Carrier patterns first, generic second; first match wins for single fields.** This is predictable and explainable: the output names the pattern used. *Alternative:* run all patterns and vote. Rejected: harder to reason about, and it gives no better results on label-based layouts.

**L-3 Whitespace collapsed before matching line items.** The same row pattern then works whether the text extractor emits one row per line or one cell per line (both were observed).

**L-4 Validation prefers independent cross-checks over format checks.** Printed totals compared with the sum of the lines, and UN numbers compared with the hazmat flag, catch errors that a format check passes. Measured result: 0 silent errors on the sample set.

**L-5 AI never overwrites a value that passed validation,** and AI output goes through the same rules.

**L-6 Split rule: a new BOL number means a new document.** *Alternative:* separator sheets. Rejected: it adds manual work at scanning time. The failure mode (a misread number on a continuation page) produces a document that fails validation, never a silent error.

---

## 5. Naming conventions

| Item | Convention | Example |
|---|---|---|
| Subflows | Verb + noun, PascalCase | `ExtractHeader`, `SendToReview` |
| Flow variables | PascalCase nouns; booleans start with Is or Has | `%RunID%`, `%PageText%`, `%IsScanned%` |
| Workbook fields | UPPER_SNAKE | `BOL_NUMBER`, `SHIPPER_BLOCK` |
| Output and SharePoint columns | PascalCase, units in the name | `TotalWeightLbs`, `ShipDate` |
| Pattern IDs | `<CARRIER or G>-<FIELD ABBR>-<NN>`, never reused | `G-BOL-01`, `TWMQ-PRO-01`, `HPFQ-LI-01` |
| Validation rule IDs | `V-<NN>`, never reused; retire a rule with `Active` = N | `V-28` |
| Carrier codes | The SCAC | `HPFQ` |
| Run ID | `yyyyMMdd-HHmmss` | `20261217-093012` |
| Review ID | `<RunID>_<FileStem>_<DocIndex>` | `20261217-093012_scan042_2` |
| Handoff files | `<BOLNumber>_<RunID>_<DocIndex>.json` | `SO-539898_20261217-093012_1.json` |
| Monthly logs | `<name>_<yyyyMM>.csv` | `review_log_202612.csv` |
| Versions | Semantic: patch = new pattern, minor = new carrier, major = contract change | `1.0.0` |
| Cloud flows | `BOL – <purpose>` | `BOL – Import to SharePoint` |

---

## 6. Open trade-offs

These were not obvious enough to decide alone. Each is recorded with the current choice and what would change it.

| Trade-off | Current choice | Revisit when |
|---|---|---|
| Keep failed documents out of SharePoint, or store them with a status | Out (owner's choice, D-5) | The canvas review app is built (guide 14.2) |
| Zonal OCR for side-by-side layouts | Not built; such documents go to review | A real carrier with that layout supplies more than about 10% of volume |
| BOL number alone as the unique key | Yes | Two shippers' BOL numbers collide |
| Headline accuracy measure | Two numbers: data reaching SharePoint, and automatic extraction (guide 10.5) | The 95% target is redefined |
