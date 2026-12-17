# Bill of Lading OCR Extraction (Power Platform, low cost)

Extracts header and line-item data from domestic trucking bills of lading (VICS and straight BOLs): digital PDFs, scans and phone photos. Validates the data and loads it into SharePoint. Built with Power Automate for desktop and standard connectors only: **no premium licence, no AI Builder, no per-page fees** (an optional capped AI fallback uses the free Azure tier).

```mermaid
flowchart LR
    A[PDF / scan / photo] --> B[Power Automate desktop flow<br/>PDF text or OCR + regex patterns from Excel]
    B -->|validated| C[OneDrive handoff] --> D[Cloud flow] --> E[(SharePoint lists)]
    B -->|failed validation| F[Review queue + daily email digest]
```

## Results on the synthetic test set

60 bills of lading, 6 layouts, 165 line items. Scored field by field against an answer key with the included reference extractor:

| Input | Field accuracy | Sent to review | Wrong values that passed validation |
|---|---|---|---|
| Digital PDFs (40) | 100% | 0 | 0 |
| Scans (14) | 68% | 9 | 0 |
| Phone photos (6) | 90% | 2 | 0 |
| **All (60)** | **91.9%** | **11** | **0** |

All 49 documents that passed validation automatically were 100% correct. Every error was caught by validation, mainly by cross-checks of line sums against printed totals and of hazmat flags against UN numbers.

## Repository

| Path | What it is |
|---|---|
| [`docs/HANDOFF.md`](docs/HANDOFF.md) | **Start here to build it**: build order, checks per phase, values that must match between components |
| [`docs/BUILD-GUIDE.md`](docs/BUILD-GUIDE.md) | **Step-by-step build guide**: every flow action, the workbook, validation, review, SharePoint, testing, limitations, upgrade path |
| [`docs/DESIGN-DECISIONS.md`](docs/DESIGN-DECISIONS.md) | Design record by category: component (C4), data, module, logic, naming |
| [`docs/PATTERNS.md`](docs/PATTERNS.md) | Every starter pattern and rule, generated from the workbook |
| `patterns/bol_patterns.xlsx` | The pattern workbook the flow reads at run time |
| `powershell/` | Line-item extraction and the Azure AI Document Intelligence fallback client |
| `generator/generate_bols.py` | Synthetic BOL generator (digital, scanned, photo, HEIC, multi-BOL) with answer key |
| `tools/reference_extractor.py` | Python mirror of the flow, for testing patterns and scoring output |
| `tools/check_parity.py` | Proves every regex behaves identically in .NET (Power Automate) and Python |
| `tools/build_pattern_workbook.py`, `tools/pattern_definitions.py` | Rebuild the workbook from reviewable source |
| `samples/` | Generated sample set and answer key |

## Quick start (testing tools)

```bash
pip install -r tools/requirements.txt          # also install Tesseract and ImageMagick
python generator/generate_bols.py --base-date 2026-12-15
python tools/reference_extractor.py --run-date 2026-12-17
```

To build the tool itself, start with [`docs/HANDOFF.md`](docs/HANDOFF.md); it sequences [`docs/BUILD-GUIDE.md`](docs/BUILD-GUIDE.md).

## Data notice

All sample documents are synthetic. Carrier names, SCAC codes, companies, addresses (other than real US city/ZIP pairs) and numbers are invented. Any resemblance to a real carrier's name or SCAC is accidental. The samples are not real shipping documents.

## Licence

MIT. See [`LICENSE`](LICENSE).
