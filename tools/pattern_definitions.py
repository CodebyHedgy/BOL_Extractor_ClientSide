"""Source of truth for the starter pattern workbook (patterns/bol_patterns.xlsx).

Edit the workbook directly once the flow is live; this module exists so the
starter content is reviewable in version control and rebuildable with
build_pattern_workbook.py.

Regex dialect: .NET (Power Automate for desktop). Patterns avoid features
that differ between .NET and the Python `regex` module used by the
reference extractor, so both engines give the same results:
  * header-field patterns use look-behind/look-ahead so the WHOLE match is
    the value (the "Parse text" action returns the whole match, not groups);
  * line-item patterns use named groups (?<name>...), read by PowerShell;
  * text is normalised before matching: \r removed, runs of spaces/tabs
    collapsed to one space, lines trimmed, blank lines removed.
"""

# --------------------------------------------------------------------------
# Settings sheet: Key | Value | Notes
# --------------------------------------------------------------------------
SETTINGS = [
    ("RootFolder", r"C:\BOL", "Local working root. Sub-folders are created by the flow."),
    ("HandoffFolder", r"%OneDrive%\BOL-Handoff", "OneDrive-synced folder that the cloud flow watches. Use your OneDrive for Business path."),
    ("MinTextCharsPerPage", "200", "Fewer extracted characters than this on a PDF page means the page is treated as scanned and sent to OCR."),
    ("OcrEngine", "TESSERACT_CLI", "TESSERACT_CLI | PAD_TESSERACT | PAD_WINDOWS. Pick the winner of the engine comparison test (guide section 10.3)."),
    ("TesseractExe", r"C:\Program Files\Tesseract-OCR\tesseract.exe", "Only for TESSERACT_CLI."),
    ("TesseractArgs", "-l eng --psm 6", "psm 6 keeps table rows on one line. Compare with --psm 4 on your own samples."),
    ("MagickExe", r"C:\Program Files\ImageMagick-7.1.1-Q16-HDRI\magick.exe", "Adjust to the installed version folder."),
    ("PreprocessScanArgs", "NONE", "ImageMagick arguments for scanned PDF pages before OCR. NONE = no preprocessing (best on the sample set: see guide 10.3)."),
    ("PreprocessPhotoArgs", "-colorspace Gray -resize 200% -lat 60x60-8% -deskew 40%", "ImageMagick arguments for photos (JPG/PNG/HEIC) before OCR. NONE = no preprocessing."),
    ("RasterDpi", "300", "DPI when converting scanned PDF pages to images with ImageMagick + Ghostscript."),
    ("MaxPagesPerFile", "50", "Safety stop for the page loop."),
    ("PartyLineStopRegex", r"(?i)\s+(?:CARRIER\s+NAME|Trailer\s+number|Seal\s+number|SCAC\s*[:#]?\s*[A-Z]{2,4}\b|Pro\s*(?:number|#)?\s*[:#]|Bill\s+of\s+Lading\s+Number|Freight\s+Charge\s+Terms|Tracking\s*/)\b?.*$",
     "Applied to each shipper/consignee line: cuts text that OCR pulled in from the right-hand column. Add labels from new layouts here."),
    ("DateFormats", "MM/dd/yyyy;M/d/yyyy;MM/dd/yy;M/d/yy;yyyy-MM-dd;dd-MMM-yyyy;MMM d, yyyy;MMMM d, yyyy", "Tried in order. US domestic BOLs: month before day."),
    ("ShipDatePastDays", "365", "Ship date older than this many days before the run date fails validation."),
    ("ShipDateFutureDays", "30", "Ship date further in the future than this fails validation."),
    ("WeightTolerancePct", "1", "Allowed gap between the sum of line weights and the printed total weight."),
    ("RetentionDays", "90", "Local processed files, review files and logs older than this are deleted by the purge subflow."),
    ("AIFallbackEnabled", "FALSE", "TRUE sends documents that fail validation to Azure AI Document Intelligence (section 12)."),
    ("AIEndpoint", "https://<your-resource>.cognitiveservices.azure.com", "Document Intelligence resource endpoint."),
    ("AIModelId", "bol-extractor-v1", "Custom extraction model id."),
    ("AIApiVersion", "2024-11-30", "Document Intelligence REST API version. Check the current GA version before use."),
    ("AIMonthlyPageCap", "450", "Stop calling the service after this many pages in a calendar month (free tier allows 500)."),
    ("AIMaxPagesPerDoc", "2", "Free tier analyses only the first 2 pages of a request."),
    ("PatternVersion", "1.0.0", "Bump on every pattern change; written to every output row."),
]

# --------------------------------------------------------------------------
# Carriers sheet: CarrierCode | CarrierName | SCAC | DetectRegex | Priority | Active | Notes
# Fictional carriers. LKCQ (Lakeshore Cartage) is deliberately NOT listed:
# its documents exercise the GENERIC fallback.
# --------------------------------------------------------------------------
CARRIERS = [
    ("HPFQ", "Harbor & Pine Freight", "HPFQ", r"(?i)\bHARBOR\s*&\s*PINE\b|\bSCAC\W{0,3}HPFQ\b", 10, "Y", "Labels: Shipper's BOL No., Pro #, Pickup Date"),
    ("CPLQ", "Copperleaf Logistics", "CPLQ", r"(?i)\bCOPPERLEAF\b|\bSCAC\W{0,3}CPLQ\b", 20, "Y", "Labels: B/L #, PRO Number, Ship From / Deliver To"),
    ("GRCQ", "Granite Ridge Carriers", "GRCQ", r"(?i)\bGRANITE\s+RIDGE\b|\bSCAC\W{0,3}GRCQ\b", 30, "Y", "Side-by-side ORIGIN / DESTINATION blocks"),
    ("SBXQ", "Sunbelt Express Freight", "SBXQ", r"(?i)\bSUNBELT\s+EXPRESS\b|\bSCAC\W{0,3}SBXQ\b", 40, "Y", "PRO printed as Freight Bill No."),
    ("TWMQ", "Tidewater Motor Freight", "TWMQ", r"(?i)\bTIDEWATER\s+MOTOR\b|\bSCAC\W{0,3}TWMQ\b", 50, "Y", "Checkbox terms PPD/COL/3RD, 2-digit year"),
]

# --------------------------------------------------------------------------
# Patterns sheet:
# PatternID | Active | CarrierCode | Field | Priority | MultiMatch | Regex | PostProcess | Notes
# Single-value fields: the first pattern (carrier first, then GENERIC, each
# in Priority order) that returns a match wins.
# MultiMatch fields: every active pattern for the carrier and GENERIC runs
# and all matches are kept, de-duplicated, in order of appearance.
# --------------------------------------------------------------------------
W = r"(?:\d{1,3}(?:,\d{3})+|\d{1,6})"  # weight with or without thousands separators

PARTY_LABELS_FROM = r"SHIP\s+FROM|SHIPPER(?:\s+NAME\s*&\s*ADDRESS)?|FROM|ORIGIN"
PARTY_LABELS_TO = r"SHIP\s+TO|CONSIGNEE(?:\s+NAME\s*&\s*ADDRESS)?|TO|DESTINATION|DELIVER\s+TO"

PATTERNS = [
    # ---- BOL number ------------------------------------------------------
    ("G-BOL-01", "GENERIC", "BOL_NUMBER", 10, "N",
     r"(?i)(?<=\b(?:Bill\s+of\s+Lading|B\s*/\s*L|BOL)[ ]?(?:Number|No\.?|Num\.?|#)?[ ]?[:#.]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,24}\b",
     "UPPER", "Label then value on the same line: 'Bill of Lading Number: 123', 'B/L #: X', 'BOL: X'."),
    ("G-BOL-02", "GENERIC", "BOL_NUMBER", 20, "N",
     r"(?i)(?<=\b(?:Bill\s+of\s+Lading|BOL)[ ]?(?:Number|No\.?|#)[ ]?[:#]?\n)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,24}\b",
     "UPPER", "Value on the line below the label."),
    # ---- PRO number ------------------------------------------------------
    ("G-PRO-01", "GENERIC", "PRO_NUMBER", 10, "N",
     r"(?i)(?<=\b(?:PRO\b|Freight\s+Bill)[ ]?(?:Number|No\.?|Num\.?|#)?[ ]?[:#.]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{5,20}\b",
     "UPPER", "'Pro number:', 'PRO #:', 'Tracking / PRO:', 'Freight Bill No.'"),
    # ---- Ship date ---------------------------------------------------------
    ("G-DATE-01", "GENERIC", "SHIP_DATE", 10, "N",
     r"(?i)(?<=\b(?:Ship(?:ment)?\s+Date|Date\s+Shipped|Pick\s?up\s+Date|Tendered|Date)[ ]?[:.]?[ ]?)(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}-\d{2}-\d{2}|\d{1,2}-[A-Z]{3}-\d{4}|[A-Z]{3,9}\.?\s\d{1,2},\s?\d{4})",
     "DATE", "Numeric US, ISO, 01-Dec-2026 and 'Dec 1, 2026' forms."),
    # ---- Shipper block (3 lines -> name / address / city-state-zip) -------
    ("G-SHB-01", "GENERIC", "SHIPPER_BLOCK", 10, "N",
     r"(?i)(?<=\bSHIP\s+FROM\b(?:(?!\bSHIP\s+TO\b)[\s\S]){0,400}?)Name:[^\n]*\n(?:[^\n]*\n){0,3}?Address:[^\n]*\n(?:[^\n]*\n){0,3}?City/State/Zip:[^\n]*",
     "PARTY", "VICS form with Name:/Address:/City/State/Zip: sub-labels; tolerates other lines interleaved."),
    ("G-SHB-02", "GENERIC", "SHIPPER_BLOCK", 20, "N",
     rf"(?im)(?<=^(?:{PARTY_LABELS_FROM})[ ]?:?\n)(?!(?:DESTINATION|CONSIGNEE|SHIP\s+TO)\b)[^\n]+\n[^\n]+\n[^\n]+",
     "PARTY", "Block label on its own line, then name, address, city/state/zip."),
    ("G-SHB-03", "GENERIC", "SHIPPER_BLOCK", 30, "N",
     r"(?im)(?<=^(?:Ship\s+From|Shipper|From)[ ]?:[ ])[^\n]+\n[^\n]+\n[^\n]+",
     "PARTY", "Block label and first line on the same line."),
    # ---- Consignee block --------------------------------------------------
    ("G-CNB-01", "GENERIC", "CONSIGNEE_BLOCK", 10, "N",
     r"(?i)(?<=\bSHIP\s+TO\b(?:(?!\bTHIRD\s+PARTY\b)[\s\S]){0,400}?)Name:[^\n]*\n(?:[^\n]*\n){0,3}?Address:[^\n]*\n(?:[^\n]*\n){0,3}?City/State/Zip:[^\n]*",
     "PARTY", "VICS form sub-labels under SHIP TO."),
    ("G-CNB-02", "GENERIC", "CONSIGNEE_BLOCK", 20, "N",
     rf"(?im)(?<=^(?:{PARTY_LABELS_TO})[ ]?:?\n)[^\n]+\n[^\n]+\n[^\n]+",
     "PARTY", "Block label on its own line."),
    ("G-CNB-03", "GENERIC", "CONSIGNEE_BLOCK", 30, "N",
     r"(?im)(?<=^(?:Ship\s+To|Consignee|Deliver\s+To|To)[ ]?:[ ])[^\n]+\n[^\n]+\n[^\n]+",
     "PARTY", "Block label and first line on the same line."),
    # ---- Carrier name and SCAC --------------------------------------------
    ("G-CAR-01", "GENERIC", "CARRIER_NAME", 10, "N",
     r"(?im)(?<=\bCarrier(?:\s+Name)?[ ]?:[ ]?)[^\n]+?(?=\sSCAC\b|$)",
     "TRIM", "'CARRIER NAME: X' or 'Carrier: X SCAC ABCD'. If nothing matches, the carrier profile name is used."),
    ("G-SCAC-01", "GENERIC", "SCAC", 10, "N",
     r"(?i)(?<=\bSCAC[ ]?[:#]?[ ]?)[A-Z]{2,4}\b",
     "UPPER", "'SCAC: ABCD' or 'SCAC ABCD'."),
    # ---- Freight terms ----------------------------------------------------
    ("G-TRM-01", "GENERIC", "FREIGHT_TERMS", 10, "N",
     r"(?i)(?<=[\[(|][ ]?X[ ]?[\])|][ .]?)(?:Prepaid|Collect|3rd\s+Party|Third\s+Party)",
     "MAP:TERMS", "Ticked box before the option: '[X] Prepaid'."),
    ("G-TRM-02", "GENERIC", "FREIGHT_TERMS", 20, "N",
     r"(?i)\b(?:PPD|COL|3RD|Prepaid|Collect)(?=[ ]?[\[(|][ ]?X[ ]?[\])|])",
     "MAP:TERMS", "Ticked box after the option: 'PPD [X]'."),
    ("G-TRM-03", "GENERIC", "FREIGHT_TERMS", 30, "N",
     r"(?i)(?<=\b(?:Freight\s+(?:Charge\s+)?Terms|Terms|Payment|Charges)[ ]?:[ ]?)(?:Prepaid|Collect|(?:Bill\s+To\s+)?(?:3rd|Third)\s+Party|PPD|COL)",
     "MAP:TERMS", "Label then word: 'Terms: PREPAID', 'Charges: Bill To Third Party'."),
    # ---- PO and reference numbers (multi) -----------------------------------
    ("G-PO-01", "GENERIC", "PO_NUMBERS", 10, "Y",
     r"(?i)(?<=\b(?:P\.?\s?O\.?|Purchase\s+Order(?:\(s\))?|Cust(?:omer)?\s+PO)[ ]?(?:Number|No\.?|#)?[ ]?[:#]?[ ]?)\d{6,12}\b",
     "TRIM", "'PO 450...', 'PO #:', 'Customer PO:', 'P.O. Number:', 'Cust PO'."),
    ("G-PO-02", "GENERIC", "PO_NUMBERS", 20, "Y",
     r"(?i)(?<=\bPurchase\s+Order(?:\(s\))?[ ]?:[^\n]*,[ ]?)\d{6,12}\b",
     "TRIM", "Second and later numbers in a comma-separated list."),
    ("G-REF-01", "GENERIC", "REF_NUMBERS", 10, "Y",
     r"(?i)(?<=\b(?:Shipper\s+Ref(?:erence)?|BOL\s+Ref|Ref(?:erence)?|Load\s?(?:#|No\.?))[ ]?[:#]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,20}\b",
     "UPPER", "'Shipper Reference:', 'Ref:', 'BOL Ref', 'Load #:'."),
    # ---- Totals (cross-checks) -------------------------------------------
    ("G-TPC-01", "GENERIC", "TOTAL_PIECES", 10, "N",
     r"(?i)(?<=\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals|Total\s+Handling\s+Units|TOTAL)[ ]?:?[ ]?)\d{1,4}(?![\d,.])",
     "INT", "First number after a total label."),
    ("G-TWT-01", "GENERIC", "TOTAL_WEIGHT", 10, "N",
     rf"(?i)(?<=\bTotal\s+Weight[ ]?:?[ ]?){W}(?![\d,])",
     "INT", "'TOTAL WEIGHT: 1,234'."),
    ("G-TWT-02", "GENERIC", "TOTAL_WEIGHT", 20, "N",
     rf"(?i)(?<=\bGRAND\s+TOTAL[ ]\d{{1,4}}[ ]){W}(?![\d,])",
     "INT", "VICS 'GRAND TOTAL <pieces> <weight>'."),
    ("G-TWT-03", "GENERIC", "TOTAL_WEIGHT", 30, "N",
     rf"(?i)(?<=\b(?:Totals:[ ]?\d{{1,4}}[ ]?HU[ ]?/|TOTAL[ ]\d{{1,4}}[ ]UNITS)[ ]?){W}(?![\d,])",
     "INT", "'Totals: 31 HU / 22,218 lb' and 'TOTAL 12 UNITS 4,812 LBS'."),

    # ---- Carrier-specific overrides ------------------------------------------
    ("HPFQ-BOL-01", "HPFQ", "BOL_NUMBER", 10, "N",
     r"(?i)(?<=\bShipper'?s\s+BOL\s+No\.?[ ]?:?[ ]?)[A-Z0-9][A-Z0-9-]{3,20}\b", "UPPER", ""),
    ("HPFQ-DATE-01", "HPFQ", "SHIP_DATE", 10, "N",
     r"(?i)(?<=\bPickup\s+Date[ ]?:?[ ]?)\d{1,2}/\d{1,2}/\d{2,4}", "DATE", ""),
    ("CPLQ-BOL-01", "CPLQ", "BOL_NUMBER", 10, "N",
     r"(?i)(?<=\bB\s*/\s*L\s*#?[ ]?:?[ ]?)BOL-\d{4}-\d{4,6}\b", "UPPER", "Format BOL-YYYY-NNNNN."),
    ("CPLQ-SHB-01", "CPLQ", "SHIPPER_BLOCK", 10, "N",
     r"(?im)(?<=^Ship\s+From[ ]?:[ \n]?)[^\n]+\n[^\n]+\n[^\n]+", "PARTY", "Label and first line on the same row or on separate rows."),
    ("CPLQ-CNB-01", "CPLQ", "CONSIGNEE_BLOCK", 10, "N",
     r"(?im)(?<=^Deliver\s+To[ ]?:[ \n]?)[^\n]+\n[^\n]+\n[^\n]+", "PARTY", ""),
    ("GRCQ-SHB-01", "GRCQ", "SHIPPER_BLOCK", 10, "N",
     r"(?im)(?<=^ORIGIN\nDESTINATION\n)(?:[^\n]+\n){5}[^\n]+", "PARTY:1,3,5",
     "Text extractors that read side-by-side blocks row by row interleave the two parties: take lines 1, 3, 5."),
    ("GRCQ-CNB-01", "GRCQ", "CONSIGNEE_BLOCK", 10, "N",
     r"(?im)(?<=^ORIGIN\nDESTINATION\n)(?:[^\n]+\n){5}[^\n]+", "PARTY:2,4,6",
     "Interleaved: take lines 2, 4, 6."),
    ("GRCQ-SHB-02", "GRCQ", "SHIPPER_BLOCK", 20, "N",
     r"(?im)(?<=^ORIGIN\n)(?!DESTINATION)[^\n]+\n[^\n]+\n[^\n]+", "PARTY", "Extractors that read each block in turn."),
    ("GRCQ-CNB-02", "GRCQ", "CONSIGNEE_BLOCK", 20, "N",
     r"(?im)(?<=^DESTINATION\n)(?!(?:[^\n]+\n){2}(?:Payment|Purchase))[^\n]+\n[^\n]+\n[^\n]+", "PARTY", ""),
    ("GRCQ-PRO-01", "GRCQ", "PRO_NUMBER", 10, "N",
     r"(?i)(?<=\bTracking\s*/\s*PRO[ ]?:?[ ]?)\d{6,15}\b", "UPPER", ""),
    ("SBXQ-PRO-01", "SBXQ", "PRO_NUMBER", 10, "N",
     r"(?i)(?<=\bFreight\s+Bill\s+No\.?[ ]?:?[ ]?)\d{8,15}\b", "UPPER", "PRO is printed as Freight Bill No."),
    ("SBXQ-BOL-01", "SBXQ", "BOL_NUMBER", 10, "N",
     r"(?i)(?<=\bBOL[ ]?:[ ]?)SB\d{6,10}\b", "UPPER", ""),
    ("TWMQ-BOL-01", "TWMQ", "BOL_NUMBER", 10, "N",
     r"(?i)(?<=\bBill\s+of\s+Lading\s+No\.?[ ]?:?[ ]?)\d{4,8}-\d{1,3}\b", "UPPER", ""),
    ("TWMQ-PRO-01", "TWMQ", "PRO_NUMBER", 10, "N",
     r"(?i)(?<=\bPRO[ ]?:[ ]?)\d{3}-\d{7}\b", "UPPER", "NNN-NNNNNNN"),
    ("TWMQ-DATE-01", "TWMQ", "SHIP_DATE", 10, "N",
     r"(?i)(?<=\bTendered[ ]?:?[ ]?)\d{1,2}/\d{1,2}/\d{2}\b", "DATE", "Two-digit year."),
]

# --------------------------------------------------------------------------
# LineItemPatterns sheet:
# PatternID | Active | CarrierCode | Priority | SectionStartRegex | SectionEndRegex | RowRegex | Notes
# The section between start and end is taken from each page, all whitespace
# is collapsed to single spaces, then RowRegex is applied repeatedly.
# Named groups: pcs, type, wt, hm, desc, nmfc, cls (line is ignored).
# --------------------------------------------------------------------------
PCS = r"(?<pcs>\d{1,3})"
TYPE = r"(?<type>[A-Z]{2,8})"
WT = rf"(?<wt>{W})"
CLS = r"(?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50)"
NMFC = r"(?<nmfc>\d{5,6}(?:-\d{1,2})?)"
DESC = r"(?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?)"
HMX = r"(?:(?<hm>X) )?"
S = r"[\W_]*\s*"  # header word separator tolerant of OCR punctuation ("Class.", "NMFCitem", "_H.M.")
END_DEFAULT = r"(?i)\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals:|Total\s+Handling|TOTAL\s+\d)|SYNTHETIC\s+SAMPLE|SHIPPER\s+SIGNATURE|Carrier:"

LINE_PATTERNS = [
    ("G-LI-01", "GENERIC", 10,
     rf"(?i)QTY{S}TYPE{S}WEIGHT{S}H\W?M\W*X?{S}COMMODITY{S}DESCRIPTION{S}NMFC{S}CLASS",
     END_DEFAULT,
     rf"(?i){PCS} {TYPE} {WT} {HMX}{DESC} {NMFC} {CLS}\b",
     "VICS carrier information table: QTY TYPE WEIGHT HM DESCRIPTION NMFC CLASS."),
    ("G-LI-02", "GENERIC", 20,
     rf"(?i)(?:PCS|Pieces|Qty|No{S}of{S}Units){S}(?:PKG|Package|Unit|Kind{S}of{S}Package){S}(?:DESCRIPTION|Commodity|Description{S}of{S}Articles){S}H\W?M{S}WEIGHT{S}(?:LBS{S})?(?:CLASS|Rate{S}Class){S}NMFC",
     END_DEFAULT,
     rf"(?i){PCS} {TYPE} {DESC} {HMX}{WT} {CLS} {NMFC}\b",
     "Generic: PCS PKG DESCRIPTION HM WEIGHT CLASS NMFC."),
    ("HPFQ-LI-01", "HPFQ", 10,
     rf"(?i)PCS{S}PKG{S}DESCRIPTION{S}HM{S}WEIGHT{S}(?:LBS{S})?CLASS{S}NMFC",
     END_DEFAULT,
     rf"(?i){PCS} {TYPE} {DESC} {HMX}{WT} {CLS} {NMFC}\b", ""),
    ("CPLQ-LI-01", "CPLQ", 10,
     rf"(?i)HU{S}TYPE{S}WT{S}CLASS{S}NMFC{S}HAZ{S}DESCRIPTION",
     END_DEFAULT,
     rf"(?i){PCS} {TYPE} {WT} {CLS} {NMFC} (?<hm>YES|NO) {DESC}(?= \d{{1,3}} [A-Z]{{2,8}} \d|$)",
     "Description is the last column: it runs until the next row starts."),
    ("GRCQ-LI-01", "GRCQ", 10,
     rf"(?i)Line{S}Pieces{S}Package{S}Weight{S}Class{S}NMFC{S}HazMat{S}Description",
     END_DEFAULT,
     rf"(?i)(?<line>\d{{1,3}}) {PCS} {TYPE} {WT} {CLS} {NMFC} (?<hm>[YN]) {DESC}(?= \d{{1,3}} \d{{1,3}} [A-Z]|$)",
     "Leading line number is ignored."),
    ("SBXQ-LI-01", "SBXQ", 10,
     rf"(?i)Qty{S}Unit{S}Weight{S}HM{S}Commodity{S}Class{S}NMFC{S}Item",
     END_DEFAULT,
     rf"(?i){PCS} {TYPE} {WT} {HMX}{DESC} {CLS} {NMFC}\b", ""),
    ("TWMQ-LI-01", "TWMQ", 10,
     rf"(?i)No{S}of{S}Units{S}Kind{S}of{S}Package{S}Description{S}of{S}Articles{S}HM{S}Weight{S}Rate{S}Class{S}NMFC",
     END_DEFAULT,
     rf"(?i){PCS} {TYPE} {DESC} {HMX}{WT} {CLS} {NMFC}\b", ""),
]

# --------------------------------------------------------------------------
# CodeMap sheet: Category | RawValue | Normalized   (match is case-insensitive)
# --------------------------------------------------------------------------
CODEMAP = (
    [("PKG", r, "PLT") for r in ("PLT", "PALLET", "PALLETS")]
    + [("PKG", r, "SKD") for r in ("SKD", "SKID", "SKIDS")]
    + [("PKG", r, "CTN") for r in ("CTN", "CARTON", "CARTONS", "CIN")]  # CIN: common OCR misread of CTN
    + [("PKG", r, "DRM") for r in ("DRM", "DRUM", "DRUMS")]
    + [("PKG", r, "BOX") for r in ("BOX", "BX", "BOXES")]
    + [("PKG", r, "CRT") for r in ("CRT", "CRATE", "CRATES")]
    + [("TERMS", r, "PREPAID") for r in ("PREPAID", "PPD")]
    + [("TERMS", r, "COLLECT") for r in ("COLLECT", "COL")]
    + [("TERMS", r, "THIRD_PARTY") for r in ("3RD PARTY", "THIRD PARTY", "BILL TO THIRD PARTY", "3RD")]
    + [("HAZMAT", r, "Y") for r in ("X", "Y", "YES")]
    + [("HAZMAT", r, "N") for r in ("", "N", "NO")]
)

# --------------------------------------------------------------------------
# ValidationRules sheet:
# RuleID | Field | Check | Parameter | Severity | Message
# Checks: REQUIRED, REGEX, RANGE (min|max), IN_LIST (a|b|c), DATE_WINDOW,
#         MIN_LINES, SUM_MATCH (line column|tolerance setting), PROFILE_SCAC,
#         UNIQUE (history file), ANY_REQUIRED (fieldA|fieldB)
# Severity FAIL sends the document to review; WARN is logged only.
# --------------------------------------------------------------------------
CLASSES = "50|55|60|65|70|77.5|85|92.5|100|110|125|150|175|200|250|300|400|500"
STATES = ("AL|AK|AZ|AR|CA|CO|CT|DE|DC|FL|GA|HI|ID|IL|IN|IA|KS|KY|LA|ME|MD|MA|MI|MN|MS|MO|MT|NE|NV|NH|NJ|NM|NY|"
          "NC|ND|OH|OK|OR|PA|RI|SC|SD|TN|TX|UT|VT|VA|WA|WV|WI|WY|PR")
VALIDATION = [
    ("V-01", "BOL_NUMBER", "REQUIRED", "", "FAIL", "BOL number not found"),
    ("V-02", "BOL_NUMBER", "REGEX", r"^[A-Z0-9][A-Z0-9-]{4,24}$", "FAIL", "BOL number has an unexpected format"),
    ("V-03", "BOL_NUMBER", "UNIQUE", "history", "FAIL", "BOL number was already processed"),
    ("V-04", "PRO_NUMBER", "REGEX", r"^$|^[A-Z0-9][A-Z0-9-]{5,20}$", "FAIL", "PRO number has an unexpected format"),
    ("V-05", "PRO_NUMBER", "REQUIRED", "", "WARN", "PRO number not found (may be stickered after pickup)"),
    ("V-06", "SHIP_DATE", "REQUIRED", "", "FAIL", "Ship date not found or not a valid date"),
    ("V-07", "SHIP_DATE", "DATE_WINDOW", "ShipDatePastDays|ShipDateFutureDays", "FAIL", "Ship date outside the allowed window"),
    ("V-08", "SHIPPER_NAME", "REQUIRED", "", "FAIL", "Shipper name not found"),
    ("V-09", "SHIPPER_ZIP", "REGEX", r"^\d{5}(-\d{4})?$", "FAIL", "Shipper ZIP missing or invalid"),
    ("V-10", "SHIPPER_STATE", "IN_LIST", STATES, "FAIL", "Shipper state missing or invalid"),
    ("V-11", "CONSIGNEE_NAME", "REQUIRED", "", "FAIL", "Consignee name not found"),
    ("V-12", "CONSIGNEE_ZIP", "REGEX", r"^\d{5}(-\d{4})?$", "FAIL", "Consignee ZIP missing or invalid"),
    ("V-13", "CONSIGNEE_STATE", "IN_LIST", STATES, "FAIL", "Consignee state missing or invalid"),
    ("V-14", "CARRIER_NAME|SCAC", "ANY_REQUIRED", "", "FAIL", "Neither carrier name nor SCAC found"),
    ("V-15", "SCAC", "REGEX", r"^$|^[A-Z]{2,4}$", "FAIL", "SCAC must be 2-4 letters"),
    ("V-16", "SCAC", "PROFILE_SCAC", "", "WARN", "SCAC differs from the detected carrier profile"),
    ("V-17", "FREIGHT_TERMS", "IN_LIST", "PREPAID|COLLECT|THIRD_PARTY", "FAIL", "Freight terms missing or not recognised"),
    ("V-18", "LINES", "MIN_LINES", "1", "FAIL", "No line items found"),
    ("V-19", "LINE.Pieces", "RANGE", "1|999", "FAIL", "Line pieces outside 1-999"),
    ("V-20", "LINE.WeightLbs", "RANGE", "1|48000", "FAIL", "Line weight outside 1-48,000 lb"),
    ("V-21", "LINE.FreightClass", "IN_LIST", CLASSES, "FAIL", "Freight class not one of the 18 NMFC classes"),
    ("V-22", "LINE.NMFC", "REGEX", r"^\d{5,6}(-\d{1,2})?$", "FAIL", "NMFC item format invalid"),
    ("V-23", "LINE.PackageType", "IN_LIST", "PLT|SKD|CTN|DRM|BOX|CRT", "FAIL", "Package type not in CodeMap"),
    ("V-24", "LINE.Hazmat", "IN_LIST", "Y|N", "FAIL", "Hazmat flag not Y/N"),
    ("V-25", "TOTAL_PIECES", "SUM_MATCH", "Pieces|0", "FAIL", "Sum of line pieces differs from printed total"),
    ("V-26", "TOTAL_WEIGHT", "SUM_MATCH", "WeightLbs|WeightTolerancePct", "FAIL", "Sum of line weights differs from printed total"),
    ("V-28", "LINE.Hazmat", "HAZMAT_CONSISTENCY", r"\b(?:UN|NA)[ ]?\d{4}\b", "FAIL", "Description contains a UN/NA number but the hazmat flag is not Y"),
    ("V-27", "LINE.Hazmat", "HAZMAT_NOTICE", "", "WARN", "Hazmat line present: confirm emergency response info on the paper BOL"),
]

# --------------------------------------------------------------------------
# OcrCleanup sheet: Order | Active | Find | Replace | Notes
# Applied in order, to OCR text only, after normalisation. Keep rules generic:
# a rule that fixes one document can damage another, so re-score after edits.
# --------------------------------------------------------------------------
JUNK = r"(?:[a-z]{1,2}|[^A-Za-z0-9\s&#/\[\]()]{1,3})"
OCR_CLEANUP = [
    (5, "Y", r"[\u2018\u2019\u201C\u201D]", "'", "Curly quotes to straight (Shipper\u2019s -> Shipper's)."),
    (10, "Y", r"(?m)^(?:" + JUNK + r" )+", "", "Drop stray lower-case fragments and symbols at the start of a line (scanner specks read as text)."),
    (20, "Y", r"(?m)(?: " + JUNK + r")+$", "", "Same at the end of a line."),
    (30, "Y", r"(?<=\S) [^A-Za-z0-9\s&#/\[\]()]{1,3}(?= )", "", "Isolated symbols between words."),
    (40, "Y", r"(?m)(?<=^|\s)[_~'\"`\u00AB\u00BB\u2013\u2014]+(?=[A-Za-z0-9])", "", "Symbols stuck to the start of a word: ~~NO, _UN1993, '24."),
    (45, "Y", r"(?<=[A-Za-z0-9])[_~'\"`\u00AB\u00BB\u2013\u2014]+(?=\s|$)", "", "Symbols stuck to the end of a word."),
    (47, "Y", r"(?m)(?<=\d)\.(?=\s|$)", "", "Stray period after a number: '10,431.' -> '10,431' (77.5 is untouched)."),
    (48, "Y", r"\bBivd\b", "Blvd", "Targeted fix: Tesseract often reads 'Blvd' as 'Bivd'. Add rules like this only for errors seen repeatedly."),
    (50, "Y", r"(?i)\[\s?[xX%*]\s?[\]|)]|\(\s?[xX]\s?\)|\|\s?[xX]\s?\]", "[X]", "Ticked boxes OCR'd as (X), |X], [x], [%] become [X]."),
    (60, "Y", r"(?m)^[ ]+|[ ]+$", "", "Trim lines again."),
    (70, "Y", r"[ ]{2,}", " ", "Collapse spaces again."),
    (80, "Y", r"(?<=\n)\n+", "", "Remove blank lines created by the rules above (no escape sequence needed in the replacement)."),
]

CHANGELOG = [
    ("1.0.0", "2026-12-17", "Initial starter patterns: GENERIC + HPFQ, CPLQ, GRCQ, SBXQ, TWMQ", "Project owner"),
]
