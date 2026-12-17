# Pattern reference (workbook version 1.0.0)

Generated from `patterns/bol_patterns.xlsx` by `tools/render_patterns_md.py`. Do not edit by hand: edit the workbook, then regenerate.

Patterns are shown in code blocks because many contain `|`, which would break a Markdown table.

## Carriers

**HPFQ**: Harbor & Pine Freight (SCAC HPFQ, priority 10). Labels: Shipper's BOL No., Pro #, Pickup Date

```regex
(?i)\bHARBOR\s*&\s*PINE\b|\bSCAC\W{0,3}HPFQ\b
```

**CPLQ**: Copperleaf Logistics (SCAC CPLQ, priority 20). Labels: B/L #, PRO Number, Ship From / Deliver To

```regex
(?i)\bCOPPERLEAF\b|\bSCAC\W{0,3}CPLQ\b
```

**GRCQ**: Granite Ridge Carriers (SCAC GRCQ, priority 30). Side-by-side ORIGIN / DESTINATION blocks

```regex
(?i)\bGRANITE\s+RIDGE\b|\bSCAC\W{0,3}GRCQ\b
```

**SBXQ**: Sunbelt Express Freight (SCAC SBXQ, priority 40). PRO printed as Freight Bill No.

```regex
(?i)\bSUNBELT\s+EXPRESS\b|\bSCAC\W{0,3}SBXQ\b
```

**TWMQ**: Tidewater Motor Freight (SCAC TWMQ, priority 50). Checkbox terms PPD/COL/3RD, 2-digit year

```regex
(?i)\bTIDEWATER\s+MOTOR\b|\bSCAC\W{0,3}TWMQ\b
```

## Header field patterns

Single-value fields: the carrier's patterns run first, then GENERIC, each in priority order; the first match wins. Multi-value fields (MultiMatch = Y) collect every match from every pattern.

### BOL_NUMBER

**G-BOL-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `UPPER`. Label then value on the same line: 'Bill of Lading Number: 123', 'B/L #: X', 'BOL: X'.

```regex
(?i)(?<=\b(?:Bill\s+of\s+Lading|B\s*/\s*L|BOL)[ ]?(?:Number|No\.?|Num\.?|#)?[ ]?[:#.]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,24}\b
```

**G-BOL-02**: carrier `GENERIC`, priority 20, multi `N`, post-process `UPPER`. Value on the line below the label.

```regex
(?i)(?<=\b(?:Bill\s+of\s+Lading|BOL)[ ]?(?:Number|No\.?|#)[ ]?[:#]?\n)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,24}\b
```

**CPLQ-BOL-01**: carrier `CPLQ`, priority 10, multi `N`, post-process `UPPER`. Format BOL-YYYY-NNNNN.

```regex
(?i)(?<=\bB\s*/\s*L\s*#?[ ]?:?[ ]?)BOL-\d{4}-\d{4,6}\b
```

**HPFQ-BOL-01**: carrier `HPFQ`, priority 10, multi `N`, post-process `UPPER`. 

```regex
(?i)(?<=\bShipper'?s\s+BOL\s+No\.?[ ]?:?[ ]?)[A-Z0-9][A-Z0-9-]{3,20}\b
```

**SBXQ-BOL-01**: carrier `SBXQ`, priority 10, multi `N`, post-process `UPPER`. 

```regex
(?i)(?<=\bBOL[ ]?:[ ]?)SB\d{6,10}\b
```

**TWMQ-BOL-01**: carrier `TWMQ`, priority 10, multi `N`, post-process `UPPER`. 

```regex
(?i)(?<=\bBill\s+of\s+Lading\s+No\.?[ ]?:?[ ]?)\d{4,8}-\d{1,3}\b
```

### PRO_NUMBER

**G-PRO-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `UPPER`. 'Pro number:', 'PRO #:', 'Tracking / PRO:', 'Freight Bill No.'

```regex
(?i)(?<=\b(?:PRO\b|Freight\s+Bill)[ ]?(?:Number|No\.?|Num\.?|#)?[ ]?[:#.]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{5,20}\b
```

**GRCQ-PRO-01**: carrier `GRCQ`, priority 10, multi `N`, post-process `UPPER`. 

```regex
(?i)(?<=\bTracking\s*/\s*PRO[ ]?:?[ ]?)\d{6,15}\b
```

**SBXQ-PRO-01**: carrier `SBXQ`, priority 10, multi `N`, post-process `UPPER`. PRO is printed as Freight Bill No.

```regex
(?i)(?<=\bFreight\s+Bill\s+No\.?[ ]?:?[ ]?)\d{8,15}\b
```

**TWMQ-PRO-01**: carrier `TWMQ`, priority 10, multi `N`, post-process `UPPER`. NNN-NNNNNNN

```regex
(?i)(?<=\bPRO[ ]?:[ ]?)\d{3}-\d{7}\b
```

### SHIP_DATE

**G-DATE-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `DATE`. Numeric US, ISO, 01-Dec-2026 and 'Dec 1, 2026' forms.

```regex
(?i)(?<=\b(?:Ship(?:ment)?\s+Date|Date\s+Shipped|Pick\s?up\s+Date|Tendered|Date)[ ]?[:.]?[ ]?)(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}-\d{2}-\d{2}|\d{1,2}-[A-Z]{3}-\d{4}|[A-Z]{3,9}\.?\s\d{1,2},\s?\d{4})
```

**HPFQ-DATE-01**: carrier `HPFQ`, priority 10, multi `N`, post-process `DATE`. 

```regex
(?i)(?<=\bPickup\s+Date[ ]?:?[ ]?)\d{1,2}/\d{1,2}/\d{2,4}
```

**TWMQ-DATE-01**: carrier `TWMQ`, priority 10, multi `N`, post-process `DATE`. Two-digit year.

```regex
(?i)(?<=\bTendered[ ]?:?[ ]?)\d{1,2}/\d{1,2}/\d{2}\b
```

### SHIPPER_BLOCK

**G-SHB-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `PARTY`. VICS form with Name:/Address:/City/State/Zip: sub-labels; tolerates other lines interleaved.

```regex
(?i)(?<=\bSHIP\s+FROM\b(?:(?!\bSHIP\s+TO\b)[\s\S]){0,400}?)Name:[^\n]*\n(?:[^\n]*\n){0,3}?Address:[^\n]*\n(?:[^\n]*\n){0,3}?City/State/Zip:[^\n]*
```

**G-SHB-02**: carrier `GENERIC`, priority 20, multi `N`, post-process `PARTY`. Block label on its own line, then name, address, city/state/zip.

```regex
(?im)(?<=^(?:SHIP\s+FROM|SHIPPER(?:\s+NAME\s*&\s*ADDRESS)?|FROM|ORIGIN)[ ]?:?\n)(?!(?:DESTINATION|CONSIGNEE|SHIP\s+TO)\b)[^\n]+\n[^\n]+\n[^\n]+
```

**G-SHB-03**: carrier `GENERIC`, priority 30, multi `N`, post-process `PARTY`. Block label and first line on the same line.

```regex
(?im)(?<=^(?:Ship\s+From|Shipper|From)[ ]?:[ ])[^\n]+\n[^\n]+\n[^\n]+
```

**CPLQ-SHB-01**: carrier `CPLQ`, priority 10, multi `N`, post-process `PARTY`. Label and first line on the same row or on separate rows.

```regex
(?im)(?<=^Ship\s+From[ ]?:[ \n]?)[^\n]+\n[^\n]+\n[^\n]+
```

**GRCQ-SHB-01**: carrier `GRCQ`, priority 10, multi `N`, post-process `PARTY:1,3,5`. Text extractors that read side-by-side blocks row by row interleave the two parties: take lines 1, 3, 5.

```regex
(?im)(?<=^ORIGIN\nDESTINATION\n)(?:[^\n]+\n){5}[^\n]+
```

**GRCQ-SHB-02**: carrier `GRCQ`, priority 20, multi `N`, post-process `PARTY`. Extractors that read each block in turn.

```regex
(?im)(?<=^ORIGIN\n)(?!DESTINATION)[^\n]+\n[^\n]+\n[^\n]+
```

### CONSIGNEE_BLOCK

**G-CNB-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `PARTY`. VICS form sub-labels under SHIP TO.

```regex
(?i)(?<=\bSHIP\s+TO\b(?:(?!\bTHIRD\s+PARTY\b)[\s\S]){0,400}?)Name:[^\n]*\n(?:[^\n]*\n){0,3}?Address:[^\n]*\n(?:[^\n]*\n){0,3}?City/State/Zip:[^\n]*
```

**G-CNB-02**: carrier `GENERIC`, priority 20, multi `N`, post-process `PARTY`. Block label on its own line.

```regex
(?im)(?<=^(?:SHIP\s+TO|CONSIGNEE(?:\s+NAME\s*&\s*ADDRESS)?|TO|DESTINATION|DELIVER\s+TO)[ ]?:?\n)[^\n]+\n[^\n]+\n[^\n]+
```

**G-CNB-03**: carrier `GENERIC`, priority 30, multi `N`, post-process `PARTY`. Block label and first line on the same line.

```regex
(?im)(?<=^(?:Ship\s+To|Consignee|Deliver\s+To|To)[ ]?:[ ])[^\n]+\n[^\n]+\n[^\n]+
```

**CPLQ-CNB-01**: carrier `CPLQ`, priority 10, multi `N`, post-process `PARTY`. 

```regex
(?im)(?<=^Deliver\s+To[ ]?:[ \n]?)[^\n]+\n[^\n]+\n[^\n]+
```

**GRCQ-CNB-01**: carrier `GRCQ`, priority 10, multi `N`, post-process `PARTY:2,4,6`. Interleaved: take lines 2, 4, 6.

```regex
(?im)(?<=^ORIGIN\nDESTINATION\n)(?:[^\n]+\n){5}[^\n]+
```

**GRCQ-CNB-02**: carrier `GRCQ`, priority 20, multi `N`, post-process `PARTY`. 

```regex
(?im)(?<=^DESTINATION\n)(?!(?:[^\n]+\n){2}(?:Payment|Purchase))[^\n]+\n[^\n]+\n[^\n]+
```

### CARRIER_NAME

**G-CAR-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `TRIM`. 'CARRIER NAME: X' or 'Carrier: X SCAC ABCD'. If nothing matches, the carrier profile name is used.

```regex
(?im)(?<=\bCarrier(?:\s+Name)?[ ]?:[ ]?)[^\n]+?(?=\sSCAC\b|$)
```

### SCAC

**G-SCAC-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `UPPER`. 'SCAC: ABCD' or 'SCAC ABCD'.

```regex
(?i)(?<=\bSCAC[ ]?[:#]?[ ]?)[A-Z]{2,4}\b
```

### FREIGHT_TERMS

**G-TRM-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `MAP:TERMS`. Ticked box before the option: '[X] Prepaid'.

```regex
(?i)(?<=[\[(|][ ]?X[ ]?[\])|][ .]?)(?:Prepaid|Collect|3rd\s+Party|Third\s+Party)
```

**G-TRM-02**: carrier `GENERIC`, priority 20, multi `N`, post-process `MAP:TERMS`. Ticked box after the option: 'PPD [X]'.

```regex
(?i)\b(?:PPD|COL|3RD|Prepaid|Collect)(?=[ ]?[\[(|][ ]?X[ ]?[\])|])
```

**G-TRM-03**: carrier `GENERIC`, priority 30, multi `N`, post-process `MAP:TERMS`. Label then word: 'Terms: PREPAID', 'Charges: Bill To Third Party'.

```regex
(?i)(?<=\b(?:Freight\s+(?:Charge\s+)?Terms|Terms|Payment|Charges)[ ]?:[ ]?)(?:Prepaid|Collect|(?:Bill\s+To\s+)?(?:3rd|Third)\s+Party|PPD|COL)
```

### PO_NUMBERS

**G-PO-01**: carrier `GENERIC`, priority 10, multi `Y`, post-process `TRIM`. 'PO 450...', 'PO #:', 'Customer PO:', 'P.O. Number:', 'Cust PO'.

```regex
(?i)(?<=\b(?:P\.?\s?O\.?|Purchase\s+Order(?:\(s\))?|Cust(?:omer)?\s+PO)[ ]?(?:Number|No\.?|#)?[ ]?[:#]?[ ]?)\d{6,12}\b
```

**G-PO-02**: carrier `GENERIC`, priority 20, multi `Y`, post-process `TRIM`. Second and later numbers in a comma-separated list.

```regex
(?i)(?<=\bPurchase\s+Order(?:\(s\))?[ ]?:[^\n]*,[ ]?)\d{6,12}\b
```

### REF_NUMBERS

**G-REF-01**: carrier `GENERIC`, priority 10, multi `Y`, post-process `UPPER`. 'Shipper Reference:', 'Ref:', 'BOL Ref', 'Load #:'.

```regex
(?i)(?<=\b(?:Shipper\s+Ref(?:erence)?|BOL\s+Ref|Ref(?:erence)?|Load\s?(?:#|No\.?))[ ]?[:#]?[ ]?)(?=[A-Z0-9-]*\d)[A-Z0-9][A-Z0-9-]{3,20}\b
```

### TOTAL_PIECES

**G-TPC-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `INT`. First number after a total label.

```regex
(?i)(?<=\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals|Total\s+Handling\s+Units|TOTAL)[ ]?:?[ ]?)\d{1,4}(?![\d,.])
```

### TOTAL_WEIGHT

**G-TWT-01**: carrier `GENERIC`, priority 10, multi `N`, post-process `INT`. 'TOTAL WEIGHT: 1,234'.

```regex
(?i)(?<=\bTotal\s+Weight[ ]?:?[ ]?)(?:\d{1,3}(?:,\d{3})+|\d{1,6})(?![\d,])
```

**G-TWT-02**: carrier `GENERIC`, priority 20, multi `N`, post-process `INT`. VICS 'GRAND TOTAL <pieces> <weight>'.

```regex
(?i)(?<=\bGRAND\s+TOTAL[ ]\d{1,4}[ ])(?:\d{1,3}(?:,\d{3})+|\d{1,6})(?![\d,])
```

**G-TWT-03**: carrier `GENERIC`, priority 30, multi `N`, post-process `INT`. 'Totals: 31 HU / 22,218 lb' and 'TOTAL 12 UNITS 4,812 LBS'.

```regex
(?i)(?<=\b(?:Totals:[ ]?\d{1,4}[ ]?HU[ ]?/|TOTAL[ ]\d{1,4}[ ]UNITS)[ ]?)(?:\d{1,3}(?:,\d{3})+|\d{1,6})(?![\d,])
```

## Line-item patterns

Applied by `powershell/ExtractLineItems.ps1` to the whitespace-collapsed section between the start and end patterns. Named groups: `pcs`, `type`, `wt`, `hm`, `desc`, `nmfc`, `cls`.

### G-LI-01 (carrier `GENERIC`, priority 10)

VICS carrier information table: QTY TYPE WEIGHT HM DESCRIPTION NMFC CLASS.

Section start:

```regex
(?i)QTY[\W_]*\s*TYPE[\W_]*\s*WEIGHT[\W_]*\s*H\W?M\W*X?[\W_]*\s*COMMODITY[\W_]*\s*DESCRIPTION[\W_]*\s*NMFC[\W_]*\s*CLASS
```

Section end:

```regex
(?i)\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals:|Total\s+Handling|TOTAL\s+\d)|SYNTHETIC\s+SAMPLE|SHIPPER\s+SIGNATURE|Carrier:
```

Row:

```regex
(?i)(?<pcs>\d{1,3}) (?<type>[A-Z]{2,8}) (?<wt>(?:\d{1,3}(?:,\d{3})+|\d{1,6})) (?:(?<hm>X) )?(?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?) (?<nmfc>\d{5,6}(?:-\d{1,2})?) (?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50)\b
```

### G-LI-02 (carrier `GENERIC`, priority 20)

Generic: PCS PKG DESCRIPTION HM WEIGHT CLASS NMFC.

Section start:

```regex
(?i)(?:PCS|Pieces|Qty|No[\W_]*\s*of[\W_]*\s*Units)[\W_]*\s*(?:PKG|Package|Unit|Kind[\W_]*\s*of[\W_]*\s*Package)[\W_]*\s*(?:DESCRIPTION|Commodity|Description[\W_]*\s*of[\W_]*\s*Articles)[\W_]*\s*H\W?M[\W_]*\s*WEIGHT[\W_]*\s*(?:LBS[\W_]*\s*)?(?:CLASS|Rate[\W_]*\s*Class)[\W_]*\s*NMFC
```

Section end:

```regex
(?i)\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals:|Total\s+Handling|TOTAL\s+\d)|SYNTHETIC\s+SAMPLE|SHIPPER\s+SIGNATURE|Carrier:
```

Row:

```regex
(?i)(?<pcs>\d{1,3}) (?<type>[A-Z]{2,8}) (?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?) (?:(?<hm>X) )?(?<wt>(?:\d{1,3}(?:,\d{3})+|\d{1,6})) (?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50) (?<nmfc>\d{5,6}(?:-\d{1,2})?)\b
```

### HPFQ-LI-01 (carrier `HPFQ`, priority 10)



Section start:

```regex
(?i)PCS[\W_]*\s*PKG[\W_]*\s*DESCRIPTION[\W_]*\s*HM[\W_]*\s*WEIGHT[\W_]*\s*(?:LBS[\W_]*\s*)?CLASS[\W_]*\s*NMFC
```

Section end:

```regex
(?i)\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals:|Total\s+Handling|TOTAL\s+\d)|SYNTHETIC\s+SAMPLE|SHIPPER\s+SIGNATURE|Carrier:
```

Row:

```regex
(?i)(?<pcs>\d{1,3}) (?<type>[A-Z]{2,8}) (?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?) (?:(?<hm>X) )?(?<wt>(?:\d{1,3}(?:,\d{3})+|\d{1,6})) (?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50) (?<nmfc>\d{5,6}(?:-\d{1,2})?)\b
```

### CPLQ-LI-01 (carrier `CPLQ`, priority 10)

Description is the last column: it runs until the next row starts.

Section start:

```regex
(?i)HU[\W_]*\s*TYPE[\W_]*\s*WT[\W_]*\s*CLASS[\W_]*\s*NMFC[\W_]*\s*HAZ[\W_]*\s*DESCRIPTION
```

Section end:

```regex
(?i)\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals:|Total\s+Handling|TOTAL\s+\d)|SYNTHETIC\s+SAMPLE|SHIPPER\s+SIGNATURE|Carrier:
```

Row:

```regex
(?i)(?<pcs>\d{1,3}) (?<type>[A-Z]{2,8}) (?<wt>(?:\d{1,3}(?:,\d{3})+|\d{1,6})) (?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50) (?<nmfc>\d{5,6}(?:-\d{1,2})?) (?<hm>YES|NO) (?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?)(?= \d{1,3} [A-Z]{2,8} \d|$)
```

### GRCQ-LI-01 (carrier `GRCQ`, priority 10)

Leading line number is ignored.

Section start:

```regex
(?i)Line[\W_]*\s*Pieces[\W_]*\s*Package[\W_]*\s*Weight[\W_]*\s*Class[\W_]*\s*NMFC[\W_]*\s*HazMat[\W_]*\s*Description
```

Section end:

```regex
(?i)\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals:|Total\s+Handling|TOTAL\s+\d)|SYNTHETIC\s+SAMPLE|SHIPPER\s+SIGNATURE|Carrier:
```

Row:

```regex
(?i)(?<line>\d{1,3}) (?<pcs>\d{1,3}) (?<type>[A-Z]{2,8}) (?<wt>(?:\d{1,3}(?:,\d{3})+|\d{1,6})) (?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50) (?<nmfc>\d{5,6}(?:-\d{1,2})?) (?<hm>[YN]) (?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?)(?= \d{1,3} \d{1,3} [A-Z]|$)
```

### SBXQ-LI-01 (carrier `SBXQ`, priority 10)



Section start:

```regex
(?i)Qty[\W_]*\s*Unit[\W_]*\s*Weight[\W_]*\s*HM[\W_]*\s*Commodity[\W_]*\s*Class[\W_]*\s*NMFC[\W_]*\s*Item
```

Section end:

```regex
(?i)\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals:|Total\s+Handling|TOTAL\s+\d)|SYNTHETIC\s+SAMPLE|SHIPPER\s+SIGNATURE|Carrier:
```

Row:

```regex
(?i)(?<pcs>\d{1,3}) (?<type>[A-Z]{2,8}) (?<wt>(?:\d{1,3}(?:,\d{3})+|\d{1,6})) (?:(?<hm>X) )?(?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?) (?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50) (?<nmfc>\d{5,6}(?:-\d{1,2})?)\b
```

### TWMQ-LI-01 (carrier `TWMQ`, priority 10)



Section start:

```regex
(?i)No[\W_]*\s*of[\W_]*\s*Units[\W_]*\s*Kind[\W_]*\s*of[\W_]*\s*Package[\W_]*\s*Description[\W_]*\s*of[\W_]*\s*Articles[\W_]*\s*HM[\W_]*\s*Weight[\W_]*\s*Rate[\W_]*\s*Class[\W_]*\s*NMFC
```

Section end:

```regex
(?i)\b(?:GRAND\s+TOTAL|TOTAL\s+PCS|Total\s+Pieces|Totals:|Total\s+Handling|TOTAL\s+\d)|SYNTHETIC\s+SAMPLE|SHIPPER\s+SIGNATURE|Carrier:
```

Row:

```regex
(?i)(?<pcs>\d{1,3}) (?<type>[A-Z]{2,8}) (?<desc>[A-Z0-9][A-Z0-9 ,.&/()#'%+-]*?) (?:(?<hm>X) )?(?<wt>(?:\d{1,3}(?:,\d{3})+|\d{1,6})) (?<cls>500|400|300|250|200|175|150|125|110|100|92\.5|85|77\.5|70|65|60|55|50) (?<nmfc>\d{5,6}(?:-\d{1,2})?)\b
```

## Validation rules

| Rule | Field | Check | Severity | Message |
|---|---|---|---|---|
| V-01 | `BOL_NUMBER` | REQUIRED | FAIL | BOL number not found |
| V-02 | `BOL_NUMBER` | REGEX | FAIL | BOL number has an unexpected format |
| V-03 | `BOL_NUMBER` | UNIQUE | FAIL | BOL number was already processed |
| V-04 | `PRO_NUMBER` | REGEX | FAIL | PRO number has an unexpected format |
| V-05 | `PRO_NUMBER` | REQUIRED | WARN | PRO number not found (may be stickered after pickup) |
| V-06 | `SHIP_DATE` | REQUIRED | FAIL | Ship date not found or not a valid date |
| V-07 | `SHIP_DATE` | DATE_WINDOW | FAIL | Ship date outside the allowed window |
| V-08 | `SHIPPER_NAME` | REQUIRED | FAIL | Shipper name not found |
| V-09 | `SHIPPER_ZIP` | REGEX | FAIL | Shipper ZIP missing or invalid |
| V-10 | `SHIPPER_STATE` | IN_LIST | FAIL | Shipper state missing or invalid |
| V-11 | `CONSIGNEE_NAME` | REQUIRED | FAIL | Consignee name not found |
| V-12 | `CONSIGNEE_ZIP` | REGEX | FAIL | Consignee ZIP missing or invalid |
| V-13 | `CONSIGNEE_STATE` | IN_LIST | FAIL | Consignee state missing or invalid |
| V-14 | `CARRIER_NAME or SCAC` | ANY_REQUIRED | FAIL | Neither carrier name nor SCAC found |
| V-15 | `SCAC` | REGEX | FAIL | SCAC must be 2-4 letters |
| V-16 | `SCAC` | PROFILE_SCAC | WARN | SCAC differs from the detected carrier profile |
| V-17 | `FREIGHT_TERMS` | IN_LIST | FAIL | Freight terms missing or not recognised |
| V-18 | `LINES` | MIN_LINES | FAIL | No line items found |
| V-19 | `LINE.Pieces` | RANGE | FAIL | Line pieces outside 1-999 |
| V-20 | `LINE.WeightLbs` | RANGE | FAIL | Line weight outside 1-48,000 lb |
| V-21 | `LINE.FreightClass` | IN_LIST | FAIL | Freight class not one of the 18 NMFC classes |
| V-22 | `LINE.NMFC` | REGEX | FAIL | NMFC item format invalid |
| V-23 | `LINE.PackageType` | IN_LIST | FAIL | Package type not in CodeMap |
| V-24 | `LINE.Hazmat` | IN_LIST | FAIL | Hazmat flag not Y/N |
| V-25 | `TOTAL_PIECES` | SUM_MATCH | FAIL | Sum of line pieces differs from printed total |
| V-26 | `TOTAL_WEIGHT` | SUM_MATCH | FAIL | Sum of line weights differs from printed total |
| V-28 | `LINE.Hazmat` | HAZMAT_CONSISTENCY | FAIL | Description contains a UN/NA number but the hazmat flag is not Y |
| V-27 | `LINE.Hazmat` | HAZMAT_NOTICE | WARN | Hazmat line present: confirm emergency response info on the paper BOL |

Parameters (lists, ranges, regexes) are in the workbook's `Parameter` column.

## Code map

| Category | Raw value | Normalised |
|---|---|---|
| PKG | `PLT` | PLT |
| PKG | `PALLET` | PLT |
| PKG | `PALLETS` | PLT |
| PKG | `SKD` | SKD |
| PKG | `SKID` | SKD |
| PKG | `SKIDS` | SKD |
| PKG | `CTN` | CTN |
| PKG | `CARTON` | CTN |
| PKG | `CARTONS` | CTN |
| PKG | `CIN` | CTN |
| PKG | `DRM` | DRM |
| PKG | `DRUM` | DRM |
| PKG | `DRUMS` | DRM |
| PKG | `BOX` | BOX |
| PKG | `BX` | BOX |
| PKG | `BOXES` | BOX |
| PKG | `CRT` | CRT |
| PKG | `CRATE` | CRT |
| PKG | `CRATES` | CRT |
| TERMS | `PREPAID` | PREPAID |
| TERMS | `PPD` | PREPAID |
| TERMS | `COLLECT` | COLLECT |
| TERMS | `COL` | COLLECT |
| TERMS | `3RD PARTY` | THIRD_PARTY |
| TERMS | `THIRD PARTY` | THIRD_PARTY |
| TERMS | `BILL TO THIRD PARTY` | THIRD_PARTY |
| TERMS | `3RD` | THIRD_PARTY |
| HAZMAT | `X` | Y |
| HAZMAT | `Y` | Y |
| HAZMAT | `YES` | Y |
| HAZMAT | `` | N |
| HAZMAT | `N` | N |
| HAZMAT | `NO` | N |
