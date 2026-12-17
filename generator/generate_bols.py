"""Synthetic bill of lading generator for the BOL OCR extraction project.

Creates fake domestic trucking bills of lading for one generic VICS-style
layout and five fictional carrier layouts, in four input variants:

  samples/digital/   text-based PDFs        -> "Extract text from PDF" path
  samples/scanned/   image-only PDFs        -> OCR path (printed and scanned)
  samples/photos/    JPG and HEIC photos    -> OCR path (phone capture)
  samples/multi/     PDFs holding several BOLs, or one BOL over two pages

It also writes the answer key used to score extraction accuracy:

  samples/answer_key_headers.csv   one row per bill of lading
  samples/answer_key_lines.csv     one row per line item

Every company, carrier, SCAC, person and number is invented. Carrier names
and SCACs are fictional and may coincide with real codes by accident; they
are not meant to identify any real carrier.

Usage:
    python generate_bols.py --out ../samples --count 36 --seed 42
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import math
import random
from dataclasses import dataclass, field
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageDraw, ImageFilter, ImageOps
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

try:  # optional: HEIC output for the phone-photo set
    import pillow_heif

    pillow_heif.register_heif_opener()
    HEIC_OK = True
except ImportError:  # pragma: no cover
    HEIC_OK = False

PAGE_W, PAGE_H = letter

# --------------------------------------------------------------------------
# Reference data (all fictional except US city/state/ZIP combinations)
# --------------------------------------------------------------------------

CARRIERS = {
    "HPFQ": "Harbor & Pine Freight",
    "CPLQ": "Copperleaf Logistics",
    "GRCQ": "Granite Ridge Carriers",
    "SBXQ": "Sunbelt Express Freight",
    "TWMQ": "Tidewater Motor Freight",
    # Not in the carrier table on purpose: exercises the generic fallback.
    "LKCQ": "Lakeshore Cartage",
}
LAYOUT_FOR_CARRIER = {
    "HPFQ": "HPFQ",
    "CPLQ": "CPLQ",
    "GRCQ": "GRCQ",
    "SBXQ": "SBXQ",
    "TWMQ": "TWMQ",
    "LKCQ": "VICS",
}

CITIES = [
    ("Columbus", "OH", "43215"), ("Memphis", "TN", "38118"), ("Dallas", "TX", "75247"),
    ("Joliet", "IL", "60436"), ("Reno", "NV", "89502"), ("Savannah", "GA", "31408"),
    ("Allentown", "PA", "18109"), ("Kansas City", "MO", "64120"), ("Ontario", "CA", "91761"),
    ("Indianapolis", "IN", "46241"), ("Charlotte", "NC", "28208"), ("Denver", "CO", "80216"),
    ("Louisville", "KY", "40209"), ("Phoenix", "AZ", "85043"), ("Tacoma", "WA", "98421"),
    ("Edison", "NJ", "08837"), ("Lakeland", "FL", "33811"), ("Salt Lake City", "UT", "84104"),
]
NAME_A = ["Bluestem", "Northgate", "Red Maple", "Ironwood", "Silver Creek", "Juniper",
          "Cedar Point", "Brightwater", "Oakhurst", "Fieldstone", "Willow Bend", "Summit Ridge"]
NAME_B = ["Home Goods", "Supply", "Distribution", "Manufacturing", "Foods", "Industrial",
          "Outfitters", "Paper Co", "Components", "Brands", "Wholesale", "Fixtures"]
NAME_C = ["LLC", "Inc", "Co", "Corp", ""]
STREETS = ["Commerce Dr", "Industrial Pkwy", "Distribution Way", "Logistics Blvd",
           "Freight Ave", "Warehouse Rd", "Enterprise Ct", "Gateway Dr", "Trade Center Ln"]

COMMODITIES = [  # description, class, NMFC, hazmat
    ("FURNITURE, WOOD, KD", "125", "079300-03", False),
    ("PLASTIC HOUSEWARES NOI", "100", "156600", False),
    ("PAPER PRODUCTS NOI", "55", "150130", False),
    ("AUTO PARTS NOI", "85", "026440", False),
    ("CANNED FOODSTUFFS", "65", "073260", False),
    ("MACHINE PARTS, STEEL", "70", "114140", False),
    ("ELECTRIC MOTORS", "77.5", "061700-02", False),
    ("BOOKS, BOUND", "60", "023390", False),
    ("SPORTING GOODS NOI", "150", "180460", False),
    ("LIGHTING FIXTURES", "92.5", "109290-04", False),
    ("UN1263, PAINT, 3, PG II", "55", "149980-02", True),
    ("UN1993, FLAMMABLE LIQUID, N.O.S., 3, PG III", "60", "044155-03", True),
    ("UN1830, SULFURIC ACID, 8, PG II", "65", "045900", True),
]
PKG_TYPES = ["PLT", "SKD", "CTN", "DRM", "BOX", "CRT"]
# How each layout prints a package type (answer key keeps the normalised code).
PKG_PRINT = {
    "VICS": {"PLT": "PLT", "SKD": "SKID", "CTN": "CTN", "DRM": "DRUM", "BOX": "BOX", "CRT": "CRATE"},
    "HPFQ": {"PLT": "PALLET", "SKD": "SKID", "CTN": "CARTON", "DRM": "DRUM", "BOX": "BOX", "CRT": "CRATE"},
    "CPLQ": {"PLT": "PLT", "SKD": "SKD", "CTN": "CTN", "DRM": "DRM", "BOX": "BX", "CRT": "CRT"},
    "GRCQ": {"PLT": "Pallets", "SKD": "Skids", "CTN": "Cartons", "DRM": "Drums", "BOX": "Boxes", "CRT": "Crates"},
    "SBXQ": {"PLT": "PLT", "SKD": "SKD", "CTN": "CTN", "DRM": "DRM", "BOX": "BOX", "CRT": "CRT"},
    "TWMQ": {"PLT": "PALLETS", "SKD": "SKIDS", "CTN": "CARTONS", "DRM": "DRUMS", "BOX": "BOXES", "CRT": "CRATES"},
}
TERMS = ["PREPAID", "COLLECT", "THIRD_PARTY"]


@dataclass
class Party:
    name: str
    address: str
    city: str
    state: str
    zip: str

    @property
    def csz(self) -> str:
        return f"{self.city}, {self.state} {self.zip}"


@dataclass
class Line:
    pieces: int
    pkg: str
    desc: str
    weight: int
    fclass: str
    nmfc: str
    hazmat: bool


@dataclass
class Bol:
    sample_file: str
    doc_index: int
    carrier_code: str
    layout: str
    bol_number: str
    pro_number: str
    ship_date: dt.date
    shipper: Party
    consignee: Party
    third_party: Party
    terms: str
    po_numbers: list[str]
    ref_numbers: list[str]
    lines: list[Line] = field(default_factory=list)

    @property
    def carrier_name(self) -> str:
        return CARRIERS[self.carrier_code]

    @property
    def total_pieces(self) -> int:
        return sum(l.pieces for l in self.lines)

    @property
    def total_weight(self) -> int:
        return sum(l.weight for l in self.lines)


def make_party(rng: random.Random) -> Party:
    city, state, zip_ = rng.choice(CITIES)
    name = f"{rng.choice(NAME_A)} {rng.choice(NAME_B)} {rng.choice(NAME_C)}".strip()
    return Party(name, f"{rng.randint(100, 9899)} {rng.choice(STREETS)}", city, state, zip_)


def make_bol(rng: random.Random, carrier: str, base_date: dt.date, n_lines: int | None = None) -> Bol:
    layout = LAYOUT_FOR_CARRIER[carrier]
    shipper = make_party(rng)
    consignee = make_party(rng)
    while consignee.city == shipper.city:
        consignee = make_party(rng)
    bol_styles = {
        "VICS": lambda: "".join(str(rng.randint(0, 9)) for _ in range(17)),
        "HPFQ": lambda: f"SO-{rng.randint(100000, 999999)}",
        "CPLQ": lambda: f"BOL-{base_date.year}-{rng.randint(1000, 99999):05d}",
        "GRCQ": lambda: f"{rng.randint(1000000, 9999999)}",
        "SBXQ": lambda: f"SB{rng.randint(10000000, 99999999)}",
        "TWMQ": lambda: f"{rng.randint(100000, 999999)}-{rng.randint(10, 99)}",
    }
    pro_styles = {
        "VICS": lambda: f"{rng.randint(100000000, 999999999)}",
        "HPFQ": lambda: f"{rng.randint(1000000000, 9999999999)}",
        "CPLQ": lambda: f"{rng.randint(10000000, 99999999)}",
        "GRCQ": lambda: f"{rng.randint(100000000, 999999999)}",
        "SBXQ": lambda: f"{rng.randint(10000000000, 99999999999)}",
        "TWMQ": lambda: f"{rng.randint(100, 999)}-{rng.randint(1000000, 9999999)}",
    }
    n = n_lines or rng.choice([1, 1, 2, 2, 3, 3, 4, 5])
    lines = []
    for _ in range(n):
        desc, fclass, nmfc, hz = rng.choice(COMMODITIES)
        pieces = rng.randint(1, 26)
        lines.append(Line(pieces, rng.choice(PKG_TYPES), desc,
                          pieces * rng.randint(35, 900), fclass, nmfc, hz))
    po = [f"45000{rng.randint(10000, 99999)}" for _ in range(rng.choice([1, 1, 2, 3]))]
    ref = [f"SO-{rng.randint(80000, 99999)}"] if rng.random() < 0.7 else []
    return Bol("", 1, carrier, layout, bol_styles[layout](), pro_styles[layout](),
               base_date - dt.timedelta(days=rng.randint(0, 45)),
               shipper, consignee, make_party(rng), rng.choice(TERMS), po, ref, lines)


# --------------------------------------------------------------------------
# Drawing helpers
# --------------------------------------------------------------------------

class Pen:
    def __init__(self, c: canvas.Canvas):
        self.c = c

    def t(self, x, y, s, size=9, bold=False):
        self.c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
        self.c.drawString(x, y, s)

    def box(self, x, y, w, h):
        self.c.rect(x, y, w, h, stroke=1, fill=0)

    def hline(self, x1, x2, y):
        self.c.line(x1, y, x2, y)


def heads(pen: Pen, x0, y, cols):
    for dx, label in cols:
        pen.t(x0 + dx, y, label, 8, True)


def wfmt(n: int) -> str:
    return f"{n:,}"


def chk(on: bool) -> str:
    return "[X]" if on else "[ ]"


def party_lines(p: Party) -> list[str]:
    return [p.name, p.address, p.csz]


def draw_vics(pen: Pen, b: Bol, lines: list[Line], page: int, pages: int):
    L, R = 36, 320
    y = PAGE_H - 40
    pen.t(L, y, f"Date: {b.ship_date:%m/%d/%Y}")
    pen.t(230, y, "BILL OF LADING", 14, True)
    pen.t(500, y, f"Page {page} of {pages}")
    y -= 26
    # Left column: ship from / ship to / third party
    pen.t(L, y, "SHIP FROM", 9, True)
    pen.t(R, y, f"Bill of Lading Number: {b.bol_number}", 9, True)
    pen.t(L, y - 13, f"Name: {b.shipper.name}")
    pen.t(L, y - 26, f"Address: {b.shipper.address}")
    pen.t(L, y - 39, f"City/State/Zip: {b.shipper.csz}")
    pen.t(L, y - 52, "SID#:")
    pen.t(R, y - 26, f"CARRIER NAME: {b.carrier_name}")
    pen.t(R, y - 39, "Trailer number: TR" + b.bol_number[-5:])
    pen.t(R, y - 52, "Seal number(s):")
    y -= 70
    pen.t(L, y, "SHIP TO", 9, True)
    pen.t(L, y - 13, f"Name: {b.consignee.name}")
    pen.t(L, y - 26, f"Address: {b.consignee.address}")
    pen.t(L, y - 39, f"City/State/Zip: {b.consignee.csz}")
    pen.t(L, y - 52, "CID#:")
    pen.t(R, y - 13, f"SCAC: {b.carrier_code}")
    pen.t(R, y - 26, f"Pro number: {b.pro_number}")
    y -= 70
    pen.t(L, y, "THIRD PARTY FREIGHT CHARGES BILL TO:", 9, True)
    tp = b.third_party if b.terms == "THIRD_PARTY" else Party("", "", "", "", "")
    pen.t(L, y - 13, f"Name: {tp.name}")
    pen.t(L, y - 26, f"Address: {tp.address}")
    pen.t(L, y - 39, f"City/State/Zip: {tp.csz if tp.city else ''}")
    pen.t(R, y, "Freight Charge Terms:", 9, True)
    pen.t(R, y - 13, f"{chk(b.terms == 'PREPAID')} Prepaid  {chk(b.terms == 'COLLECT')} Collect  "
                     f"{chk(b.terms == 'THIRD_PARTY')} 3rd Party")
    y -= 60
    pen.t(L, y, "CUSTOMER ORDER INFORMATION", 9, True)
    y -= 14
    pen.t(L, y, "CUSTOMER ORDER NUMBER   # PKGS   WEIGHT   PALLET/SLIP   ADDITIONAL SHIPPER INFO", 8, True)
    for i, po in enumerate(b.po_numbers):
        y -= 12
        pen.t(L, y, f"PO {po}", 8)
        pen.t(L + 150, y, "", 8)
        pen.t(L + 280, y, "Y", 8)
    for r in b.ref_numbers:
        y -= 12
        pen.t(L, y, f"Shipper Reference: {r}", 8)
    y -= 22
    pen.t(L, y, "CARRIER INFORMATION", 9, True)
    y -= 14
    heads(pen, L, y, [(0,"QTY"),(30,"TYPE"),(75,"WEIGHT"),(118,"H.M.(X)"),(160,"COMMODITY DESCRIPTION"),(400,"NMFC #"),(470,"CLASS")])
    for ln in lines:
        y -= 13
        pen.t(L, y, str(ln.pieces), 8)
        pen.t(L + 30, y, PKG_PRINT["VICS"][ln.pkg], 8)
        pen.t(L + 75, y, wfmt(ln.weight), 8)
        pen.t(L + 125, y, "X" if ln.hazmat else "", 8)
        pen.t(L + 160, y, ln.desc, 8)
        pen.t(L + 400, y, ln.nmfc, 8)
        pen.t(L + 470, y, ln.fclass, 8)
    if page == pages:
        y -= 16
        pen.t(L, y, f"GRAND TOTAL   {b.total_pieces}   {wfmt(b.total_weight)}", 8, True)
    y -= 40
    pen.t(L, y, "SHIPPER SIGNATURE / DATE", 8, True)
    pen.t(R, y, "CARRIER SIGNATURE / PICKUP DATE", 8, True)


def draw_hpfq(pen: Pen, b: Bol, lines, page, pages):
    L = 40
    y = PAGE_H - 42
    pen.t(L, y, "HARBOR & PINE FREIGHT", 15, True)
    pen.t(L, y - 16, "STRAIGHT BILL OF LADING - NOT NEGOTIABLE", 9, True)
    pen.t(430, y, f"Pro #: {b.pro_number}", 10, True)
    pen.t(430, y - 16, f"Sheet {page}/{pages}")
    y -= 44
    pen.t(L, y, f"Shipper's BOL No.: {b.bol_number}")
    pen.t(300, y, f"Pickup Date: {b.ship_date:%m/%d/%Y}")
    y -= 24
    pen.t(L, y, "SHIPPER", 9, True)
    for i, s in enumerate(party_lines(b.shipper)):
        pen.t(L, y - 13 * (i + 1), s)
    y -= 64
    pen.t(L, y, "CONSIGNEE", 9, True)
    for i, s in enumerate(party_lines(b.consignee)):
        pen.t(L, y - 13 * (i + 1), s)
    y -= 64
    term_txt = {"PREPAID": "PREPAID", "COLLECT": "COLLECT", "THIRD_PARTY": "THIRD PARTY"}[b.terms]
    pen.t(L, y, f"Terms: {term_txt}")
    y -= 16
    for po in b.po_numbers:
        pen.t(L, y, f"PO #: {po}")
        y -= 13
    for r in b.ref_numbers:
        pen.t(L, y, f"Ref: {r}")
        y -= 13
    y -= 14
    heads(pen, L, y, [(0,"PCS"),(30,"PKG"),(85,"DESCRIPTION"),(300,"HM"),(330,"WEIGHT (LBS)"),(400,"CLASS"),(450,"NMFC")])
    for ln in lines:
        y -= 13
        pen.t(L, y, str(ln.pieces), 8)
        pen.t(L + 30, y, PKG_PRINT["HPFQ"][ln.pkg], 8)
        pen.t(L + 85, y, ln.desc, 8)
        pen.t(L + 300, y, "X" if ln.hazmat else "", 8)
        pen.t(L + 330, y, wfmt(ln.weight), 8)
        pen.t(L + 400, y, ln.fclass, 8)
        pen.t(L + 450, y, ln.nmfc, 8)
    if page == pages:
        y -= 16
        pen.t(L, y, f"TOTAL PCS: {b.total_pieces}   TOTAL WEIGHT: {wfmt(b.total_weight)} LBS", 8, True)
    pen.t(L, 50, f"Carrier: Harbor & Pine Freight   SCAC {b.carrier_code}", 8)


def draw_cplq(pen: Pen, b: Bol, lines, page, pages):
    L = 40
    y = PAGE_H - 42
    pen.t(L, y, "Copperleaf Logistics", 16, True)
    pen.t(L, y - 14, f"Bill of Lading  |  SCAC: {b.carrier_code}", 9)
    pen.t(400, y, f"B/L #: {b.bol_number}", 10, True)
    pen.t(400, y - 14, f"PRO Number: {b.pro_number}", 10)
    pen.t(400, y - 28, f"Page {page} of {pages}", 8)
    y -= 56
    pen.t(L, y, f"Ship Date: {b.ship_date:%d-%b-%Y}")
    y -= 22
    pen.t(L, y, "Ship From:", 9, True)
    for i, s in enumerate(party_lines(b.shipper)):
        pen.t(L + 70, y - 13 * i, s)
    y -= 48
    pen.t(L, y, "Deliver To:", 9, True)
    for i, s in enumerate(party_lines(b.consignee)):
        pen.t(L + 70, y - 13 * i, s)
    y -= 48
    term_txt = {"PREPAID": "Prepaid", "COLLECT": "Collect", "THIRD_PARTY": "Third Party"}[b.terms]
    pen.t(L, y, f"Freight Terms: {term_txt}")
    y -= 16
    for po in b.po_numbers:
        pen.t(L, y, f"Customer PO: {po}")
        y -= 13
    for r in b.ref_numbers:
        pen.t(L, y, f"Shipper Ref: {r}")
        y -= 13
    y -= 14
    heads(pen, L, y, [(0,"HU"),(28,"TYPE"),(62,"WT"),(105,"CLASS"),(140,"NMFC"),(200,"HAZ"),(230,"DESCRIPTION")])
    for ln in lines:
        y -= 13
        pen.t(L, y, str(ln.pieces), 8)
        pen.t(L + 28, y, PKG_PRINT["CPLQ"][ln.pkg], 8)
        pen.t(L + 62, y, wfmt(ln.weight), 8)
        pen.t(L + 105, y, ln.fclass, 8)
        pen.t(L + 140, y, ln.nmfc, 8)
        pen.t(L + 200, y, "YES" if ln.hazmat else "NO", 8)
        pen.t(L + 230, y, ln.desc, 8)
    if page == pages:
        y -= 16
        pen.t(L, y, f"Totals: {b.total_pieces} HU / {wfmt(b.total_weight)} lb", 8, True)


def draw_grcq(pen: Pen, b: Bol, lines, page, pages):
    L, R = 40, 310
    y = PAGE_H - 42
    pen.t(L, y, "GRANITE RIDGE CARRIERS", 14, True)
    pen.t(R + 90, y, f"SCAC {b.carrier_code}", 10, True)
    y -= 22
    pen.t(L, y, f"Bill of Lading Number: {b.bol_number}")
    pen.t(R, y, f"Tracking / PRO: {b.pro_number}")
    y -= 14
    pen.t(L, y, f"Date Shipped: {b.ship_date:%Y-%m-%d}")
    pen.t(R, y, f"Page {page} of {pages}")
    y -= 24
    # Side-by-side blocks: the hard case for text extraction order.
    pen.t(L, y, "ORIGIN", 9, True)
    pen.t(R, y, "DESTINATION", 9, True)
    for i, (a, c) in enumerate(zip(party_lines(b.shipper), party_lines(b.consignee))):
        pen.t(L, y - 13 * (i + 1), a)
        pen.t(R, y - 13 * (i + 1), c)
    y -= 66
    term_txt = {"PREPAID": "Prepaid", "COLLECT": "Collect", "THIRD_PARTY": "Third Party"}[b.terms]
    pen.t(L, y, f"Payment: {term_txt}")
    y -= 14
    pen.t(L, y, "Purchase Order(s): " + ", ".join(b.po_numbers))
    y -= 14
    pen.t(L, y, "Reference: " + (", ".join(b.ref_numbers) if b.ref_numbers else "NONE"))
    y -= 26
    heads(pen, L, y, [(0,"Line"),(35,"Pieces"),(75,"Package"),(125,"Weight"),(170,"Class"),(205,"NMFC"),(255,"HazMat"),(295,"Description")])
    for i, ln in enumerate(lines, 1):
        y -= 13
        pen.t(L, y, str(i), 8)
        pen.t(L + 35, y, str(ln.pieces), 8)
        pen.t(L + 75, y, PKG_PRINT["GRCQ"][ln.pkg], 8)
        pen.t(L + 125, y, wfmt(ln.weight), 8)
        pen.t(L + 170, y, ln.fclass, 8)
        pen.t(L + 205, y, ln.nmfc, 8)
        pen.t(L + 262, y, "Y" if ln.hazmat else "N", 8)
        pen.t(L + 295, y, ln.desc, 8)
    if page == pages:
        y -= 16
        pen.t(L, y, f"Total Pieces: {b.total_pieces}    Total Weight: {wfmt(b.total_weight)}", 8, True)
    pen.t(L, 50, f"Carrier: {b.carrier_name}", 8)


def draw_sbxq(pen: Pen, b: Bol, lines, page, pages):
    L = 40
    y = PAGE_H - 42
    pen.t(L, y, "SUNBELT EXPRESS FREIGHT", 14, True)
    pen.t(L, y - 14, f"SCAC: {b.carrier_code}", 8)
    pen.t(380, y, f"Freight Bill No. {b.pro_number}", 10, True)
    pen.t(380, y - 14, f"BOL: {b.bol_number}", 10)
    pen.t(380, y - 28, f"Page {page} of {pages}", 8)
    y -= 50
    pen.t(L, y, f"Date: {b.ship_date:%b} {b.ship_date.day}, {b.ship_date.year}")
    y -= 22
    pen.t(L, y, "FROM:", 9, True)
    for i, s in enumerate(party_lines(b.shipper)):
        pen.t(L, y - 13 * (i + 1), s)
    y -= 62
    pen.t(L, y, "TO:", 9, True)
    for i, s in enumerate(party_lines(b.consignee)):
        pen.t(L, y - 13 * (i + 1), s)
    y -= 62
    term_txt = {"PREPAID": "Prepaid", "COLLECT": "Collect", "THIRD_PARTY": "Bill To Third Party"}[b.terms]
    pen.t(L, y, f"Charges: {term_txt}")
    y -= 14
    for po in b.po_numbers:
        pen.t(L, y, f"P.O. Number: {po}")
        y -= 13
    for r in b.ref_numbers:
        pen.t(L, y, f"Load #: {r}")
        y -= 13
    y -= 14
    heads(pen, L, y, [(0,"Qty"),(28,"Unit"),(60,"Weight"),(105,"HM"),(125,"Commodity"),(370,"Class"),(410,"NMFC Item")])
    for ln in lines:
        y -= 13
        pen.t(L, y, str(ln.pieces), 8)
        pen.t(L + 28, y, PKG_PRINT["SBXQ"][ln.pkg], 8)
        pen.t(L + 60, y, wfmt(ln.weight), 8)
        pen.t(L + 105, y, "X" if ln.hazmat else "", 8)
        pen.t(L + 125, y, ln.desc, 8)
        pen.t(L + 370, y, ln.fclass, 8)
        pen.t(L + 410, y, ln.nmfc, 8)
    if page == pages:
        y -= 16
        pen.t(L, y, f"Total Handling Units: {b.total_pieces}   Total Weight: {wfmt(b.total_weight)}", 8, True)


def draw_twmq(pen: Pen, b: Bol, lines, page, pages):
    L = 40
    y = PAGE_H - 42
    pen.t(L, y, "Tidewater Motor Freight", 15, True)
    pen.t(L, y - 14, "Uniform Straight Bill of Lading", 9)
    pen.t(390, y, f"PRO: {b.pro_number}", 11, True)
    pen.t(390, y - 14, f"SCAC: {b.carrier_code}", 9)
    pen.t(390, y - 28, f"Pg {page}/{pages}", 8)
    y -= 50
    pen.t(L, y, f"Straight Bill of Lading No. {b.bol_number}")
    pen.t(330, y, f"Tendered: {b.ship_date:%m/%d/%y}")
    y -= 22
    pen.t(L, y, "Shipper Name & Address", 9, True)
    for i, s in enumerate(party_lines(b.shipper)):
        pen.t(L, y - 13 * (i + 1), s)
    y -= 62
    pen.t(L, y, "Consignee Name & Address", 9, True)
    for i, s in enumerate(party_lines(b.consignee)):
        pen.t(L, y - 13 * (i + 1), s)
    y -= 62
    pen.t(L, y, f"PPD {chk(b.terms == 'PREPAID')}   COL {chk(b.terms == 'COLLECT')}   "
                f"3RD {chk(b.terms == 'THIRD_PARTY')}")
    y -= 14
    for po in b.po_numbers:
        pen.t(L, y, f"Cust PO {po}")
        y -= 13
    for r in b.ref_numbers:
        pen.t(L, y, f"BOL Ref {r}")
        y -= 13
    y -= 14
    heads(pen, L, y, [(0,"No. of Units"),(52,"Kind of Package"),(125,"Description of Articles"),(320,"HM"),(345,"Weight"),(392,"Rate/Class"),(445,"NMFC")])
    for ln in lines:
        y -= 13
        pen.t(L, y, str(ln.pieces), 8)
        pen.t(L + 52, y, PKG_PRINT["TWMQ"][ln.pkg], 8)
        pen.t(L + 125, y, ln.desc, 8)
        pen.t(L + 320, y, "X" if ln.hazmat else "", 8)
        pen.t(L + 345, y, wfmt(ln.weight), 8)
        pen.t(L + 392, y, ln.fclass, 8)
        pen.t(L + 445, y, ln.nmfc, 8)
    if page == pages:
        y -= 16
        pen.t(L, y, f"TOTAL {b.total_pieces} UNITS  {wfmt(b.total_weight)} LBS", 8, True)


DRAW = {"VICS": draw_vics, "HPFQ": draw_hpfq, "CPLQ": draw_cplq,
        "GRCQ": draw_grcq, "SBXQ": draw_sbxq, "TWMQ": draw_twmq}

LINES_PER_PAGE = 6


def render_bols(bols: list[Bol]) -> bytes:
    """Render one or more BOLs into a single PDF; long BOLs spill onto extra pages."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter)
    c.setTitle("Synthetic bill of lading - fictional data")
    for b in bols:
        chunks = [b.lines[i:i + LINES_PER_PAGE] for i in range(0, len(b.lines), LINES_PER_PAGE)]
        for p, chunk in enumerate(chunks, 1):
            DRAW[b.layout](Pen(c), b, chunk, p, len(chunks))
            c.setFont("Helvetica-Oblique", 6)
            c.drawString(36, 20, "SYNTHETIC SAMPLE - FICTIONAL DATA - NOT A REAL SHIPPING DOCUMENT")
            c.showPage()
    c.save()
    return buf.getvalue()


# --------------------------------------------------------------------------
# Degradation: printed-and-scanned and phone-photo simulations
# --------------------------------------------------------------------------

def rasterize(pdf_bytes: bytes, dpi: int) -> list[Image.Image]:
    doc = pdfium.PdfDocument(pdf_bytes)
    return [page.render(scale=dpi / 72).to_pil().convert("RGB") for page in doc]


def scan_effect(img: Image.Image, rng: random.Random, quality: str) -> Image.Image:
    g = ImageOps.grayscale(img)
    angle = rng.uniform(-1.2, 1.2) if quality == "clean" else rng.uniform(-2.5, 2.5)
    g = g.rotate(angle, resample=Image.BICUBIC, expand=False, fillcolor=255)
    if quality == "poor":
        g = g.filter(ImageFilter.GaussianBlur(0.9))
    # speckle noise
    px = g.load()
    w, h = g.size
    for _ in range(int(w * h * (0.00015 if quality == "clean" else 0.0006))):
        px[rng.randrange(w), rng.randrange(h)] = rng.choice((0, 120, 255))
    if quality == "poor":  # faded toner
        g = g.point(lambda v: min(255, int(v * 0.75 + 70)))
    return g


def photo_effect(img: Image.Image, rng: random.Random) -> Image.Image:
    w, h = img.size
    # perspective: pull the top corners in a little
    dx = int(w * rng.uniform(0.02, 0.05))
    coeffs = _perspective_coeffs(
        [(dx, 0), (w - dx // 2, int(h * 0.01)), (w, h), (0, h)],
        [(0, 0), (w, 0), (w, h), (0, h)])
    img = img.transform((w, h), Image.PERSPECTIVE, coeffs, Image.BICUBIC, fillcolor=(200, 196, 188))
    img = img.rotate(rng.uniform(-3, 3), resample=Image.BICUBIC, fillcolor=(200, 196, 188))
    # uneven lighting: dark gradient from one side
    shade = Image.new("L", (w, h))
    d = ImageDraw.Draw(shade)
    for x in range(w):
        d.line([(x, 0), (x, h)], fill=int(70 * (x / w)))
    dark = Image.new("RGB", (w, h), (0, 0, 0))
    img = Image.composite(dark, img, shade)
    img = img.filter(ImageFilter.GaussianBlur(0.6))
    return img.resize((int(w * 0.8), int(h * 0.8)))


def _perspective_coeffs(src, dst):
    import numpy as np  # local import: only needed for photos

    a = []
    for (x, y), (u, v) in zip(dst, src):
        a.append([x, y, 1, 0, 0, 0, -u * x, -u * y])
        a.append([0, 0, 0, x, y, 1, -v * x, -v * y])
    A = np.array(a, dtype=float)
    B = np.array([c for p in src for c in p], dtype=float)
    return np.linalg.solve(A, B).tolist()


def images_to_pdf(images: list[Image.Image], path: Path, dpi: int):
    first, rest = images[0], images[1:]
    first.save(path, "PDF", resolution=dpi, save_all=True, append_images=rest)


# --------------------------------------------------------------------------
# Answer key
# --------------------------------------------------------------------------

HEADER_COLS = ["SampleFile", "DocIndex", "Variant", "CarrierCode", "BOLNumber", "PRONumber",
               "ShipDate", "ShipperName", "ShipperAddress", "ShipperCity", "ShipperState",
               "ShipperZip", "ConsigneeName", "ConsigneeAddress", "ConsigneeCity",
               "ConsigneeState", "ConsigneeZip", "CarrierName", "SCAC", "FreightTerms",
               "PONumbers", "RefNumbers", "TotalPieces", "TotalWeightLbs", "LineCount"]
LINE_COLS = ["SampleFile", "DocIndex", "BOLNumber", "LineNo", "Pieces", "PackageType",
             "Description", "WeightLbs", "FreightClass", "NMFC", "Hazmat"]


def header_row(b: Bol, variant: str) -> dict:
    return {
        "SampleFile": b.sample_file, "DocIndex": b.doc_index, "Variant": variant,
        "CarrierCode": b.carrier_code, "BOLNumber": b.bol_number, "PRONumber": b.pro_number,
        "ShipDate": b.ship_date.isoformat(),
        "ShipperName": b.shipper.name, "ShipperAddress": b.shipper.address,
        "ShipperCity": b.shipper.city, "ShipperState": b.shipper.state, "ShipperZip": b.shipper.zip,
        "ConsigneeName": b.consignee.name, "ConsigneeAddress": b.consignee.address,
        "ConsigneeCity": b.consignee.city, "ConsigneeState": b.consignee.state,
        "ConsigneeZip": b.consignee.zip, "CarrierName": b.carrier_name, "SCAC": b.carrier_code,
        "FreightTerms": b.terms, "PONumbers": ";".join(b.po_numbers),
        "RefNumbers": ";".join(b.ref_numbers), "TotalPieces": b.total_pieces,
        "TotalWeightLbs": b.total_weight, "LineCount": len(b.lines),
    }


def line_rows(b: Bol) -> list[dict]:
    return [{
        "SampleFile": b.sample_file, "DocIndex": b.doc_index, "BOLNumber": b.bol_number,
        "LineNo": i, "Pieces": l.pieces, "PackageType": l.pkg, "Description": l.desc,
        "WeightLbs": l.weight, "FreightClass": l.fclass, "NMFC": l.nmfc,
        "Hazmat": "Y" if l.hazmat else "N",
    } for i, l in enumerate(b.lines, 1)]


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--out", default=str(Path(__file__).resolve().parent.parent / "samples"))
    ap.add_argument("--count", type=int, default=36, help="single-BOL digital PDFs (default 36)")
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--base-date", default=dt.date.today().isoformat(),
                    help="ship dates fall 0-45 days before this date (YYYY-MM-DD)")
    args = ap.parse_args()

    rng = random.Random(args.seed)
    base = dt.date.fromisoformat(args.base_date)
    out = Path(args.out)
    dirs = {k: out / k for k in ("digital", "scanned", "photos", "multi")}
    for d in dirs.values():
        d.mkdir(parents=True, exist_ok=True)

    headers, lines = [], []
    carriers = list(CARRIERS)

    def record(b: Bol, variant: str):
        headers.append(header_row(b, variant))
        lines.extend(line_rows(b))

    # 1. Digital single-BOL PDFs, evenly spread across carriers
    digital: list[Bol] = []
    for i in range(args.count):
        b = make_bol(rng, carriers[i % len(carriers)], base)
        b.sample_file = f"digital/{b.carrier_code}_{i + 1:03d}.pdf"
        (out / b.sample_file).write_bytes(render_bols([b]))
        record(b, "digital")
        digital.append(b)

    # 2. Scanned copies: two per carrier, one clean and one poor
    for i, b in enumerate(digital[:12]):
        quality = "clean" if i < 6 else "poor"
        imgs = [scan_effect(p, rng, quality) for p in rasterize(render_bols([b]), 200)]
        sb = _copy(b, f"scanned/{b.carrier_code}_{i + 1:03d}_{quality}.pdf")
        images_to_pdf(imgs, out / sb.sample_file, 200)
        record(sb, f"scan-{quality}")

    # 3. Phone photos: JPG, plus HEIC when pillow-heif is installed
    for i, b in enumerate(digital[12:18]):
        img = photo_effect(rasterize(render_bols([b]), 220)[0], rng)
        ext = "heic" if (HEIC_OK and i % 3 == 2) else "jpg"
        pb = _copy(b, f"photos/{b.carrier_code}_{i + 13:03d}.{ext}")
        if ext == "heic":
            img.save(out / pb.sample_file, format="HEIF", quality=85)
        else:
            img.save(out / pb.sample_file, "JPEG", quality=82)
        record(pb, f"photo-{ext}")

    # 4a. Batch PDF: three different BOLs in one file
    batch = [make_bol(rng, c, base) for c in ("HPFQ", "SBXQ", "LKCQ")]
    for j, b in enumerate(batch, 1):
        b.sample_file, b.doc_index = "multi/batch_3_bols.pdf", j
        record(b, "multi-digital")
    (out / "multi/batch_3_bols.pdf").write_bytes(render_bols(batch))

    # 4b. One BOL that runs onto a second page (continuation, not a new doc)
    long_b = make_bol(rng, "CPLQ", base, n_lines=9)
    long_b.sample_file = "multi/one_bol_two_pages.pdf"
    (out / long_b.sample_file).write_bytes(render_bols([long_b]))
    record(long_b, "multi-continuation")

    # 4c. Scanned batch: two BOLs, image-only
    sbatch = [make_bol(rng, c, base) for c in ("TWMQ", "GRCQ")]
    imgs = [scan_effect(p, rng, "clean") for p in rasterize(render_bols(sbatch), 200)]
    for j, b in enumerate(sbatch, 1):
        b.sample_file, b.doc_index = "multi/scanned_batch_2_bols.pdf", j
        record(b, "multi-scan")
    images_to_pdf(imgs, out / "multi/scanned_batch_2_bols.pdf", 200)

    with open(out / "answer_key_headers.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, HEADER_COLS)
        w.writeheader()
        w.writerows(headers)
    with open(out / "answer_key_lines.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, LINE_COLS)
        w.writeheader()
        w.writerows(lines)
    print(f"Wrote {len(headers)} BOL records and {len(lines)} line items to {out}")


def _copy(b: Bol, sample_file: str) -> Bol:
    import copy

    nb = copy.copy(b)
    nb.sample_file, nb.doc_index = sample_file, 1
    return nb


if __name__ == "__main__":
    main()
