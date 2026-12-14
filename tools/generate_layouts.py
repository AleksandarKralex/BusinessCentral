#!/usr/bin/env python3
"""Generate the starting Word layouts (.docx) for the Kralex Documents reports.

The dataset (labels, columns, data items) is read straight from the AL report
files, so the layout's custom XML part always matches the report.  The body of
each layout is described below with a few small helpers (paragraphs, tables,
repeating rows) whose fields are Word content controls bound to the dataset.

After generation the .docx files can be opened and restyled freely in Word
(Developer tab > XML Mapping Pane shows the fields).  Re-running this script
overwrites the layouts, so once someone edits a layout by hand, stop running
the script for that layout.

Usage:  python3 tools/generate_layouts.py
"""

from __future__ import annotations

import re
import sys
import uuid
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
APP = ROOT / "KralexDocuments"

# --------------------------------------------------------------------------
# Reading the AL report
# --------------------------------------------------------------------------


@dataclass
class DataItem:
    name: str
    columns: list[str] = field(default_factory=list)
    children: list["DataItem"] = field(default_factory=list)


@dataclass
class ReportDef:
    report_id: int
    name: str
    labels: list[str]
    root: DataItem

    @property
    def namespace(self) -> str:
        safe = re.sub(r"[^A-Za-z0-9_]", "_", self.name)
        return f"urn:microsoft-dynamics-nav/reports/{safe}/{self.report_id}/"

    @property
    def tag(self) -> str:
        safe = re.sub(r"[^A-Za-z0-9_]", "_", self.name)
        return f"#Nav: {safe}/{self.report_id}"


def parse_report(path: Path) -> ReportDef:
    text = path.read_text(encoding="utf-8-sig")
    m = re.search(r'^report\s+(\d+)\s+"([^"]+)"', text, re.M)
    if not m:
        raise SystemExit(f"No report header in {path}")
    report_id, name = int(m.group(1)), m.group(2)

    labels_block = re.search(r"^\s*labels\s*\{(.*?)^\s*\}", text, re.M | re.S)
    labels = re.findall(r"^\s*(\w+)\s*=", labels_block.group(1), re.M) if labels_block else []

    # Walk the dataset block, tracking data item nesting by brace depth.
    ds_start = re.search(r"^\s*dataset\s*\{", text, re.M).end()
    depth = 1
    stack: list[tuple[DataItem, int]] = []
    roots: list[DataItem] = []
    i = ds_start
    token = re.compile(r'dataitem\((\w+);|column\((\w+);|\{|\}|\'(?:[^\']|\'\')*\'')
    pending: DataItem | None = None
    while depth > 0:
        t = token.search(text, i)
        if not t:
            break
        i = t.end()
        if t.group(1):
            pending = DataItem(t.group(1))
        elif t.group(2):
            stack[-1][0].columns.append(t.group(2))
        elif t.group(0) == "{":
            depth += 1
            if pending is not None:
                if stack:
                    stack[-1][0].children.append(pending)
                else:
                    roots.append(pending)
                stack.append((pending, depth))
                pending = None
        elif t.group(0) == "}":
            if stack and stack[-1][1] == depth:
                stack.pop()
            depth -= 1
    if len(roots) != 1:
        raise SystemExit(f"Expected exactly one top-level data item in {path}")
    return ReportDef(report_id, name, labels, roots[0])


# --------------------------------------------------------------------------
# Custom XML part (dataset schema)
# --------------------------------------------------------------------------


def dataset_xml(rep: ReportDef) -> str:
    out = ['<?xml version="1.0" encoding="utf-8"?>', f'<NavWordReportXmlPart xmlns="{rep.namespace}">']
    if rep.labels:
        out.append("  <Labels>")
        out += [f"    <{n}>{n}</{n}>" for n in rep.labels]
        out.append("  </Labels>")

    def emit(item: DataItem, indent: int) -> None:
        pad = "  " * indent
        out.append(f"{pad}<{item.name}>")
        out.extend(f"{pad}  <{c}>{c}</{c}>" for c in item.columns)
        for child in item.children:
            emit(child, indent + 1)
        out.append(f"{pad}</{item.name}>")

    emit(rep.root, 1)
    out.append("</NavWordReportXmlPart>")
    return "\n".join(out)


# --------------------------------------------------------------------------
# WordprocessingML helpers
# --------------------------------------------------------------------------

W_NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
    'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'mc:Ignorable="w14 w15"'
)

PAGE_WIDTH = 10466  # A4 width minus margins, in twips


class Builder:
    def __init__(self, rep: ReportDef, store_id: str):
        self.rep = rep
        self.store_id = store_id
        self._id = 1000
        self.known = self._paths()

    def _paths(self) -> dict[str, str]:
        """Map short names to xpath steps: 'Lbl:X', 'Header:X', 'Line:X'."""
        paths: dict[str, str] = {}
        for lbl in self.rep.labels:
            paths[f"Lbl:{lbl}"] = f"/ns0:NavWordReportXmlPart[1]/ns0:Labels[1]/ns0:{lbl}[1]"

        def walk(item: DataItem, prefix: str) -> None:
            base = f"{prefix}/ns0:{item.name}[1]"
            for c in item.columns:
                paths[f"{item.name}:{c}"] = f"{base}/ns0:{c}[1]"
            paths[f"{item.name}:@repeat"] = f"{prefix}/ns0:{item.name}"
            for child in item.children:
                walk(child, base)

        walk(self.rep.root, "/ns0:NavWordReportXmlPart[1]")
        return paths

    def next_id(self) -> int:
        self._id += 1
        return self._id

    def binding(self, xpath: str, element: str = "w:dataBinding") -> str:
        return (
            f"<{element} w:prefixMappings=\"xmlns:ns0='{self.rep.namespace}'\" "
            f'w:xpath="{xpath}" w:storeItemID="{self.store_id}"/>'
        )

    # Inline content: a list of strings (plain text) or Field objects.
    def run(self, text: str, bold=False, size=None, color=None) -> str:
        rpr = run_props(bold, size, color)
        return f'<w:r>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'

    def field(self, key: str, bold=False, size=None, color=None) -> str:
        if key not in self.known:
            raise SystemExit(f"{self.rep.name}: unknown field {key}")
        xpath = self.known[key]
        alias = "#Nav: /" + key.replace(":", "/") if not key.startswith("Lbl:") else "#Nav: /Labels/" + key[4:]
        rpr = run_props(bold, size, color)
        return (
            "<w:sdt><w:sdtPr>"
            f"{rpr}<w:alias w:val=\"{escape(alias)}\"/><w:tag w:val=\"{escape(self.rep.tag)}\"/>"
            f"<w:id w:val=\"{self.next_id()}\"/>{self.binding(xpath)}<w:text/></w:sdtPr>"
            f"<w:sdtContent><w:r>{rpr}<w:t>{escape(key.split(':', 1)[1])}</w:t></w:r></w:sdtContent></w:sdt>"
        )

    def inline(self, parts, bold=False, size=None, color=None) -> str:
        out = []
        for p in parts:
            if isinstance(p, F):
                out.append(self.field(p.key, bold or p.bold, size or p.size, color))
            else:
                out.append(self.run(p, bold, size, color))
        return "".join(out)

    def para(self, parts, align=None, bold=False, size=None, color=None, space_after=40, keep_next=False) -> str:
        ppr = f'<w:spacing w:before="0" w:after="{space_after}"/>'
        if keep_next:
            ppr = "<w:keepNext/>" + ppr
        if align:
            ppr += f'<w:jc w:val="{align}"/>'
        return f"<w:p><w:pPr>{ppr}</w:pPr>{self.inline(parts, bold, size, color)}</w:p>"

    def cell(self, width: int, paras: list[str], shade=None, borders=True, gridspan=1) -> str:
        tcpr = f'<w:tcW w:w="{width}" w:type="dxa"/>'
        if gridspan > 1:
            tcpr += f'<w:gridSpan w:val="{gridspan}"/>'
        if not borders:
            tcpr += "<w:tcBorders>" + "".join(f'<w:{s} w:val="nil"/>' for s in ("top", "left", "bottom", "right")) + "</w:tcBorders>"
        if shade:
            tcpr += f'<w:shd w:val="clear" w:color="auto" w:fill="{shade}"/>'
        body = "".join(paras) or "<w:p/>"
        return f"<w:tc><w:tcPr>{tcpr}</w:tcPr>{body}</w:tc>"

    def row(self, cells: list[str], header=False, cant_split=True) -> str:
        trpr = ""
        if header:
            trpr += "<w:tblHeader/>"
        if cant_split:
            trpr += "<w:cantSplit/>"
        return f"<w:tr><w:trPr>{trpr}</w:trPr>{''.join(cells)}</w:tr>"

    def repeating_row(self, dataitem: str, row_xml: str) -> str:
        xpath = self.known[f"{dataitem}:@repeat"]
        return (
            "<w:sdt><w:sdtPr>"
            f'<w:alias w:val="#Nav: /{self._repeat_alias(dataitem)}"/><w:tag w:val="{escape(self.rep.tag)}"/>'
            f'<w:id w:val="{self.next_id()}"/>{self.binding(xpath, "w15:dataBinding")}<w15:repeatingSection/>'
            "</w:sdtPr><w:sdtContent>"
            f'<w:sdt><w:sdtPr><w:id w:val="{self.next_id()}"/><w15:repeatingSectionItem/></w:sdtPr>'
            f"<w:sdtContent>{row_xml}</w:sdtContent></w:sdt>"
            "</w:sdtContent></w:sdt>"
        )

    def _repeat_alias(self, dataitem: str) -> str:
        xpath = self.known[f"{dataitem}:@repeat"]
        return "/".join(re.sub(r"\[1\]$", "", s.split(":", 1)[1]) for s in xpath.split("/")[2:])

    def table(self, widths: list[int], rows: list[str], borders=True) -> str:
        grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
        if borders:
            b = "".join(
                f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>'
                for s in ("top", "left", "bottom", "right", "insideH", "insideV")
            )
        else:
            b = "".join(f'<w:{s} w:val="nil"/>' for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
        tblpr = (
            f'<w:tblW w:w="{sum(widths)}" w:type="dxa"/><w:tblBorders>{b}</w:tblBorders>'
            '<w:tblLayout w:type="fixed"/>'
            '<w:tblCellMar><w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar>'
        )
        return f"<w:tbl><w:tblPr>{tblpr}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{''.join(rows)}</w:tbl>"


@dataclass
class F:
    """A bound field in inline content: F('Header:DocumentNo') or F('Lbl:TitleLbl')."""

    key: str
    bold: bool = False
    size: int | None = None


def run_props(bold=False, size=None, color=None) -> str:
    p = ""
    if bold:
        p += "<w:b/>"
    if color:
        p += f'<w:color w:val="{color}"/>'
    if size:
        p += f'<w:sz w:val="{size * 2}"/><w:szCs w:val="{size * 2}"/>'
    return f"<w:rPr>{p}</w:rPr>" if p else ""


GREY = "F2F2F2"
ACCENT = "1F4E79"


# --------------------------------------------------------------------------
# Shared blocks
# --------------------------------------------------------------------------


def title_block(b: Builder, number_label: str, number_field: str, date_label: str, date_field: str) -> str:
    """Company on the left, document title and number on the right."""
    left = [
        b.para([F("Header:CompanyName", bold=True, size=12)]),
        *[b.para([F(f"Header:CompanyAddress{i}")], space_after=0) for i in range(2, 6)],
        b.para([F("Lbl:VATRegNoLbl"), ": ", F("Header:CompanyVATRegNo")], space_after=0),
        b.para([F("Lbl:RegistrationNoLbl"), ": ", F("Header:CompanyRegistrationNo")], space_after=0),
    ]
    right = [
        b.para([F("Lbl:DocumentTitleLbl")], align="right", bold=True, size=16, color=ACCENT, space_after=120),
        b.para([F(f"Lbl:{number_label}"), ": ", F(f"Header:{number_field}", bold=True)], align="right", space_after=0),
        b.para([F(f"Lbl:{date_label}"), ": ", F(f"Header:{date_field}")], align="right", space_after=0),
    ]
    return b.table([5800, 4666], [b.row([b.cell(5800, left, borders=False), b.cell(4666, right, borders=False)])], borders=False)


def party_block(b: Builder, title_lbl: str, prefix: str, lines: int = 6, extra: list[str] | None = None) -> list[str]:
    paras = [b.para([F(f"Lbl:{title_lbl}")], bold=True, color=ACCENT)]
    paras += [b.para([F(f"Header:{prefix}{i}")], space_after=0) for i in range(1, lines + 1)]
    paras += extra or []
    return paras


def spacer(b: Builder, after=120) -> str:
    return f'<w:p><w:pPr><w:spacing w:before="0" w:after="{after}"/></w:pPr></w:p>'


def lines_table(b: Builder, cols: list[tuple[str, str, int, str | None]], dataitem="Line") -> str:
    """cols: (label name, column name, width, alignment)."""
    widths = [c[2] for c in cols]
    head = b.row(
        [b.cell(w, [b.para([F(f"Lbl:{lbl}")], bold=True, align=al, space_after=0)], shade=GREY) for lbl, _, w, al in cols],
        header=True,
    )
    body = b.row([b.cell(w, [b.para([F(f"{dataitem}:{col}")], align=al, space_after=0)]) for _, col, w, al in cols])
    return b.table(widths, [head, b.repeating_row(dataitem, body)])


# --------------------------------------------------------------------------
# Layouts
# --------------------------------------------------------------------------


def delivery_note_body(b: Builder) -> str:
    parts = [title_block(b, "DocumentNoLbl", "DocumentNo", "PostingDateLbl", "PostingDate"), spacer(b)]

    supplier_extra = [
        b.para([F("Lbl:PhoneLbl"), ": ", F("Header:CompanyPhoneNo")], space_after=0),
        b.para([F("Lbl:EMailLbl"), ": ", F("Header:CompanyEMail")], space_after=0),
    ]
    customer = party_block(b, "CustomerLbl", "SellToAddress", 6, [
        b.para([F("Lbl:CustomerNoLbl"), ": ", F("Header:CustomerNo")], space_after=0),
        b.para([F("Lbl:VATRegNoLbl"), ": ", F("Header:CustomerVATRegNo")], space_after=0),
    ])
    ship_to = party_block(b, "ShipToLbl", "ShipToAddress", 6)
    parts.append(b.table([3488, 3489, 3489], [b.row([
        b.cell(3488, [b.para([F("Lbl:SupplierLbl")], bold=True, color=ACCENT), *[b.para([F(f"Header:CompanyAddress{i}")], space_after=0) for i in range(1, 6)], *supplier_extra]),
        b.cell(3489, customer),
        b.cell(3489, ship_to),
    ])]))
    parts.append(spacer(b))

    info = [
        ("ShipmentDateLbl", "ShipmentDate"), ("OrderNoLbl", "OrderNo"), ("ExternalDocumentNoLbl", "ExternalDocumentNo"),
        ("ShipmentMethodLbl", "ShipmentMethodDescription"), ("ShippingAgentLbl", "ShippingAgentName"),
    ]
    parts.append(b.table([2093] * 5, [
        b.row([b.cell(2093, [b.para([F(f"Lbl:{l}")], bold=True, space_after=0)], shade=GREY) for l, _ in info]),
        b.row([b.cell(2093, [b.para([F(f"Header:{c}")], space_after=0)]) for _, c in info]),
    ]))
    parts.append(spacer(b))

    parts.append(lines_table(b, [
        ("ItemNoLbl", "ItemNo", 1200, None),
        ("DescriptionLbl", "Description", 3166, None),
        ("LotNoLbl", "LotNo", 1300, None),
        ("ExpirationDateLbl", "ExpirationDate", 1100, "center"),
        ("QuantityLbl", "Quantity", 1000, "right"),
        ("UnitOfMeasureLbl", "UnitOfMeasure", 700, "center"),
        ("NetWeightLbl", "NetWeight", 1000, "right"),
        ("GrossWeightLbl", "GrossWeight", 1000, "right"),
    ]))
    parts.append(b.table([8466, 1000, 1000], [b.row([
        b.cell(8466, [b.para([F("Lbl:TotalLbl")], bold=True, align="right", space_after=0)], shade=GREY),
        b.cell(1000, [b.para([F("Header:TotalNetWeight")], bold=True, align="right", space_after=0)], shade=GREY),
        b.cell(1000, [b.para([F("Header:TotalGrossWeight")], bold=True, align="right", space_after=0)], shade=GREY),
    ])]))
    parts.append(spacer(b, 240))

    def sign_cell(title: str, rows: list[str]) -> str:
        paras = [b.para([F(f"Lbl:{title}")], bold=True, color=ACCENT)]
        paras += [b.para([F(f"Lbl:{r}"), ": ______________________"], space_after=120) for r in rows]
        return b.cell(3488, paras)

    parts.append(b.table([3488, 3489, 3489], [b.row([
        sign_cell("IssuedByLbl", ["SignatureLbl"]),
        sign_cell("DelegateLbl", ["IdentityDocumentLbl", "VehicleNoLbl", "SignatureLbl"]),
        sign_cell("ReceivedByLbl", ["SignatureLbl"]),
    ])]))
    return "".join(parts)


def invoice_body(b: Builder) -> str:
    parts = [title_block(b, "DocumentNoLbl", "DocumentNo", "PostingDateLbl", "PostingDate"), spacer(b)]

    supplier = [b.para([F("Lbl:SupplierLbl")], bold=True, color=ACCENT)]
    supplier += [b.para([F(f"Header:CompanyAddress{i}")], space_after=0) for i in range(1, 6)]
    supplier += [
        b.para([F("Lbl:BankLbl"), ": ", F("Header:CompanyBankName")], space_after=0),
        b.para([F("Lbl:IBANLbl"), ": ", F("Header:CompanyIBAN")], space_after=0),
        b.para([F("Lbl:SWIFTLbl"), ": ", F("Header:CompanySWIFT")], space_after=0),
    ]
    customer = party_block(b, "CustomerLbl", "BillToAddress", 6, [
        b.para([F("Lbl:CustomerNoLbl"), ": ", F("Header:CustomerNo")], space_after=0),
        b.para([F("Lbl:VATRegNoLbl"), ": ", F("Header:CustomerVATRegNo")], space_after=0),
    ])
    ship_to = party_block(b, "ShipToLbl", "ShipToAddress", 6)
    parts.append(b.table([3488, 3489, 3489], [b.row([b.cell(3488, supplier), b.cell(3489, customer), b.cell(3489, ship_to)])]))
    parts.append(spacer(b))

    info = [
        ("DueDateLbl", "DueDate"), ("ShipmentDateLbl", "ShipmentDate"), ("OrderNoLbl", "OrderNo"),
        ("ExternalDocumentNoLbl", "ExternalDocumentNo"), ("PaymentTermsLbl", "PaymentTermsDescription"),
        ("CurrencyLbl", "CurrencyCode"),
    ]
    w = PAGE_WIDTH // len(info)
    parts.append(b.table([w] * len(info), [
        b.row([b.cell(w, [b.para([F(f"Lbl:{l}")], bold=True, space_after=0)], shade=GREY) for l, _ in info]),
        b.row([b.cell(w, [b.para([F(f"Header:{c}")], space_after=0)]) for _, c in info]),
    ]))
    parts.append(spacer(b))

    parts.append(lines_table(b, [
        ("ItemNoLbl", "ItemNo", 1150, None),
        ("DescriptionLbl", "Description", 3416, None),
        ("QuantityLbl", "Quantity", 1000, "right"),
        ("UnitOfMeasureLbl", "UnitOfMeasure", 700, "center"),
        ("UnitPriceLbl", "UnitPrice", 1200, "right"),
        ("LineDiscountLbl", "LineDiscountPct", 700, "right"),
        ("VATPctLbl", "VATPct", 700, "right"),
        ("LineAmountLbl", "LineAmountExclVAT", 1600, "right"),
    ]))
    parts.append(spacer(b))

    # VAT specification (left) and totals (right)
    vat = b.table([1300, 700, 1400, 1400], [
        b.row([b.cell(4800, [b.para([F("Lbl:VATSpecificationLbl")], bold=True, color=ACCENT, space_after=0)], borders=False, gridspan=4)]),
        b.row([b.cell(wd, [b.para([F(f"Lbl:{l}")], bold=True, align=al, space_after=0)], shade=GREY) for l, wd, al in (
            ("VATIdentifierLbl", 1300, None), ("VATPctLbl", 700, "right"), ("VATBaseLbl", 1400, "right"), ("VATAmountLbl", 1400, "right"))], header=True),
        b.repeating_row("VATBreakdown", b.row([b.cell(wd, [b.para([F(f"VATBreakdown:{c}")], align=al, space_after=0)]) for c, wd, al in (
            ("VATIdentifier", 1300, None), ("VATBreakdownPct", 700, "right"), ("VATBase", 1400, "right"), ("VATAmount", 1400, "right"))])),
    ])
    totals = b.table([2466, 1600], [
        b.row([b.cell(2466, [b.para([F("Lbl:TotalExclVATLbl")], space_after=0)]), b.cell(1600, [b.para([F("Header:TotalAmountExclVAT")], align="right", space_after=0)])]),
        b.row([b.cell(2466, [b.para([F("Lbl:TotalVATLbl")], space_after=0)]), b.cell(1600, [b.para([F("Header:TotalVATAmount")], align="right", space_after=0)])]),
        b.row([
            b.cell(2466, [b.para([F("Lbl:TotalInclVATLbl")], bold=True, space_after=0)], shade=GREY),
            b.cell(1600, [b.para([F("Header:TotalAmountInclVAT"), " ", F("Header:CurrencyCode")], bold=True, align="right", space_after=0)], shade=GREY),
        ]),
    ])
    parts.append(b.table([5800, 600, 4066], [b.row([
        b.cell(5800, [vat, "<w:p/>"], borders=False),
        b.cell(600, [], borders=False),
        b.cell(4066, [totals, "<w:p/>"], borders=False),
    ])], borders=False))
    parts.append(spacer(b, 240))
    parts.append(b.para([F("Lbl:PaymentMethodLbl"), ": ", F("Header:PaymentMethodDescription"), "    ",
                         F("Lbl:ShipmentMethodLbl"), ": ", F("Header:ShipmentMethodDescription")]))
    parts.append(b.para([F("Lbl:ThankYouLbl")], align="center", color="595959"))
    return "".join(parts)


def declaration_body(b: Builder) -> str:
    parts = [title_block(b, "DeclarationNoLbl", "DeclarationNo", "DateLbl", "DeclarationDate"), spacer(b)]

    manufacturer = [b.para([F("Lbl:ManufacturerLbl")], bold=True, color=ACCENT)]
    manufacturer += [b.para([F(f"Header:CompanyAddress{i}")], space_after=0) for i in range(1, 6)]
    manufacturer += [
        b.para([F("Lbl:VATRegNoLbl"), ": ", F("Header:CompanyVATRegNo")], space_after=0),
        b.para([F("Lbl:RegistrationNoLbl"), ": ", F("Header:CompanyRegistrationNo")], space_after=0),
    ]
    customer = party_block(b, "CustomerLbl", "SellToAddress", 6)
    parts.append(b.table([5233, 5233], [b.row([b.cell(5233, manufacturer), b.cell(5233, customer)])]))
    parts.append(spacer(b))

    info = [("DeliveryNoteNoLbl", "DeliveryNoteNo"), ("OrderNoLbl", "OrderNo"), ("ExternalDocumentNoLbl", "ExternalDocumentNo")]
    w = PAGE_WIDTH // 3
    parts.append(b.table([w] * 3, [
        b.row([b.cell(w, [b.para([F(f"Lbl:{l}")], bold=True, space_after=0)], shade=GREY) for l, _ in info]),
        b.row([b.cell(w, [b.para([F(f"Header:{c}")], space_after=0)]) for _, c in info]),
    ]))
    parts.append(spacer(b, 200))

    parts.append(b.para([F("Lbl:IntroLbl")], space_after=120))
    for s in ("Statement1Lbl", "Statement2Lbl", "Statement3Lbl"):
        parts.append(
            '<w:p><w:pPr><w:spacing w:before="0" w:after="80"/><w:ind w:left="360" w:hanging="240"/></w:pPr>'
            + b.run("• ") + b.inline([F(f"Lbl:{s}")]) + "</w:p>"
        )
    parts.append(spacer(b, 160))

    parts.append(lines_table(b, [
        ("ItemNoLbl", "ItemNo", 1300, None),
        ("DescriptionLbl", "Description", 4066, None),
        ("LotNoLbl", "LotNo", 1600, None),
        ("ExpirationDateLbl", "ExpirationDate", 1300, "center"),
        ("QuantityLbl", "Quantity", 1300, "right"),
        ("UnitOfMeasureLbl", "UnitOfMeasure", 900, "center"),
    ]))
    parts.append(spacer(b, 360))

    left = [
        b.para([F("Lbl:PlaceDateLbl")], bold=True),
        b.para([F("Header:CompanyCity"), ", ", F("Header:DeclarationDate")]),
    ]
    right = [
        b.para([F("Lbl:SignedForLbl"), " ", F("Header:CompanyName")], bold=True),
        b.para([F("Lbl:NamePositionLbl"), ": ______________________"], space_after=200),
        b.para([F("Lbl:SignatureLbl"), ": ______________________"]),
    ]
    parts.append(b.table([5233, 5233], [b.row([b.cell(5233, left, borders=False), b.cell(5233, right, borders=False)])], borders=False))
    return "".join(parts)


# --------------------------------------------------------------------------
# Package
# --------------------------------------------------------------------------

STYLES = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {W_NS}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:cs="Segoe UI" w:eastAsia="Segoe UI"/>
<w:sz w:val="17"/><w:szCs w:val="17"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="40" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>
<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
</w:styles>"""

SETTINGS = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings {W_NS}><w:defaultTabStop w:val="708"/><w:characterSpacingControl w:val="doNotCompress"/>
<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>"""

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>"""

ITEM_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/>
</Relationships>"""

FOOTER = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr {W_NS}><w:p><w:pPr><w:jc w:val="right"/></w:pPr>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:t>1</w:t></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:t xml:space="preserve"> / </w:t></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:t>1</w:t></w:r>
<w:r><w:rPr><w:color w:val="808080"/><w:sz w:val="14"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>
</w:p></w:ftr>"""


def write_docx(rep: ReportDef, body_fn, out: Path) -> None:
    # Stable GUID per report, so regenerating does not churn the file needlessly.
    store_id = "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, rep.namespace)).upper() + "}"
    b = Builder(rep, store_id)
    body = body_fn(b)
    sect = (
        '<w:sectPr><w:footerReference w:type="default" r:id="rId4"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr>'
    )
    document = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document {W_NS}><w:body>{body}<w:p/>{sect}</w:body></w:document>'
    item_props = (
        '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
        f'<ds:datastoreItem ds:itemID="{store_id}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
        f'<ds:schemaRefs><ds:schemaRef ds:uri="{rep.namespace}"/></ds:schemaRefs></ds:datastoreItem>'
    )
    core = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{escape(rep.name)}</dc:title><dc:creator>Kralex Food</dc:creator></cp:coreProperties>"
    )
    app = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>Microsoft Office Word</Application></Properties>"
    )
    files = {
        "[Content_Types].xml": CONTENT_TYPES,
        "_rels/.rels": ROOT_RELS,
        "word/document.xml": document,
        "word/_rels/document.xml.rels": DOC_RELS,
        "word/styles.xml": STYLES,
        "word/settings.xml": SETTINGS,
        "word/footer1.xml": FOOTER,
        "customXml/item1.xml": dataset_xml(rep),
        "customXml/itemProps1.xml": item_props,
        "customXml/_rels/item1.xml.rels": ITEM_RELS,
        "docProps/core.xml": core,
        "docProps/app.xml": app,
    }
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, content in files.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, content.encode("utf-8"))
    print(f"wrote {out.name}  ({len(b.known)} bindable fields)")


LAYOUTS = [
    ("src/Report/KRXDeliveryNote.Report.al", delivery_note_body, "src/Layout/KRXDeliveryNote.docx"),
    ("src/Report/KRXSalesInvoice.Report.al", invoice_body, "src/Layout/KRXSalesInvoice.docx"),
    ("src/Report/KRXDeclarationofConformity.Report.al", declaration_body, "src/Layout/KRXDeclConformity.docx"),
]


def main() -> int:
    for al, body_fn, out in LAYOUTS:
        write_docx(parse_report(APP / al), body_fn, APP / out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
