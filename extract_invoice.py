"""Extract seller, buyer, invoice dates, and billed amounts from an invoice PDF.

Labeled fields win. Draft stamps, PO dates, print dates, written-off balances,
and tariff samples that "do not apply" are left out of the workbook.
"""

from __future__ import annotations

import argparse
import re
from datetime import datetime, date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DATE_TOKEN = (
    r"(?:[A-Z][a-z]+ \d{1,2}, \d{4}"
    r"|\d{1,2} [A-Z][a-z]{2,9} \d{4}"
    r"|\d{4}-\d{2}-\d{2}"
    r"|\d{1,2}/\d{1,2}/\d{4})"
)
COMPANY = (
    r"[A-Z][A-Za-z0-9&.'-]*(?:[ ]+[A-Z][A-Za-z0-9&.'-]*)*"
    r"[ ]+(?:LLC|L\.L\.C\.|Inc\.|Ltd\.|Corp\.|Corporation|Co\.)"
)
MONEY = r"\$(\d{1,3}(?:,\d{3})*\.\d{2})"
SKIP_LINE = re.compile(r"does not apply|written off|not billed|void|superseded", re.I)

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
CELL_FONT = Font(name="Calibri", size=11)
THIN = Border(
    left=Side(style="thin", color="D9E2F3"),
    right=Side(style="thin", color="D9E2F3"),
    top=Side(style="thin", color="D9E2F3"),
    bottom=Side(style="thin", color="D9E2F3"),
)
ZEBRA = PatternFill("solid", fgColor="F7F9FC")


def _money(raw: str) -> Decimal:
    return Decimal(raw.replace(",", "")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _parse_date(raw: str) -> date:
    cleaned = raw.strip().replace(",", "")
    for fmt in ("%B %d %Y", "%d %B %Y", "%d %b %Y", "%b %d %Y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Unrecognized date: {raw!r}")


def _search(pattern: str, text: str, label: str) -> re.Match:
    match = re.search(pattern, text, flags=re.I)
    if not match:
        raise ValueError(f"Could not find {label} in the invoice text")
    return match


def _keep_level_object(obj: dict) -> bool:
    """Drop diagonal stamps. Their glyphs share baselines with real lines and
    would otherwise be spliced into companies, dates, and amounts."""
    matrix = obj.get("matrix") or (1, 0, 0, 1, 0, 0)
    return abs(matrix[1]) < 0.05 and abs(matrix[2]) < 0.05


def _read_pdf(pdf_path: Path) -> tuple[str, list]:
    pages_text = []
    tables = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page = page.filter(_keep_level_object)
            pages_text.append(page.extract_text() or "")
            tables.extend(page.extract_tables() or [])
    return "\n".join(pages_text), tables


def _line_items_from_tables(tables: list) -> list[dict]:
    items = []
    for table in tables:
        if not table or not table[0]:
            continue
        header = [re.sub(r"\s+", " ", (cell or "").strip().lower()) for cell in table[0]]
        wanted = {"description": None, "qty": None, "rate": None, "amount": None}
        aliases = {
            "description": ("description", "item"),
            "qty": ("qty", "quantity"),
            "rate": ("rate", "unit price", "price"),
            "amount": ("amount", "line amount", "ext"),
        }
        for key, names in aliases.items():
            for index, name in enumerate(header):
                if name in names:
                    wanted[key] = index
                    break
        if any(index is None for index in wanted.values()):
            continue
        for row in table[1:]:
            if not row or not any(row):
                continue
            description = (row[wanted["description"]] or "").strip()
            if not description or SKIP_LINE.search(description):
                continue
            qty_raw = (row[wanted["qty"]] or "").strip()
            rate_raw = (row[wanted["rate"]] or "").strip()
            amount_raw = (row[wanted["amount"]] or "").strip()
            if not re.fullmatch(r"\d+", qty_raw):
                continue
            if not re.fullmatch(r"\$?\d{1,3}(?:,\d{3})*\.\d{2}", rate_raw):
                continue
            if not re.fullmatch(r"\$?\d{1,3}(?:,\d{3})*\.\d{2}", amount_raw):
                continue
            items.append(
                {
                    "description": description,
                    "quantity": int(qty_raw),
                    "unit_price": _money(rate_raw.replace("$", "")),
                    "amount": _money(amount_raw.replace("$", "")),
                }
            )
    return items


def _line_items_from_text(text: str) -> list[dict]:
    pattern = re.compile(
        r"^(?P<desc>[A-Za-z].+?)\s+(?P<qty>\d+)\s+"
        r"\$(?P<rate>\d{1,3}(?:,\d{3})*\.\d{2})\s+"
        r"\$(?P<amt>\d{1,3}(?:,\d{3})*\.\d{2})(?:\s+\S+)?\s*$",
        re.M,
    )
    items = []
    for match in pattern.finditer(text):
        description = match.group("desc").strip()
        if description.lower() in {"description", "item"} or SKIP_LINE.search(description):
            continue
        items.append(
            {
                "description": description,
                "quantity": int(match.group("qty")),
                "unit_price": _money(match.group("rate")),
                "amount": _money(match.group("amt")),
            }
        )
    return items


def extract_invoice(pdf_path: Path) -> dict:
    text, tables = _read_pdf(Path(pdf_path))
    seller = _search(rf"From:\s*({COMPANY})", text, "seller").group(1).strip()
    buyer = _search(rf"Bill To:[\s\S]{{0,240}}?({COMPANY})", text, "buyer").group(1).strip()
    invoice_number = _search(r"Invoice No\.\s*(INV-\d{4}-\d+)\b", text, "invoice number").group(1)
    invoice_date = _parse_date(_search(rf"Invoice Date:\s*({DATE_TOKEN})", text, "invoice date").group(1))
    due_date = _parse_date(_search(rf"Due Date:\s*({DATE_TOKEN})", text, "due date").group(1))
    subtotal = _money(_search(rf"Subtotal:\s*{MONEY}", text, "subtotal").group(1))
    sales_tax = _money(_search(rf"Sales Tax\s*\([^)]*\):\s*{MONEY}", text, "sales tax").group(1))
    amount_due = _money(_search(rf"Amount Due:\s*{MONEY}", text, "amount due").group(1))

    lines = _line_items_from_tables(tables) or _line_items_from_text(text)
    if not lines:
        raise ValueError("Could not find billed line items")

    line_total = sum((line["amount"] for line in lines), Decimal("0.00"))
    if line_total != subtotal:
        raise ValueError(f"Line items sum to {line_total}, but Subtotal is {subtotal}")
    if (subtotal + sales_tax).quantize(Decimal("0.01")) != amount_due:
        raise ValueError(f"Subtotal {subtotal} + tax {sales_tax} != Amount Due {amount_due}")

    return {
        "seller": seller,
        "buyer": buyer,
        "invoice_number": invoice_number,
        "invoice_date": invoice_date,
        "due_date": due_date,
        "lines": lines,
        "subtotal": subtotal,
        "sales_tax": sales_tax,
        "amount_due": amount_due,
        "source_text": text,
    }


def _style_header(ws, column_count: int) -> None:
    for col in range(1, column_count + 1):
        cell = ws.cell(1, col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN
    ws.row_dimensions[1].height = 22
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.tabColor = "1F4E79"
    ws.oddHeader.left.text = "Extracted invoice"
    ws.oddFooter.right.text = "Page &P of &N"


def _apply_body(cell, *, money: bool = False, as_date: bool = False, zebra: bool = False) -> None:
    cell.font = CELL_FONT
    cell.border = THIN
    cell.alignment = Alignment(vertical="center")
    if zebra:
        cell.fill = ZEBRA
    if money:
        cell.number_format = '#,##0.00'
        cell.alignment = Alignment(horizontal="right", vertical="center")
    if as_date:
        cell.number_format = "YYYY-MM-DD"
        cell.alignment = Alignment(horizontal="center", vertical="center")


def write_workbook(data: dict, output: Path) -> Path:
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    summary = wb.active
    summary.title = "Summary"
    summary_headers = [
        "seller_company",
        "buyer_company",
        "invoice_number",
        "invoice_date",
        "due_date",
        "subtotal",
        "sales_tax",
        "amount_due",
    ]
    summary.append(summary_headers)
    summary.append(
        [
            data["seller"],
            data["buyer"],
            data["invoice_number"],
            data["invoice_date"],
            data["due_date"],
            float(data["subtotal"]),
            float(data["sales_tax"]),
            float(data["amount_due"]),
        ]
    )
    _style_header(summary, len(summary_headers))
    for col in range(1, len(summary_headers) + 1):
        _apply_body(
            summary.cell(2, col),
            money=col >= 6,
            as_date=col in {4, 5},
        )
    widths = {
        "A": 38,
        "B": 40,
        "C": 18,
        "D": 16,
        "E": 16,
        "F": 14,
        "G": 14,
        "H": 14,
    }
    for letter, width in widths.items():
        summary.column_dimensions[letter].width = width
    summary.auto_filter.ref = f"A1:H2"
    summary.row_dimensions[2].height = 20

    lines = wb.create_sheet("Line Items")
    line_headers = ["line_no", "description", "quantity", "unit_price", "amount"]
    lines.append(line_headers)
    for index, line in enumerate(data["lines"], start=1):
        lines.append(
            [
                index,
                line["description"],
                line["quantity"],
                float(line["unit_price"]),
                float(line["amount"]),
            ]
        )
    _style_header(lines, len(line_headers))
    for row in range(2, len(data["lines"]) + 2):
        zebra = row % 2 == 0
        for col in range(1, len(line_headers) + 1):
            _apply_body(lines.cell(row, col), money=col >= 4, zebra=zebra)
        lines.cell(row, 1).alignment = Alignment(horizontal="center", vertical="center")
        lines.cell(row, 3).alignment = Alignment(horizontal="center", vertical="center")
        lines.row_dimensions[row].height = 18
    for letter, width in {"A": 12, "B": 46, "C": 12, "D": 14, "E": 14}.items():
        lines.column_dimensions[letter].width = width
    lines.auto_filter.ref = f"A1:E{len(data['lines']) + 1}"

    for sheet in (summary, lines):
        sheet.sheet_view.showGridLines = False
        sheet.page_setup.paperSize = sheet.PAPERSIZE_TABLOID
        for col in range(1, sheet.max_column + 1):
            letter = get_column_letter(col)
            if sheet.column_dimensions[letter].width is None:
                sheet.column_dimensions[letter].width = 14

    wb.save(output)
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract invoice facts from a PDF into Excel.")
    parser.add_argument("pdf", help="Invoice PDF path")
    parser.add_argument(
        "-o",
        "--output",
        default="output/invoice_extract.xlsx",
        help="Destination workbook path",
    )
    args = parser.parse_args()
    data = extract_invoice(Path(args.pdf))
    path = write_workbook(data, Path(args.output))
    print(
        f"{path}  {data['seller']} -> {data['buyer']}  "
        f"{data['invoice_date'].isoformat()}  due {data['amount_due']}"
    )


if __name__ == "__main__":
    main()
