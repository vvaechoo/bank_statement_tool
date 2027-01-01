"""Generate a deterministic, deliberately messy English invoice PDF.

The page mixes a diagonal void stamp, a superseded draft reference, a
not-billed tariff snippet, and ragged field positions. The billed facts
live in INVOICE so a test can check extraction against the source of truth.
"""

from __future__ import annotations

import argparse
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from reportlab.lib.colors import Color, black, red, white
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle

CENT = Decimal("0.01")
TAX_RATE = Decimal("0.06")

LINE_SPECS = (
    {
        "description": "Warehouse storage, Mar 1-12",
        "quantity": 8,
        "unit_price": Decimal("125.00"),
        "dept": "WH-14",
    },
    {
        "description": "Freight brokerage (lane AUS-OAK)",
        "quantity": 3,
        "unit_price": Decimal("86.50"),
        "dept": "BRK-3",
    },
    {
        "description": "Fuel surcharge",
        "quantity": 1,
        "unit_price": Decimal("40.00"),
        "dept": "FSC-1",
    },
)


def _money(value: Decimal) -> Decimal:
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def _usd(value: Decimal) -> str:
    return f"${_money(value):,.2f}"


def build_invoice() -> dict:
    lines = []
    for spec in LINE_SPECS:
        amount = _money(spec["unit_price"] * spec["quantity"])
        lines.append({**spec, "amount": amount})
    subtotal = _money(sum((line["amount"] for line in lines), Decimal("0")))
    sales_tax = _money(subtotal * TAX_RATE)
    return {
        "seller": "Northwind Harbor Logistics LLC",
        "buyer": "Brightline Medical Supplies Inc.",
        "invoice_number": "INV-2026-0314",
        "invoice_date": "2026-03-14",
        "invoice_date_display": "March 14, 2026",
        "due_date": "2026-04-28",
        "due_date_display": "28 Apr 2026",
        "lines": lines,
        "subtotal": subtotal,
        "sales_tax": sales_tax,
        "amount_due": _money(subtotal + sales_tax),
        # Present on the page, and must not be extracted as billed facts.
        "decoy_dates": ("2026-02-02", "2026-02-18", "2025-11-30", "2025-01-09", "2026-12-31"),
        "decoy_amounts": (Decimal("25.00"), Decimal("4200.00"), Decimal("15.00")),
    }


INVOICE = build_invoice()


def _draw_watermark(pdf: canvas.Canvas) -> None:
    pdf.saveState()
    pdf.setFillColor(Color(0.86, 0.86, 0.86))
    pdf.setFont("Times-Bold", 28)
    pdf.translate(78, 250)
    pdf.rotate(32)
    pdf.drawString(0, 0, "FILE COPY   draft dated 02/02/2026   VOID")
    pdf.restoreState()


def _line_table(invoice: dict) -> Table:
    header = ["Description", "Qty", "Rate", "Amount", "Dept"]
    rows = [header]
    for line in invoice["lines"]:
        rows.append(
            [
                line["description"],
                str(line["quantity"]),
                _usd(line["unit_price"]),
                _usd(line["amount"]),
                line["dept"],
            ]
        )
    table = Table(rows, colWidths=[228, 36, 72, 78, 52])
    table.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "Times-Roman"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("BACKGROUND", (0, 0), (-1, 0), Color(0.18, 0.22, 0.28)),
                ("TEXTCOLOR", (0, 0), (-1, 0), white),
                ("TEXTCOLOR", (0, 1), (-1, -1), black),
                ("GRID", (0, 0), (-1, -1), 0.4, Color(0.25, 0.25, 0.25)),
                ("ALIGN", (1, 1), (3, -1), "RIGHT"),
                ("ALIGN", (4, 1), (4, -1), "CENTER"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BACKGROUND", (0, 2), (-1, 2), Color(0.94, 0.94, 0.92)),
            ]
        )
    )
    return table


def _tariff_table() -> Table:
    rows = [
        ["Tariff excerpt — not billed", "Sample"],
        ["Late fee (does not apply)", "$25.00"],
        ["Rush copy fee (does not apply)", "$15.00"],
    ]
    table = Table(rows, colWidths=[170, 70])
    table.setStyle(
        TableStyle(
            [
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Oblique"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("GRID", (0, 0), (-1, -1), 0.3, Color(0.6, 0.2, 0.2)),
                ("TEXTCOLOR", (0, 0), (-1, -1), red),
                ("BACKGROUND", (0, 0), (-1, 0), Color(1, 0.93, 0.93)),
                ("ALIGN", (1, 1), (1, -1), "RIGHT"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    return table


def render_invoice(output: Path, invoice: dict | None = None) -> Path:
    invoice = invoice or INVOICE
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)

    pdf = canvas.Canvas(str(output), pagesize=letter)
    pdf.setTitle("scan batch QB-EXPORT inv draft mixed")
    pdf.setAuthor("ap-dropbox")
    width, height = letter
    _draw_watermark(pdf)

    pdf.setStrokeColor(Color(0.15, 0.25, 0.45))
    pdf.setLineWidth(3)
    pdf.line(28, height - 36, width - 28, height - 36)
    pdf.setLineWidth(0.4)
    pdf.setStrokeColor(Color(0.7, 0.7, 0.7))
    pdf.line(40, 78, width - 36, 78)

    pdf.setFillColor(Color(0.1, 0.16, 0.32))
    pdf.setFont("Times-Bold", 15)
    pdf.drawString(34, height - 58, f"From: {invoice['seller']}")
    pdf.setFillColor(black)
    pdf.setFont("Courier", 8)
    pdf.drawString(52, height - 72, "Pier 14, 880 Wharf Avenue, Oakland, CA 94607")
    pdf.setFont("Helvetica", 8)
    pdf.drawString(190, height - 86, "Tel (510) 555-0148    EIN 94-5552107    remit ACH only")

    pdf.setFillColor(Color(0.45, 0.12, 0.12))
    pdf.setFont("Helvetica-Bold", 11)
    pdf.drawRightString(width - 36, height - 56, "INVOICE")
    pdf.setFillColor(black)
    pdf.setFont("Courier-Bold", 9)
    pdf.drawRightString(width - 40, height - 72, f"Invoice No. {invoice['invoice_number']}")
    pdf.setFillColor(red)
    pdf.setFont("Times-Bold", 8)
    pdf.drawString(36, height - 104, "VOID draft dated 02/02/2026 — discard")
    pdf.setFillColor(black)
    pdf.setFont("Times-Italic", 8)
    pdf.drawString(230, height - 104, "Draft No. INV-2026-0202 (void — do not pay)")

    pdf.setFont("Times-Bold", 10)
    pdf.drawString(48, height - 118, "Bill To:")
    pdf.setFont("Helvetica-Bold", 11)
    pdf.drawString(70, height - 134, invoice["buyer"])
    pdf.setFont("Times-Roman", 9)
    pdf.drawString(86, height - 148, "Attn: Accounts Payable, dock receipts enclosed")
    pdf.setFont("Courier", 8)
    pdf.drawString(40, height - 162, "4100 Cedar Ridge Road, Suite 200, Austin, TX 78731")

    pdf.setFont("Helvetica", 10)
    pdf.drawString(300, height - 124, f"Invoice Date: {invoice['invoice_date_display']}")
    pdf.setFont("Times-Roman", 10)
    pdf.drawString(286, height - 140, f"Due Date: {invoice['due_date_display']}")
    pdf.setFont("Courier", 8)
    pdf.drawString(250, height - 156, "PO Reference: PO-88421 (issued 2026-02-18; PO date is not the invoice date)")
    pdf.setFont("Times-Italic", 8)
    pdf.drawString(34, height - 184, "Quoted January 9, 2025 — superseded. Customer since 2019. Terms Net 45.")

    table = _line_table(invoice)
    _, table_height = table.wrap(520, 220)
    table.drawOn(pdf, 46, height - 214 - table_height)

    note_top = height - 236 - table_height
    pdf.setFillColor(Color(0.15, 0.15, 0.15))
    pdf.setFont("Times-Roman", 8.5)
    pdf.drawString(38, note_top, "Notes (dispatcher scratch — not part of the amount due):")
    pdf.setFont("Times-Italic", 8)
    pdf.drawString(
        46,
        note_top - 14,
        "A sample late fee of $25.00 appears in the tariff but does not apply to this invoice.",
    )
    pdf.drawString(
        58,
        note_top - 28,
        "Previous balance of $4,200.00 was written off on November 30, 2025 and must not be added.",
    )

    totals_y = note_top - 58
    pdf.setFillColor(black)
    pdf.setFont("Helvetica", 10)
    pdf.drawRightString(470, totals_y, "Subtotal:")
    pdf.setFont("Courier", 10)
    pdf.drawString(482, totals_y, _usd(invoice["subtotal"]))
    pdf.setFont("Times-Roman", 10)
    pdf.drawString(300, totals_y - 16, "Sales Tax (6%):")
    pdf.setFont("Courier-Bold", 10)
    pdf.drawString(482, totals_y - 16, _usd(invoice["sales_tax"]))
    pdf.setStrokeColor(black)
    pdf.line(430, totals_y - 24, 560, totals_y - 24)
    pdf.setFont("Helvetica-Bold", 11)
    pdf.drawString(392, totals_y - 40, "Amount Due:")
    pdf.setFont("Times-Bold", 12)
    pdf.drawString(478, totals_y - 40, _usd(invoice["amount_due"]))

    tariff = _tariff_table()
    _, tariff_height = tariff.wrap(240, 80)
    tariff.drawOn(pdf, 40, 96)

    pdf.setFillColor(Color(0.35, 0.35, 0.35))
    pdf.setFont("Helvetica", 7.5)
    pdf.drawString(330, 112, "Remit to: Northwind Harbor Logistics LLC")
    pdf.setFont("Courier", 7)
    pdf.drawString(
        36,
        58,
        "Page 1 of 1  |  printed 12/31/2026  |  batch QB-EXPORT  |  this print date is not the invoice date",
    )
    pdf.setFont("Times-Italic", 7.5)
    pdf.drawString(36, 46, "Please ignore the February file-copy stamp. Pay only Amount Due above.")
    pdf.save()
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description="Write a messy sample invoice PDF.")
    parser.add_argument(
        "-o",
        "--output",
        default="output/messy_invoice.pdf",
        help="Destination PDF path",
    )
    args = parser.parse_args()
    path = render_invoice(Path(args.output))
    print(path)


if __name__ == "__main__":
    main()
