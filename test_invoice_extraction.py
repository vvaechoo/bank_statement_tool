"""Generate a messy invoice PDF, extract it, and check the Excel result."""

from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pdfplumber
from openpyxl import load_workbook

from extract_invoice import extract_invoice, write_workbook
from generate_messy_invoice import INVOICE, render_invoice

ROOT = Path(__file__).resolve().parent
PDF_PATH = ROOT / "output" / "messy_invoice.pdf"
XLSX_PATH = ROOT / "output" / "invoice_extract.xlsx"


def _dump_pdf(path: Path) -> str:
    chunks = []
    with pdfplumber.open(path) as pdf:
        for index, page in enumerate(pdf.pages, start=1):
            chunks.append(f"--- page {index} text ---")
            chunks.append(page.extract_text() or "")
            chunks.append(f"--- page {index} tables ---")
            for table in page.extract_tables() or []:
                chunks.append(repr(table))
    return "\n".join(chunks)


def _as_date(value) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raise AssertionError(f"expected a date cell, got {value!r}")


def _assert_money(actual, expected: Decimal, label: str) -> None:
    got = Decimal(str(actual)).quantize(Decimal("0.01"))
    if got != expected:
        raise AssertionError(f"{label}: expected {expected} but workbook has {got}")


def main() -> None:
    render_invoice(PDF_PATH, INVOICE)
    data = extract_invoice(PDF_PATH)
    write_workbook(data, XLSX_PATH)

    try:
        if data["seller"] != INVOICE["seller"]:
            raise AssertionError(f"seller: {data['seller']!r}")
        if data["buyer"] != INVOICE["buyer"]:
            raise AssertionError(f"buyer: {data['buyer']!r}")
        if data["invoice_number"] != INVOICE["invoice_number"]:
            raise AssertionError(f"invoice number: {data['invoice_number']!r}")
        if data["invoice_date"].isoformat() != INVOICE["invoice_date"]:
            raise AssertionError(f"invoice date: {data['invoice_date']}")
        if data["due_date"].isoformat() != INVOICE["due_date"]:
            raise AssertionError(f"due date: {data['due_date']}")
        if data["subtotal"] != INVOICE["subtotal"]:
            raise AssertionError(f"subtotal: {data['subtotal']} != {INVOICE['subtotal']}")
        if data["sales_tax"] != INVOICE["sales_tax"]:
            raise AssertionError(f"sales tax: {data['sales_tax']} != {INVOICE['sales_tax']}")
        if data["amount_due"] != INVOICE["amount_due"]:
            raise AssertionError(f"amount due: {data['amount_due']} != {INVOICE['amount_due']}")
        if len(data["lines"]) != len(INVOICE["lines"]):
            raise AssertionError(f"line count: {len(data['lines'])}")
        for got, expected in zip(data["lines"], INVOICE["lines"]):
            if got["description"] != expected["description"]:
                raise AssertionError(f"description: {got['description']!r}")
            if got["quantity"] != expected["quantity"]:
                raise AssertionError(f"qty: {got['quantity']}")
            if got["unit_price"] != expected["unit_price"]:
                raise AssertionError(f"unit price: {got['unit_price']}")
            if got["amount"] != expected["amount"]:
                raise AssertionError(f"line amount: {got['amount']}")

        billed_amounts = {data["subtotal"], data["sales_tax"], data["amount_due"]}
        billed_amounts.update(line["amount"] for line in data["lines"])
        billed_amounts.update(line["unit_price"] for line in data["lines"])
        for decoy in INVOICE["decoy_amounts"]:
            if decoy in billed_amounts:
                raise AssertionError(f"decoy amount was extracted: {decoy}")

        billed_dates = {data["invoice_date"].isoformat(), data["due_date"].isoformat()}
        for decoy in INVOICE["decoy_dates"]:
            if decoy in billed_dates:
                raise AssertionError(f"decoy date was extracted: {decoy}")

        wb = load_workbook(XLSX_PATH, data_only=True)
        summary = wb["Summary"]
        headers = [summary.cell(1, col).value for col in range(1, 9)]
        expected_headers = [
            "seller_company",
            "buyer_company",
            "invoice_number",
            "invoice_date",
            "due_date",
            "subtotal",
            "sales_tax",
            "amount_due",
        ]
        if headers != expected_headers:
            raise AssertionError(f"summary headers: {headers}")
        if summary["A2"].value != INVOICE["seller"]:
            raise AssertionError(summary["A2"].value)
        if summary["B2"].value != INVOICE["buyer"]:
            raise AssertionError(summary["B2"].value)
        if summary["C2"].value != INVOICE["invoice_number"]:
            raise AssertionError(summary["C2"].value)
        if _as_date(summary["D2"].value) != date.fromisoformat(INVOICE["invoice_date"]):
            raise AssertionError(summary["D2"].value)
        if _as_date(summary["E2"].value) != date.fromisoformat(INVOICE["due_date"]):
            raise AssertionError(summary["E2"].value)
        _assert_money(summary["F2"].value, INVOICE["subtotal"], "workbook subtotal")
        _assert_money(summary["G2"].value, INVOICE["sales_tax"], "workbook tax")
        _assert_money(summary["H2"].value, INVOICE["amount_due"], "workbook amount due")

        sheet = wb["Line Items"]
        if sheet.max_row != len(INVOICE["lines"]) + 1:
            raise AssertionError(f"line sheet rows: {sheet.max_row}")
        for index, expected in enumerate(INVOICE["lines"], start=2):
            if sheet.cell(index, 2).value != expected["description"]:
                raise AssertionError(sheet.cell(index, 2).value)
            if sheet.cell(index, 3).value != expected["quantity"]:
                raise AssertionError(sheet.cell(index, 3).value)
            _assert_money(sheet.cell(index, 4).value, expected["unit_price"], "workbook unit price")
            _assert_money(sheet.cell(index, 5).value, expected["amount"], "workbook line amount")
    except Exception:
        print(_dump_pdf(PDF_PATH))
        raise

    print("PASS")
    print(f"pdf  {PDF_PATH}")
    print(f"xlsx {XLSX_PATH}")
    print(
        f"{data['seller']} | {data['buyer']} | "
        f"{data['invoice_date'].isoformat()} | due {data['due_date'].isoformat()} | "
        f"amount {data['amount_due']}"
    )
    for line in data["lines"]:
        print(f"  {line['quantity']} x {line['unit_price']}  {line['description']}  = {line['amount']}")


if __name__ == "__main__":
    main()
