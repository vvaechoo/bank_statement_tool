"""Built-in sample bank statement generator (reportlab).

Creates two realistic, multi-page business checking statements so the demo
can be explored instantly without uploading anything. Everything is
generated in memory - no external files or API keys are required.

The statements are deliberately designed so that:

* Statement 1 reconciles perfectly (every check PASSES).
* Statement 2 contains a single row-level balance posting error, which is
  exactly the kind of discrepancy an auditor needs to catch.
"""

from __future__ import annotations

import random
from datetime import date, timedelta
from io import BytesIO

from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

BANK_NAME = "Meridian National Bank"
MARGIN = 0.65 * inch

# (Description, Category, min amount, max amount)
DEBIT_ITEMS = [
    ("ACH DEBIT GUSTO PAYROLL", "Payroll", 9000, 18000),
    ("DIRECT DEP WAGES ADP", "Payroll", 5000, 12000),
    ("PAYROLL TAX EFTPS 941", "Payroll", 2000, 4500),
    ("AWS AMAZON WEB SERVICES", "Software/SaaS", 180, 950),
    ("GOOGLE CLOUD PLATFORM", "Software/SaaS", 90, 620),
    ("MICROSOFT 365 SUBSCRIPTION", "Software/SaaS", 60, 320),
    ("ADOBE CREATIVE CLOUD", "Software/SaaS", 50, 180),
    ("SALESFORCE.COM SUBSCRIPTION", "Software/SaaS", 120, 480),
    ("GITHUB INC TEAM PLAN", "Software/SaaS", 40, 160),
    ("DELTA AIR LINES 0062345", "Travel", 220, 1400),
    ("UNITED AIRLINES TICKET", "Travel", 190, 1250),
    ("UBER TRIP 4X9K2", "Travel", 18, 95),
    ("MARRIOTT HOTELS 7712", "Travel", 180, 760),
    ("HILTON HOTELS STAY", "Travel", 160, 820),
    ("EXPEDIA FLIGHT HOTEL", "Travel", 240, 1500),
    ("CITY ELECTRIC UTILITY", "Utilities", 320, 980),
    ("METRO WATER AUTHORITY", "Utilities", 90, 260),
    ("COMCAST BUSINESS INTERNET", "Utilities", 120, 340),
    ("VERIZON WIRELESS BUSINESS", "Utilities", 140, 420),
    ("ATT MOBILITY ACCOUNT", "Utilities", 110, 380),
    ("NATURAL GAS SUPPLY CO", "Utilities", 80, 300),
    ("MONTHLY SERVICE CHARGE", "Bank Fees", 15, 45),
    ("WIRE FEE OUTGOING", "Bank Fees", 12, 35),
    ("ATM FEE NONNETWORK", "Bank Fees", 2, 6),
    ("OVERDRAFT PROTECTION FEE", "Bank Fees", 25, 40),
    ("OFFICE SUPPLY VENDOR PO", "Vendor Payment", 120, 890),
    ("WHOLESALE DISTRIBUTOR INV", "Vendor Payment", 800, 4200),
    ("SUPPLIER ACH DEBIT INV", "Vendor Payment", 400, 2600),
    ("LOGISTICS VENDOR FREIGHT", "Vendor Payment", 300, 1800),
    ("PACKAGING MATERIALS CO", "Vendor Payment", 220, 1400),
]

CREDIT_ITEMS = [
    ("CLIENT PAYMENT INV-2043", "Client Revenue", 3000, 18000),
    ("ACH DEPOSIT STRIPE PAYOUT", "Client Revenue", 1500, 9000),
    ("CLIENT PAYMENT RECEIVED", "Client Revenue", 2000, 15000),
    ("WIRE TRANSFER CLIENT PMT", "Client Revenue", 5000, 22000),
    ("CONSULTING RETAINER PAYMENT", "Client Revenue", 2500, 12000),
    ("INVOICE PAID INV-2099", "Client Revenue", 1800, 11000),
]


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def money(value: float) -> str:
    """Format a number as a US dollar string, e.g. ``$12,450.00``."""
    return f"${value:,.2f}"


def _build_transactions(start: date, days: int, count: int, seed: int, mismatch_index, opening=None):
    """Create a coherent, chronologically sorted list of transactions.

    Credits are scaled so the statement always shows healthy, realistic
    cash flow (the account never goes negative) and the closing balance
    follows naturally from the opening balance.  Pass ``opening`` to carry
    a balance forward from a previous statement.
    """
    rng = random.Random(seed)
    debit_count = int(round(count * 0.78))
    credit_count = max(6, count - debit_count)

    # --- Debits ------------------------------------------------------------ #
    transactions = []
    for _ in range(debit_count):
        description, category, low, high = rng.choice(DEBIT_ITEMS)
        amount = round(rng.uniform(low, high), 2)
        transactions.append(
            {
                "Description": description,
                "Category_Hint": category,
                "Debit": amount,
                "Credit": None,
            }
        )

    total_debit = round(sum(tx["Debit"] for tx in transactions), 2)

    # --- Credits (target ~1.25x debits for a profitable month) ------------- #
    target_credit = round(total_debit * rng.uniform(1.15, 1.35), 2)
    weights = [rng.uniform(0.5, 1.5) for _ in range(credit_count)]
    scale = target_credit / sum(weights)
    credit_amounts = [round(w * scale, 2) for w in weights]
    credit_amounts[-1] = round(credit_amounts[-1] + (target_credit - sum(credit_amounts)), 2)

    for amount in credit_amounts:
        description, category, _, _ = rng.choice(CREDIT_ITEMS)
        transactions.append(
            {
                "Description": description,
                "Category_Hint": category,
                "Debit": None,
                "Credit": amount,
            }
        )

    # --- Dates + ordering -------------------------------------------------- #
    for tx in transactions:
        tx["Date"] = start + timedelta(days=rng.randrange(days))
    transactions.sort(key=lambda tx: tx["Date"])

    # --- Opening balance + computed running balance ------------------------ #
    if opening is None:
        opening = round(total_debit * 1.4, 2)
        opening = round(opening / 50) * 50  # keep it a tidy commercial figure

    running = opening
    for index, tx in enumerate(transactions):
        running = round(running + (tx["Credit"] or 0.0) - (tx["Debit"] or 0.0), 2)
        tx["Computed_Balance"] = running
        tx["Balance"] = running
        if mismatch_index is not None and index == mismatch_index:
            # Inject a single posting error (a balance typo on one line).
            tx["Balance"] = round(running + 120.00, 2)

    closing = running
    return transactions, opening, closing


def _render_pdf(statement: dict) -> bytes:
    """Render one statement dictionary into PDF bytes."""
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=LETTER,
        leftMargin=MARGIN,
        rightMargin=MARGIN,
        topMargin=0.7 * inch,
        bottomMargin=0.8 * inch,
        title=f"{BANK_NAME} Statement",
        author=BANK_NAME,
    )

    title_style = ParagraphStyle(
        "Title", fontName="Helvetica-Bold", fontSize=17, leading=21,
        textColor=colors.HexColor("#1F3864"),
    )
    subtitle_style = ParagraphStyle(
        "Subtitle", fontName="Helvetica", fontSize=9.5, leading=13,
        textColor=colors.HexColor("#5A6472"),
    )
    info_style = ParagraphStyle(
        "Info", fontName="Helvetica", fontSize=9.5, leading=14,
        textColor=colors.HexColor("#1F2A44"),
    )
    section_style = ParagraphStyle(
        "Section", fontName="Helvetica-Bold", fontSize=10.5, leading=14,
        textColor=colors.HexColor("#1F3864"),
    )

    story = [
        Paragraph(BANK_NAME, title_style),
        Paragraph("Business Checking Statement", subtitle_style),
        Spacer(1, 10),
        Paragraph(f"Account Holder: {statement['holder']}", info_style),
        Paragraph(f"Account Number: {statement['account']}", info_style),
        Paragraph(f"Statement Period: {statement['period']}", info_style),
        Paragraph(f"Opening Balance: {money(statement['opening'])}", info_style),
        Spacer(1, 12),
        Paragraph("Transaction Detail", section_style),
        Spacer(1, 6),
    ]

    header = ["Date", "Description", "Debit", "Credit", "Balance"]
    rows = [header]
    for tx in statement["transactions"]:
        rows.append(
            [
                tx["Date"].strftime("%m/%d/%Y"),
                tx["Description"],
                money(tx["Debit"]) if tx["Debit"] is not None else "",
                money(tx["Credit"]) if tx["Credit"] is not None else "",
                money(tx["Balance"]),
            ]
        )

    table = Table(
        rows,
        colWidths=[0.75 * inch, 2.9 * inch, 0.95 * inch, 0.95 * inch, 0.95 * inch],
        repeatRows=1,
        hAlign="CENTER",
    )
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F3864")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
                ("ALIGN", (0, 0), (0, 0), "LEFT"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B7C0CE")),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F5F9")]),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]
        )
    )
    story.append(table)
    story.append(Spacer(1, 10))
    story.append(Paragraph(f"Closing Balance: {money(statement['closing'])}", info_style))

    def _footer(canvas, document):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#B7C0CE"))
        canvas.setLineWidth(0.5)
        canvas.line(MARGIN, 0.62 * inch, LETTER[0] - MARGIN, 0.62 * inch)
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(colors.HexColor("#6B7280"))
        canvas.drawString(MARGIN, 0.46 * inch, f"{BANK_NAME} - Business Checking Statement")
        canvas.drawRightString(LETTER[0] - MARGIN, 0.46 * inch, f"Page {document.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=_footer, onLaterPages=_footer)
    return buffer.getvalue()


# --------------------------------------------------------------------------- #
# Public API
# --------------------------------------------------------------------------- #
def generate_sample_statements() -> list:
    """Return two sample statements as ``{"name", "label", "pdf_bytes"}``."""
    january = dict(
        holder="Northwind Trading LLC",
        account="****-4471",
        period="01/01/2024 - 01/31/2024",
        start=date(2024, 1, 1),
        days=31,
        count=54,
        seed=101,
        mismatch_index=None,
    )
    jan_tx, jan_open, jan_close = _build_transactions(
        january["start"], january["days"], january["count"], january["seed"],
        january["mismatch_index"],
    )

    february = dict(
        holder="Northwind Trading LLC",
        account="****-4471",
        period="02/01/2024 - 02/29/2024",
        start=date(2024, 2, 1),
        days=29,
        count=46,
        seed=202,
        mismatch_index=17,  # one deliberate row-level balance error
    )
    # February opens exactly where January closed - a continuous ledger.
    feb_tx, feb_open, feb_close = _build_transactions(
        february["start"], february["days"], february["count"], february["seed"],
        february["mismatch_index"], opening=jan_close,
    )

    statements = []
    for spec, transactions, opening, closing in (
        (january, jan_tx, jan_open, jan_close),
        (february, feb_tx, feb_open, feb_close),
    ):
        payload = dict(spec)
        payload["opening"] = opening
        payload["closing"] = closing
        payload["transactions"] = transactions
        statements.append(
            {
                "name": f"sample_statement_{spec['start']:%Y_%m}.pdf",
                "label": spec["period"],
                "pdf_bytes": _render_pdf(payload),
            }
        )
    return statements


if __name__ == "__main__":
    for item in generate_sample_statements():
        filename = item["name"]
        with open(filename, "wb") as handle:
            handle.write(item["pdf_bytes"])
        print(f"Wrote {filename} ({len(item['pdf_bytes']) / 1024:.1f} KB)")
