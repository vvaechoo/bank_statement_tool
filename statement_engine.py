"""Core engine for the Bank Statement PDF to Excel tool.

Responsibilities:

* ``parse_pdf`` - extract header data (opening/closing balance, period) and
  the transaction table from a bank statement PDF using pdfplumber.
* ``categorize`` - map each description to an accounting category via
  editable, ordered keyword rules.
* ``process_statements`` - build one enriched DataFrame plus an audit log
  and an overall reconciliation verdict.
* ``build_excel_report`` - export a 3-sheet, colour-coded Excel workbook.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import date
from typing import Iterable

import pandas as pd
import pdfplumber
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
TOLERANCE = 0.01  # dollars; rounding tolerance for balance checks

PASS = "PASS"
CHECK = "CHECK REQUIRED"

# Ordered, editable keyword rules. The first category whose keyword appears
# in the description wins, so the row order defines the priority.
DEFAULT_CATEGORY_RULES = [
    ("Payroll", ["payroll", "gusto", "adp", "wages", "direct dep", "salary", "eftps"]),
    ("Bank Fees", ["service charge", "wire fee", "atm fee", "overdraft",
                   "monthly maintenance", "bank fee", "interest charge"]),
    ("Software/SaaS", ["aws", "amazon web", "google cloud", "microsoft", "adobe",
                       "salesforce", "github", "slack", "zoom", "dropbox", "saas",
                       "subscription", "notion", "atlassian"]),
    ("Travel", ["airline", "delta", "united", "uber", "lyft", "marriott", "hilton",
                "expedia", "airbnb", "hotel", "flight", "travel", "car rental",
                "hertz", "avis"]),
    ("Utilities", ["electric", "power", "water", "gas supply", "utility", "comcast",
                   "verizon", "att", "t-mobile", "internet", "telecom", "energy"]),
    ("Client Revenue", ["client payment", "payment received", "stripe payout",
                        "wire transfer client", "retainer", "invoice paid", "deposit"]),
    ("Vendor Payment", ["vendor", "supplier", "wholesale", "distributor",
                        "purchase order", "freight", "logistics", "materials", "invoice"]),
    ("Uncategorized", []),  # fallback - matched only if keywords are added
]

FALLBACK_CATEGORY = "Uncategorized"

DATE_PATTERN = re.compile(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$")
OPENING_PATTERN = re.compile(r"opening\s*balance[:\s]*\$?\s*([\d,]+\.\d{2})", re.IGNORECASE)
CLOSING_PATTERN = re.compile(r"closing\s*balance[:\s]*\$?\s*([\d,]+\.\d{2})", re.IGNORECASE)
HOLDER_PATTERN = re.compile(r"account\s*holder[:\s]*(.+)", re.IGNORECASE)
NUMBER_PATTERN = re.compile(r"account\s*number[:\s]*(.+)", re.IGNORECASE)
PERIOD_PATTERN = re.compile(r"statement\s*period[:\s]*(.+)", re.IGNORECASE)


# --------------------------------------------------------------------------- #
# Parsed statement container
# --------------------------------------------------------------------------- #
@dataclass
class ParsedStatement:
    source: str
    bank: str = ""
    account_holder: str = ""
    account_number: str = ""
    period: str = ""
    opening: float | None = None
    closing: float | None = None
    transactions: list = field(default_factory=list)
    warnings: list = field(default_factory=list)


# --------------------------------------------------------------------------- #
# Parsing helpers
# --------------------------------------------------------------------------- #
def parse_amount(value) -> float | None:
    """Convert a rendered money string into a float (or None if empty)."""
    if value is None:
        return None
    text = str(value).strip()
    if not text or text in {"-", "--", "n/a"}:
        return None
    negative = text.startswith("(") and text.endswith(")")
    cleaned = re.sub(r"[^0-9.]", "", text)
    if cleaned in {"", "."}:
        return None
    try:
        amount = float(cleaned)
    except ValueError:
        return None
    return -amount if negative else amount


def parse_date(value) -> date | None:
    """Parse a ``MM/DD/YYYY`` (or ``DD/MM/YYYY``) cell into a date."""
    if value is None:
        return None
    match = DATE_PATTERN.match(str(value).strip())
    if not match:
        return None
    first, second, year = (int(g) for g in match.groups())
    if year < 100:
        year += 2000
    for day, month in ((second, first), (first, second)):
        if 1 <= month <= 12 and 1 <= day <= 31:
            try:
                return date(year, month, day)
            except ValueError:
                continue
    return None


def _is_header_row(cells: list) -> bool:
    joined = " ".join(str(c or "").lower() for c in cells)
    return "description" in joined and "balance" in joined


def _parse_transaction_row(row: list) -> dict | None:
    """Convert one raw table row into a transaction dict, or None."""
    cells = [(cell or "").strip() for cell in row]
    if len(cells) < 5:
        return None
    tx_date = parse_date(cells[0])
    if tx_date is None:
        return None
    description = " ".join(" ".join(cells[1:-3]).split())
    if not description:
        return None
    debit = parse_amount(cells[-3])
    credit = parse_amount(cells[-2])
    balance = parse_amount(cells[-1])
    if debit is None and credit is None:
        return None
    return {
        "Date": tx_date,
        "Description": description,
        "Debit": debit,
        "Credit": credit,
        "Balance": balance,
    }


def parse_pdf(source, source_name: str = "statement.pdf") -> ParsedStatement:
    """Parse a bank statement PDF from a path or file-like object."""
    statement = ParsedStatement(source=source_name)
    try:
        pdf = pdfplumber.open(source)
    except Exception as exc:  # noqa: BLE001 - surfaced to the UI
        raise ValueError(f"Unable to open PDF: {exc}") from exc

    with pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""

            if not statement.bank:
                first_line = text.strip().splitlines()[0].strip() if text.strip() else ""
                statement.bank = first_line

            for pattern, attribute in (
                (HOLDER_PATTERN, "account_holder"),
                (NUMBER_PATTERN, "account_number"),
                (PERIOD_PATTERN, "period"),
            ):
                if not getattr(statement, attribute):
                    match = pattern.search(text)
                    if match:
                        setattr(statement, attribute, match.group(1).strip())

            if statement.opening is None:
                match = OPENING_PATTERN.search(text)
                if match:
                    statement.opening = parse_amount(match.group(1))
            if statement.closing is None:
                match = CLOSING_PATTERN.search(text)
                if match:
                    statement.closing = parse_amount(match.group(1))

            for table in page.extract_tables():
                for row in table:
                    if _is_header_row(row):
                        continue
                    transaction = _parse_transaction_row(row)
                    if transaction:
                        statement.transactions.append(transaction)

    if not statement.transactions:
        statement.warnings.append("No transaction table could be detected on this PDF.")
    if statement.opening is None:
        statement.warnings.append("Opening balance not found - row checks may be limited.")
    if statement.closing is None:
        statement.warnings.append("Closing balance not found in the PDF.")
    return statement


# --------------------------------------------------------------------------- #
# Categorisation
# --------------------------------------------------------------------------- #
def normalize_rules(rules: Iterable) -> list:
    """Normalise rule input into ``[(category, [keywords]), ...]``."""
    normalized = []
    for category, keywords in rules:
        name = str(category).strip()
        if not name:
            continue
        if isinstance(keywords, str):
            keywords = [part.strip() for part in keywords.split(",")]
        keyword_list = [str(k).strip().lower() for k in keywords if str(k).strip()]
        normalized.append((name, keyword_list))
    return normalized


def categorize(description: str, rules: list) -> str:
    """Return the first matching category for a transaction description."""
    text = str(description).upper()
    for category, keywords in rules:
        for keyword in keywords:
            if keyword.upper() in text:
                return category
    return FALLBACK_CATEGORY


# --------------------------------------------------------------------------- #
# Reconciliation
# --------------------------------------------------------------------------- #
def _reconcile_rows(statement: ParsedStatement, df: pd.DataFrame) -> pd.DataFrame:
    """Add computed running balance and a per-row PASS / CHECK REQUIRED flag."""
    df = df.copy()
    computed, statuses = [], []
    running = statement.opening if statement.opening is not None else 0.0

    for _, row in df.iterrows():
        debit = 0.0 if pd.isna(row["Debit"]) else float(row["Debit"])
        credit = 0.0 if pd.isna(row["Credit"]) else float(row["Credit"])
        running = round(running + credit - debit, 2)
        computed.append(running)

        printed = row["Balance"]
        if statement.opening is None or printed is None or pd.isna(printed):
            statuses.append(CHECK)
        elif abs(float(printed) - running) <= TOLERANCE:
            statuses.append(PASS)
        else:
            statuses.append(CHECK)

    df["Computed_Balance"] = computed
    df["Row_Status"] = statuses
    return df


def _build_audit_rows(statement: ParsedStatement, df: pd.DataFrame) -> list:
    """Produce the audit log lines for a single statement."""
    total_credit = round(float(df["Credit"].fillna(0).sum()), 2)
    total_debit = round(float(df["Debit"].fillna(0).sum()), 2)
    mismatches = int((df["Row_Status"] == CHECK).sum())

    rows = []

    def add(check, expected, actual, difference, status, notes=""):
        rows.append(
            {
                "Statement": statement.source,
                "Check": check,
                "Expected": expected,
                "Actual": actual,
                "Difference": difference,
                "Status": status,
                "Notes": notes,
            }
        )

    add(
        "Opening & Closing Balance Captured",
        "Both present",
        f"Open {money(statement.opening)} / Close {money(statement.closing)}",
        "-",
        PASS if statement.opening is not None and statement.closing is not None else CHECK,
        "Header figures detected in the PDF.",
    )

    if statement.opening is not None and statement.closing is not None:
        expected_closing = round(statement.opening + total_credit - total_debit, 2)
        difference = round(statement.closing - expected_closing, 2)
        add(
            "Balance Reconciliation (Opening + Credits - Debits = Closing)",
            money(expected_closing),
            money(statement.closing),
            money(difference),
            PASS if abs(difference) <= TOLERANCE else CHECK,
            f"Credits {money(total_credit)} - Debits {money(total_debit)}.",
        )
    else:
        add(
            "Balance Reconciliation (Opening + Credits - Debits = Closing)",
            "Opening & closing balances",
            "Missing header figure(s)",
            "-",
            CHECK,
            "Cannot verify without both header balances.",
        )

    add(
        "Row-Level Running Balance",
        "All rows match",
        f"{mismatches} mismatched row(s)",
        f"{len(df)} rows checked",
        PASS if mismatches == 0 else CHECK,
        "Each printed balance is compared with the computed running balance.",
    )
    return rows


# --------------------------------------------------------------------------- #
# Pipeline
# --------------------------------------------------------------------------- #
def process_statements(statements: list, rules: list):
    """Categorise, reconcile and combine parsed statements.

    Returns ``(transactions_df, audit_df, overall_status, summary_df)``.
    """
    normalized_rules = normalize_rules(rules)
    frames, audit_rows = [], []

    for statement in statements:
        df = pd.DataFrame(statement.transactions)
        if df.empty:
            continue
        df["Category"] = [categorize(desc, normalized_rules) for desc in df["Description"]]
        df["Source"] = statement.source
        df = _reconcile_rows(statement, df)
        frames.append(df)
        audit_rows.extend(_build_audit_rows(statement, df))

    if frames:
        combined = pd.concat(frames, ignore_index=True)
        combined = combined.sort_values("Date").reset_index(drop=True)
    else:
        combined = pd.DataFrame(
            columns=["Date", "Description", "Debit", "Credit", "Balance",
                     "Category", "Source", "Computed_Balance", "Row_Status"]
        )

    audit_df = pd.DataFrame(audit_rows)
    if audit_df.empty:
        overall = "NO DATA"
    elif (audit_df["Status"] == PASS).all():
        overall = PASS
    else:
        overall = CHECK

    return combined, audit_df, overall, category_summary(combined)


def category_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Build the spend-by-category summary table."""
    columns = ["Category", "Transactions", "Total Inflow", "Total Outflow", "Net Cash Flow"]
    if df.empty:
        return pd.DataFrame(columns=columns)

    rows = []
    for category, group in df.groupby("Category", sort=False):
        inflow = round(float(group["Credit"].fillna(0).sum()), 2)
        outflow = round(float(group["Debit"].fillna(0).sum()), 2)
        rows.append(
            {
                "Category": category,
                "Transactions": int(len(group)),
                "Total Inflow": inflow,
                "Total Outflow": outflow,
                "Net Cash Flow": round(inflow - outflow, 2),
            }
        )
    summary = pd.DataFrame(rows).sort_values("Total Outflow", ascending=False).reset_index(drop=True)
    total = {
        "Category": "TOTAL",
        "Transactions": int(len(df)),
        "Total Inflow": round(float(df["Credit"].fillna(0).sum()), 2),
        "Total Outflow": round(float(df["Debit"].fillna(0).sum()), 2),
    }
    total["Net Cash Flow"] = round(total["Total Inflow"] - total["Total Outflow"], 2)
    return pd.concat([summary, pd.DataFrame([total])], ignore_index=True)


# --------------------------------------------------------------------------- #
# Reporting helpers
# --------------------------------------------------------------------------- #
def money(value) -> str:
    """Format a value as currency, tolerating None/NaN."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return "-"
    return f"${float(value):,.2f}"


# --------------------------------------------------------------------------- #
# Excel export
# --------------------------------------------------------------------------- #
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
PASS_FILL = PatternFill("solid", fgColor="C6EFCE")
CHECK_FILL = PatternFill("solid", fgColor="FFC7CE")
TOTAL_FILL = PatternFill("solid", fgColor="DDE5F0")


def build_excel_report(df: pd.DataFrame, summary_df: pd.DataFrame, audit_df: pd.DataFrame) -> bytes:
    """Return a formatted 3-sheet workbook as raw bytes."""
    transactions = df.copy()
    if not transactions.empty:
        transactions["Date"] = pd.to_datetime(transactions["Date"]).dt.strftime("%Y-%m-%d")
        transactions = transactions.rename(columns={"Row_Status": "Status"})
        transactions = transactions[
            ["Date", "Description", "Category", "Debit", "Credit",
             "Balance", "Computed_Balance", "Status", "Source"]
        ]

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        transactions.to_excel(writer, sheet_name="Transactions", index=False)
        summary_df.to_excel(writer, sheet_name="Category Summary", index=False)
        audit_df.to_excel(writer, sheet_name="Audit Log", index=False)

        book = writer.book
        _style_sheet(writer.sheets["Transactions"], transactions, status_column="Status")

        summary_sheet = writer.sheets["Category Summary"]
        _style_sheet(summary_sheet, summary_df, status_column=None)
        _style_total_row(summary_sheet, summary_df)

        _style_sheet(writer.sheets["Audit Log"], audit_df, status_column="Status")

    buffer.seek(0)
    return buffer.getvalue()


def _style_sheet(ws, df: pd.DataFrame, status_column: str | None) -> None:
    """Apply headers, column widths, freeze panes and status colours."""
    if df is None or df.empty:
        return
    for index, name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=index, value=name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for index, name in enumerate(df.columns, start=1):
        width = max(len(str(name)), *(len(str(v)) for v in df[name].astype(str).head(1000)))
        ws.column_dimensions[get_column_letter(index)].width = min(width + 3, 46)

    if status_column and status_column in list(df.columns):
        status_index = list(df.columns).index(status_column) + 1
        for row_index in range(2, len(df) + 2):
            value = ws.cell(row=row_index, column=status_index).value
            fill = PASS_FILL if value == PASS else CHECK_FILL
            for column_index in range(1, len(df.columns) + 1):
                ws.cell(row=row_index, column=column_index).fill = fill


def _style_total_row(ws, df: pd.DataFrame) -> None:
    """Bold the TOTAL row of the category summary sheet."""
    if df is None or df.empty or "Category" not in df.columns:
        return
    for row_index in range(2, len(df) + 2):
        if ws.cell(row=row_index, column=1).value == "TOTAL":
            for column_index in range(1, len(df.columns) + 1):
                cell = ws.cell(row=row_index, column=column_index)
                cell.font = Font(bold=True)
                cell.fill = TOTAL_FILL
