"""
Invoice PDF → Excel Automation
--------------------------------
Batch-processes a folder of invoice/receipt PDFs.
Extracts: vendor, invoice number, date, due date, line items, subtotal, tax, total.
Cleans data, deduplicates, and writes a structured Excel report.

Usage:
    python extractor.py                        # processes ./invoices/
    python extractor.py --input path/to/pdfs   # custom folder
    python extractor.py --input pdfs/ --output report.xlsx
"""

import re
import os
import sys
import argparse
import logging
from pathlib import Path
from dataclasses import dataclass, field, asdict
from typing import Optional
from datetime import datetime

import pdfplumber
from pypdf import PdfReader
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ── Logging ───────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


# ── Data model ────────────────────────────────────────────────────────────────
@dataclass
class Invoice:
    filename: str
    vendor_name: str = ""
    invoice_number: str = ""
    invoice_date: str = ""
    due_date: str = ""
    bill_to: str = ""
    subtotal: Optional[float] = None
    tax: Optional[float] = None
    total: Optional[float] = None
    currency: str = "USD"
    payment_terms: str = ""
    notes: str = ""
    extraction_status: str = "OK"


# ── Text extraction ───────────────────────────────────────────────────────────
def extract_text(pdf_path: Path) -> str:
    """Try pdfplumber first (layout-aware), fall back to pypdf."""
    text = ""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text(x_tolerance=2, y_tolerance=2)
                if page_text:
                    text += page_text + "\n"
    except Exception as e:
        log.warning(f"pdfplumber failed for {pdf_path.name}: {e}. Falling back to pypdf.")

    if not text.strip():
        try:
            reader = PdfReader(str(pdf_path))
            for page in reader.pages:
                text += (page.extract_text() or "") + "\n"
        except Exception as e:
            log.error(f"pypdf also failed for {pdf_path.name}: {e}")

    return text


# ── Field extraction ──────────────────────────────────────────────────────────
DATE_PATTERN = r"\b(\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}|\w+ \d{1,2},?\s*\d{4}|\d{4}[\/\-\.]\d{2}[\/\-\.]\d{2})\b"
AMOUNT_PATTERN = r"[\$£€]?\s*(\d{1,3}(?:[,\s]\d{3})*(?:\.\d{2})?)"


def find_amount(text: str, *keywords) -> Optional[float]:
    """Search for a dollar amount near a keyword."""
    for kw in keywords:
        pattern = rf"{re.escape(kw)}[:\s]*{AMOUNT_PATTERN}"
        m = re.search(pattern, text, re.IGNORECASE)
        if m:
            raw = m.group(1).replace(",", "").replace(" ", "")
            try:
                return float(raw)
            except ValueError:
                continue
    return None


def find_date(text: str, *keywords) -> str:
    """Search for a date near a keyword."""
    for kw in keywords:
        pattern = rf"{re.escape(kw)}[:\s#]*({DATE_PATTERN.strip(r'b()')})"
        m = re.search(pattern, text, re.IGNORECASE)
        if m:
            return m.group(1).strip()
    return ""


def find_invoice_number(text: str) -> str:
    patterns = [
        r"invoice\s*#?\s*[:\-]?\s*([A-Z0-9\-]{3,20})",
        r"inv\s*#?\s*[:\-]?\s*([A-Z0-9\-]{3,20})",
        r"receipt\s*#?\s*[:\-]?\s*([A-Z0-9\-]{3,20})",
        r"#\s*([A-Z0-9\-]{4,20})",
    ]
    for p in patterns:
        m = re.search(p, text, re.IGNORECASE)
        if m:
            return m.group(1).strip()
    return ""


def find_vendor(text: str) -> str:
    """Heuristic: vendor is usually in the first 5 lines."""
    lines = [l.strip() for l in text.strip().splitlines() if l.strip()]
    skip = {"invoice", "receipt", "bill", "statement", "tax invoice"}
    for line in lines[:5]:
        if (
            len(line) > 3
            and line.lower() not in skip
            and not re.match(r"^\d", line)
            and not re.search(r"date|number|#|page", line, re.IGNORECASE)
        ):
            # Clean up common noise
            return re.sub(r"\s+", " ", line)[:80]
    return lines[0][:80] if lines else ""


def find_bill_to(text: str) -> str:
    m = re.search(
        r"(?:bill\s*to|sold\s*to|customer|client)[:\s]+([^\n]{3,60})",
        text, re.IGNORECASE
    )
    return m.group(1).strip() if m else ""


def detect_currency(text: str) -> str:
    if "£" in text or "GBP" in text:
        return "GBP"
    if "€" in text or "EUR" in text:
        return "EUR"
    return "USD"


def find_payment_terms(text: str) -> str:
    m = re.search(
        r"(?:payment\s*terms?|terms?)[:\s]+([^\n]{2,40})",
        text, re.IGNORECASE
    )
    return m.group(1).strip() if m else ""


# ── Per-PDF processing ────────────────────────────────────────────────────────
def process_pdf(pdf_path: Path) -> Invoice:
    inv = Invoice(filename=pdf_path.name)
    try:
        text = extract_text(pdf_path)
        if not text.strip():
            inv.extraction_status = "EMPTY — possibly scanned/image PDF"
            return inv

        inv.vendor_name     = find_vendor(text)
        inv.invoice_number  = find_invoice_number(text)
        inv.invoice_date    = find_date(text, "invoice date", "date", "issued")
        inv.due_date        = find_date(text, "due date", "payment due", "due by", "due on")
        inv.bill_to         = find_bill_to(text)
        inv.currency        = detect_currency(text)
        inv.payment_terms   = find_payment_terms(text)

        inv.subtotal = find_amount(text, "subtotal", "sub total", "sub-total", "net amount")
        inv.tax      = find_amount(text, "tax", "vat", "gst", "hst", "sales tax")
        inv.total    = find_amount(text, "total", "amount due", "balance due",
                                   "grand total", "total due", "amount payable")

        # If total missing but subtotal + tax found, derive it
        if inv.total is None and inv.subtotal and inv.tax:
            inv.total = round(inv.subtotal + inv.tax, 2)

    except Exception as e:
        log.error(f"Failed processing {pdf_path.name}: {e}")
        inv.extraction_status = f"ERROR: {e}"

    return inv


# ── Deduplication ─────────────────────────────────────────────────────────────
def deduplicate(invoices: list[Invoice]) -> list[Invoice]:
    seen: set[tuple] = set()
    unique: list[Invoice] = []
    for inv in invoices:
        key = (
            inv.vendor_name.lower().strip(),
            inv.invoice_number.lower().strip(),
            str(inv.total),
        )
        if key in seen and inv.invoice_number:
            log.info(f"Duplicate removed: {inv.filename} (invoice #{inv.invoice_number})")
        else:
            seen.add(key)
            unique.append(inv)
    removed = len(invoices) - len(unique)
    if removed:
        log.info(f"Deduplication: removed {removed} duplicate(s).")
    return unique


# ── Excel report ──────────────────────────────────────────────────────────────
HEADER_FILL   = PatternFill("solid", start_color="1F4E79")
ALT_FILL      = PatternFill("solid", start_color="D6E4F0")
TOTAL_FILL    = PatternFill("solid", start_color="E8F5E9")
SUMMARY_FILL  = PatternFill("solid", start_color="FFF9C4")

THIN = Side(style="thin", color="BDBDBD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

COLS = [
    ("File",            "filename",          28),
    ("Vendor",          "vendor_name",       28),
    ("Invoice #",       "invoice_number",    16),
    ("Invoice Date",    "invoice_date",      14),
    ("Due Date",        "due_date",          14),
    ("Bill To",         "bill_to",           24),
    ("Currency",        "currency",          10),
    ("Subtotal",        "subtotal",          14),
    ("Tax",             "tax",               12),
    ("Total",           "total",             14),
    ("Payment Terms",   "payment_terms",     18),
    ("Status",          "extraction_status", 26),
]


def _hdr(cell, text):
    cell.value = text
    cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER


def _money(cell, value):
    if value is not None:
        cell.value = value
        cell.number_format = '#,##0.00'
    cell.border = BORDER
    cell.alignment = Alignment(horizontal="right")


def build_excel(invoices: list[Invoice], output_path: Path):
    wb = Workbook()

    # ── Sheet 1: Data ──────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Invoices"
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30

    for col_idx, (header, _, width) in enumerate(COLS, start=1):
        cell = ws.cell(row=1, column=col_idx)
        _hdr(cell, header)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    money_cols = {"subtotal", "tax", "total"}

    for row_idx, inv in enumerate(invoices, start=2):
        fill = ALT_FILL if row_idx % 2 == 0 else None
        d = asdict(inv)
        for col_idx, (_, key, _) in enumerate(COLS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if key in money_cols:
                _money(cell, d[key])
            else:
                cell.value = d[key]
                cell.border = BORDER
                cell.alignment = Alignment(vertical="center", wrap_text=False)
                cell.font = Font(name="Arial", size=10)
            if fill:
                cell.fill = fill

    # Totals row
    n = len(invoices)
    total_row = n + 2
    ws.cell(total_row, 1).value = "TOTALS"
    ws.cell(total_row, 1).font = Font(bold=True, name="Arial")
    ws.cell(total_row, 1).fill = TOTAL_FILL

    subtotal_col = next(i for i, (_, k, _) in enumerate(COLS, 1) if k == "subtotal")
    tax_col      = next(i for i, (_, k, _) in enumerate(COLS, 1) if k == "tax")
    total_col    = next(i for i, (_, k, _) in enumerate(COLS, 1) if k == "total")

    for col in [subtotal_col, tax_col, total_col]:
        letter = get_column_letter(col)
        cell = ws.cell(total_row, col)
        cell.value = f"=SUM({letter}2:{letter}{n + 1})"
        cell.number_format = '#,##0.00'
        cell.font = Font(bold=True, name="Arial")
        cell.fill = TOTAL_FILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="right")

    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}1"

    # ── Sheet 2: Summary ───────────────────────────────────────────────────
    ss = wb.create_sheet("Summary")
    ss.column_dimensions["A"].width = 26
    ss.column_dimensions["B"].width = 20

    summary_rows = [
        ("Report generated",    datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Total invoices",      f"=COUNTA(Invoices!A2:A{n+1})"),
        ("Unique vendors",      None),   # filled below
        ("Total subtotal",      f"=Invoices!{get_column_letter(subtotal_col)}{n+2}"),
        ("Total tax",           f"=Invoices!{get_column_letter(tax_col)}{n+2}"),
        ("Grand total",         f"=Invoices!{get_column_letter(total_col)}{n+2}"),
        ("Invoices with errors",f"=COUNTIF(Invoices!L2:L{n+1},\"ERROR*\")"),
        ("Empty extractions",   f"=COUNTIF(Invoices!L2:L{n+1},\"EMPTY*\")"),
    ]

    # Count unique vendors
    vendors = {inv.vendor_name for inv in invoices if inv.vendor_name}
    summary_rows[2] = ("Unique vendors", len(vendors))

    for r, (label, value) in enumerate(summary_rows, start=1):
        a = ss.cell(r, 1)
        b = ss.cell(r, 2)
        a.value = label
        a.font = Font(bold=True, name="Arial", size=10)
        a.fill = SUMMARY_FILL
        a.border = BORDER
        b.value = value
        b.border = BORDER
        b.font = Font(name="Arial", size=10)
        if label in ("Total subtotal", "Total tax", "Grand total"):
            b.number_format = '#,##0.00'
            b.alignment = Alignment(horizontal="right")

    wb.save(output_path)
    log.info(f"Excel report saved → {output_path}")


# ── CLI entry point ───────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="Extract invoice data from PDFs → Excel")
    parser.add_argument("--input",  default="invoices", help="Folder containing PDF files")
    parser.add_argument("--output", default="", help="Output Excel filename")
    args = parser.parse_args()

    input_dir = Path(args.input)
    if not input_dir.exists():
        log.error(f"Input folder not found: {input_dir}")
        sys.exit(1)

    pdf_files = sorted(input_dir.glob("*.pdf"))
    if not pdf_files:
        log.error(f"No PDF files found in: {input_dir}")
        sys.exit(1)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = Path(args.output) if args.output else Path(f"invoice_report_{timestamp}.xlsx")

    log.info(f"Found {len(pdf_files)} PDF(s) in '{input_dir}'")

    invoices: list[Invoice] = []
    for i, pdf in enumerate(pdf_files, 1):
        log.info(f"[{i}/{len(pdf_files)}] Processing: {pdf.name}")
        invoices.append(process_pdf(pdf))

    invoices = deduplicate(invoices)
    build_excel(invoices, output_path)

    # Console summary
    ok     = sum(1 for inv in invoices if inv.extraction_status == "OK")
    errors = len(invoices) - ok
    totals = [inv.total for inv in invoices if inv.total is not None]
    grand  = sum(totals)

    print(f"\n{'─'*50}")
    print(f"✅  Processed : {len(invoices)} invoices")
    print(f"✅  Successful: {ok}")
    if errors:
        print(f"⚠️   Errors    : {errors} (check 'Status' column in Excel)")
    print(f"💰  Grand total: {grand:,.2f}")
    print(f"📊  Report     : {output_path}")
    print(f"{'─'*50}\n")


if __name__ == "__main__":
    main()
