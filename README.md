# 📄 Invoice PDF → Excel Extractor

Batch-processes a folder of invoice/receipt PDFs and generates a structured Excel report — automatically.

## Features

- ✅ Processes 1 to 1000+ PDFs in one command
- ✅ Extracts: vendor, invoice #, date, due date, bill-to, subtotal, tax, total, currency, payment terms
- ✅ Two-layer extraction: pdfplumber (layout-aware) → pypdf fallback
- ✅ Data cleaning — amounts, dates, vendor names normalised
- ✅ Deduplication by `(vendor, invoice #, total)` key
- ✅ Formatted Excel report with totals row, alternating rows, auto-filter
- ✅ Summary sheet: grand total, unique vendors, error count
- ✅ Marks scanned/image PDFs so you know what needs manual review

---

## Setup

```bash
pip install -r requirements.txt
```

---

## Usage

### Quick start (with sample data)

```bash
# 1. Generate 5 realistic sample invoices
python generate_samples.py

# 2. Run the extractor
python extractor.py

# Output: invoice_report_YYYYMMDD_HHMMSS.xlsx
```

### Your own PDFs

```bash
# Drop your PDFs into a folder and point at it:
python extractor.py --input path/to/your/pdfs/

# Custom output filename:
python extractor.py --input invoices/ --output Q1_2024_invoices.xlsx
```

---

## Excel Report Structure

### Sheet 1 — Invoices

| Column | Description |
|---|---|
| File | Source PDF filename |
| Vendor | Company name |
| Invoice # | Invoice/receipt number |
| Invoice Date | Date issued |
| Due Date | Payment due date |
| Bill To | Customer/client name |
| Currency | USD / GBP / EUR |
| Subtotal | Pre-tax amount |
| Tax | Tax amount |
| Total | Grand total |
| Payment Terms | e.g. Net 30 |
| Status | OK / ERROR / EMPTY |

Includes: totals row, auto-filter, alternating row colours, freeze header.

### Sheet 2 — Summary

- Report date, total invoices, unique vendors
- Summed subtotal / tax / grand total
- Count of errors and empty extractions

---

## Notes on accuracy

- Works best with **text-based PDFs** (digitally created invoices)
- **Scanned PDFs** (image-only) will show `EMPTY — possibly scanned/image PDF` in the Status column — these need OCR pre-processing (e.g. Adobe Acrobat, `tesseract`)
- The extractor uses regex heuristics — unusual invoice layouts may need tuning in `extractor.py`

---

## Project Structure

```
invoice-extractor/
├── extractor.py          # Main script
├── generate_samples.py   # Creates 5 test invoices
├── requirements.txt
└── README.md
```
