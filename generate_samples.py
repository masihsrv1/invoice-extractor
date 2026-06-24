"""
Generates 5 realistic sample invoice PDFs for testing the extractor.
Run this first: python generate_samples.py
"""

from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.units import cm
from pathlib import Path

INVOICES = [
    {
        "vendor": "Acme Software Ltd",
        "invoice_no": "INV-2024-001",
        "date": "January 15, 2024",
        "due": "February 14, 2024",
        "bill_to": "TechCorp Inc",
        "items": [
            ("Annual SaaS License", 1, 1200.00),
            ("Support Package", 1, 300.00),
            ("Onboarding Session", 3, 150.00),
        ],
        "tax_rate": 0.20,
    },
    {
        "vendor": "CloudHost Pro",
        "invoice_no": "CH-9921",
        "date": "02/01/2024",
        "due": "02/28/2024",
        "bill_to": "StartupXYZ",
        "items": [
            ("Server Hosting (monthly)", 1, 499.00),
            ("CDN Bandwidth 500GB", 1, 75.00),
            ("SSL Certificate", 2, 49.00),
        ],
        "tax_rate": 0.10,
    },
    {
        "vendor": "Design Studio Co",
        "invoice_no": "DS-2024-017",
        "date": "2024-02-10",
        "due": "2024-03-10",
        "bill_to": "Marketing Agency Ltd",
        "items": [
            ("Logo Design", 1, 850.00),
            ("Brand Guidelines", 1, 650.00),
            ("Social Media Kit", 5, 120.00),
        ],
        "tax_rate": 0.15,
    },
    {
        "vendor": "Office Supplies Direct",
        "invoice_no": "OSD-44821",
        "date": "March 5, 2024",
        "due": "March 20, 2024",
        "bill_to": "Regional Office",
        "items": [
            ("A4 Paper (reams)", 20, 5.99),
            ("Pens (box)", 10, 12.50),
            ("Desk Organiser", 3, 29.99),
            ("Printer Ink Cartridge", 4, 34.99),
        ],
        "tax_rate": 0.20,
    },
    {
        "vendor": "Freelance Dev Services",
        "invoice_no": "FDS-2024-03",
        "date": "03/15/2024",
        "due": "04/14/2024",
        "bill_to": "E-commerce Co",
        "items": [
            ("Backend Development (hrs)", 40, 95.00),
            ("Code Review", 8, 95.00),
            ("Deployment & Config", 5, 95.00),
        ],
        "tax_rate": 0.0,
    },
]

def make_invoice(data: dict, out_path: Path):
    doc = SimpleDocTemplate(str(out_path), pagesize=A4,
                            leftMargin=2*cm, rightMargin=2*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    story = []

    # Header
    story.append(Paragraph(f"<b>{data['vendor']}</b>", styles["Title"]))
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph("<b>INVOICE</b>", styles["Heading2"]))
    story.append(Spacer(1, 0.3*cm))

    meta = [
        ["Invoice #:", data["invoice_no"], "Invoice Date:", data["date"]],
        ["Bill To:",   data["bill_to"],    "Due Date:",     data["due"]],
    ]
    t = Table(meta, colWidths=[3*cm, 7*cm, 3*cm, 5*cm])
    t.setStyle(TableStyle([
        ("FONTNAME",  (0,0), (-1,-1), "Helvetica"),
        ("FONTNAME",  (0,0), (0,-1), "Helvetica-Bold"),
        ("FONTNAME",  (2,0), (2,-1), "Helvetica-Bold"),
        ("FONTSIZE",  (0,0), (-1,-1), 10),
        ("BOTTOMPADDING", (0,0), (-1,-1), 4),
    ]))
    story.append(t)
    story.append(Spacer(1, 0.5*cm))

    # Line items table
    rows = [["Description", "Qty", "Unit Price", "Amount"]]
    subtotal = 0.0
    for desc, qty, unit in data["items"]:
        amount = qty * unit
        subtotal += amount
        rows.append([desc, str(qty), f"${unit:,.2f}", f"${amount:,.2f}"])

    tax = round(subtotal * data["tax_rate"], 2)
    total = subtotal + tax

    rows.append(["", "", "Subtotal:", f"${subtotal:,.2f}"])
    rows.append(["", "", f"Tax ({int(data['tax_rate']*100)}%):", f"${tax:,.2f}"])
    rows.append(["", "", "TOTAL DUE:", f"${total:,.2f}"])

    t2 = Table(rows, colWidths=[9*cm, 2*cm, 4*cm, 3*cm])
    t2.setStyle(TableStyle([
        ("BACKGROUND",  (0,0), (-1,0), colors.HexColor("#1F4E79")),
        ("TEXTCOLOR",   (0,0), (-1,0), colors.white),
        ("FONTNAME",    (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTNAME",    (0,0), (-1,-1), "Helvetica"),
        ("FONTNAME",    (2,-3), (2,-1), "Helvetica-Bold"),
        ("FONTNAME",    (3,-1), (3,-1), "Helvetica-Bold"),
        ("FONTSIZE",    (0,0), (-1,-1), 10),
        ("ALIGN",       (1,0), (-1,-1), "RIGHT"),
        ("ROWBACKGROUNDS", (0,1), (-1,-4), [colors.white, colors.HexColor("#EAF0FB")]),
        ("LINEABOVE",   (0,-3), (-1,-3), 1, colors.grey),
        ("LINEABOVE",   (0,-1), (-1,-1), 1.5, colors.HexColor("#1F4E79")),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING",    (0,0), (-1,-1), 5),
    ]))
    story.append(t2)
    story.append(Spacer(1, 1*cm))
    story.append(Paragraph("Payment Terms: Net 30 | Thank you for your business!",
                            styles["Normal"]))
    doc.build(story)
    print(f"  Created: {out_path.name}")


if __name__ == "__main__":
    out_dir = Path("invoices")
    out_dir.mkdir(exist_ok=True)
    print(f"Generating {len(INVOICES)} sample invoices in ./{out_dir}/")
    for inv in INVOICES:
        fname = f"{inv['invoice_no'].replace('/', '-')}.pdf"
        make_invoice(inv, out_dir / fname)
    print("Done! Now run: python extractor.py")
