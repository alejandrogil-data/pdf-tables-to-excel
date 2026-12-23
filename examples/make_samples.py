"""Build the sample PDFs used by the tests and the README (needs reportlab)."""
import os
import sys

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

HERE = os.path.dirname(os.path.abspath(__file__))

INVOICES = [
    ("INV-2026-0141", "Nov 03, 2026", "Dec 03, 2026", "Ember & Oak Candle Co.", "Northwind Gifts LLC",
     [("Vanilla Bourbon Soy Candle 8oz", 24, 18.00), ("Cedar & Smoke Soy Candle 8oz", 12, 18.00),
      ("Discovery Set (4 Mini Candles)", 6, 32.00), ("Shipping", 1, 45.00)]),
    ("INV-2026-0142", "Nov 05, 2026", "Dec 05, 2026", "Ember & Oak Candle Co.", "Harbor Home Goods",
     [("Sea Salt Reed Diffuser", 10, 26.00), ("Black Fig Reed Diffuser", 8, 26.00),
      ("Ceramic Candle Warmer", 4, 39.00), ("Discount (early payment)", 1, -30.00)]),
]


def invoice_pdf(path, number, date, due, vendor, customer, lines):
    doc = SimpleDocTemplate(path, pagesize=A4)
    st = getSampleStyleSheet()
    body = [Paragraph(f"<b>INVOICE</b>", st["Title"]),
            Paragraph(f"Invoice number: {number}", st["Normal"]),
            Paragraph(f"Date: {date}", st["Normal"]),
            Paragraph(f"Due date: {due}", st["Normal"]),
            Paragraph(f"From: {vendor}", st["Normal"]),
            Paragraph(f"Bill to: {customer}", st["Normal"]),
            Spacer(1, 14)]
    rows = [["Description", "Qty", "Unit price", "Line total"]]
    total = 0.0
    for desc, qty, price in lines:
        amount = qty * price
        total += amount
        amt = f"({abs(amount):,.2f})" if amount < 0 else f"{amount:,.2f}"
        rows.append([desc, str(qty), f"{price:,.2f}", amt])
    rows.append(["", "", "Total", f"{total:,.2f}"])
    t = Table(rows, colWidths=[250, 50, 90, 90])
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                           ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                           ("ALIGN", (1, 1), (-1, -1), "RIGHT")]))
    body += [t, Spacer(1, 14), Paragraph(f"Total due: USD {total:,.2f}", st["Normal"]),
             Paragraph("Payment within 30 days. Thank you.", st["Normal"])]
    doc.build(body)


def statement_pdf(path):
    doc = SimpleDocTemplate(path, pagesize=A4)
    st = getSampleStyleSheet()
    rows = [["Date", "Description", "Debit", "Credit", "Balance"]]
    balance = 1250.00
    items = [("2026-11-01", "Opening balance", "", "", balance)]
    for d, desc, debit, credit in [("2026-11-03", "Card payment - supplies", 180.50, ""),
                                   ("2026-11-07", "Customer payment INV-2026-0141", "", 1221.00),
                                   ("2026-11-12", "Subscription - software", 29.99, ""),
                                   ("2026-11-20", "Customer payment INV-2026-0142", "", 594.00)]:
        balance = balance - (debit or 0) + (credit or 0)
        items.append((d, desc, debit, credit, balance))
    for d, desc, debit, credit, bal in items:
        rows.append([d, desc, f"{debit:,.2f}" if debit else "", f"{credit:,.2f}" if credit else "", f"{bal:,.2f}"])
    t = Table(rows, colWidths=[70, 200, 70, 70, 80])
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                           ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)]))
    doc.build([Paragraph("Account statement - November 2026", st["Title"]), Spacer(1, 12), t])


def main():
    os.makedirs(os.path.join(HERE, "pdfs"), exist_ok=True)
    for number, date, due, vendor, customer, lines in INVOICES:
        invoice_pdf(os.path.join(HERE, "pdfs", f"{number}.pdf"), number, date, due, vendor, customer, lines)
    statement_pdf(os.path.join(HERE, "pdfs", "statement-2026-11.pdf"))
    print("sample PDFs written to", os.path.join(HERE, "pdfs"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
