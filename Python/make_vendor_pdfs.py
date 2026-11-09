"""Prints the Vendor 1 and Vendor 2 tables as PDF remittance reports, the way vendor reports
usually arrive. The two vendors use different layouts on purpose. Neither carries the person
number, and both mask the SSN to the last 4 digits, so the load has to match people by
last 4 + name.

  Vendor 1: first name, last name, SSN (XXX-XX-1234), total distribution like $1,416.00.
            One draft date in the header.
  Vendor 2: draft date on every line, SSN (XXX-XX-1234), "First Last", collected like 1416.00.

Every SSN here is synthetic (900-range). Run:  python make_vendor_pdfs.py
Output: Data/Vendor PDFs/Vendor 1/<Month>.pdf and Data/Vendor PDFs/Vendor 2/<Month>.pdf
"""
import datetime as dt
import os

import openpyxl
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "Data")
OUT = os.path.join(DATA, "Vendor PDFs")
ROWS_PER_PAGE = 45
MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]


def read_rows(path):
    ws = openpyxl.load_workbook(path, read_only=True).active
    return [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0] is not None]


def coverage_month(file_name):
    parts = os.path.splitext(file_name)[0].split(" ")
    year = int(parts[1]) if len(parts) > 1 else 2025
    return dt.date(year, MONTHS.index(parts[0]) + 1, 1)


def masked_ssn():
    """Person number -> SSN masked to the last 4 digits: XXX-XX-1234."""
    ws = openpyxl.load_workbook(os.path.join(DATA, "Worker List.xlsx"), read_only=True).active
    return {r[0]: "XXX-XX-" + r[6][-4:] for r in ws.iter_rows(min_row=2, values_only=True)}


def footer(c, text):
    c.setFont("Helvetica", 8)
    c.drawString(50, 30, text)
    c.drawRightString(570, 30, "SYNTHETIC TEST DATA - not real people or SSNs")
    c.showPage()


def vendor1(c, rows, month, ssn):
    draft = rows[0][4].strftime("%m/%d/%Y") if rows else ""
    pages = (len(rows) - 1) // ROWS_PER_PAGE + 1
    for p in range(pages):
        y = 750
        c.setFont("Helvetica-Bold", 12)
        c.drawString(50, y, "VENDOR 1  PREMIUM DISTRIBUTION DETAIL  (SYNTHETIC)")
        c.setFont("Helvetica", 9)
        c.drawString(50, y - 16, f"Coverage month: {month:%B %Y}    Draft date: {draft}")
        for x, h in ((50, "First Name"), (170, "Last Name"), (300, "SSN")):
            c.drawString(x, y - 40, h)
        c.drawRightString(500, y - 40, "Total Distribution")
        y -= 56
        for r in rows[p * ROWS_PER_PAGE:(p + 1) * ROWS_PER_PAGE]:
            c.drawString(50, y, r[1])
            c.drawString(170, y, r[2])
            c.drawString(300, y, ssn[r[0]])
            c.drawRightString(500, y, f"${r[3]:,.2f}")
            y -= 14
        if p == pages - 1:
            c.setFont("Helvetica-Bold", 9)
            c.drawString(50, y - 10, f"Report total: ${sum(r[3] for r in rows):,.2f}    Members: {len(rows)}")
        footer(c, f"Page {p + 1} of {pages}")


def vendor2(c, rows, month, ssn):
    pages = (len(rows) - 1) // ROWS_PER_PAGE + 1
    for p in range(pages):
        y = 750
        c.setFont("Helvetica-Bold", 12)
        c.drawString(50, y, "Vendor 2 - Collections Report (synthetic)")
        c.setFont("Helvetica", 9)
        c.drawString(50, y - 16, f"Period {month:%m/%Y}")
        for x, h in ((50, "Draft Dt"), (120, "SSN"), (210, "Name")):
            c.drawString(x, y - 40, h)
        c.drawRightString(500, y - 40, "Collected")
        y -= 56
        for r in rows[p * ROWS_PER_PAGE:(p + 1) * ROWS_PER_PAGE]:
            c.drawString(50, y, r[4].strftime("%Y-%m-%d"))
            c.drawString(120, y, ssn[r[0]])
            c.drawString(210, y, f"{r[1]} {r[2]}")
            c.drawRightString(500, y, f"{abs(r[3]):.2f}" + ("-" if r[3] < 0 else ""))
            y -= 14
        if p == pages - 1:
            c.setFont("Helvetica-Bold", 9)
            c.drawString(50, y - 10, f"TOTAL COLLECTED {sum(r[3] for r in rows):.2f}  COUNT {len(rows)}")
        footer(c, f"{p + 1}/{pages}")


def main():
    ssn = masked_ssn()
    made = 0
    for vendor, draw in (("Vendor 1", vendor1), ("Vendor 2", vendor2)):
        src, dst = os.path.join(DATA, vendor), os.path.join(OUT, vendor)
        os.makedirs(dst, exist_ok=True)
        for name in sorted(os.listdir(src)):
            if not name.endswith(".xlsx") or name.startswith("~$"):
                continue
            rows = read_rows(os.path.join(src, name))
            c = canvas.Canvas(os.path.join(dst, name.replace(".xlsx", ".pdf")), pagesize=letter)
            c.setTitle(f"{vendor} {os.path.splitext(name)[0]} (synthetic)")
            draw(c, rows, coverage_month(name), ssn)
            c.save()
            made += 1
    print(f"{made} PDFs written to {OUT}")


if __name__ == "__main__":
    main()
