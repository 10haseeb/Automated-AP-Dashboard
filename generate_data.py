"""Generate fictional CAD payables for Tamarack Quay Manufacturing Inc.

Run with python generate_data.py after installing openpyxl. Existing files
with the three output names beside this script will be replaced.
"""

from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from random import Random

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


AS_OF = date(2026, 12, 31)
OUTPUT = Path(__file__).resolve().parent

# Fictional name, province, category, net calendar days, CAD invoice range.
SUPPLIERS = [
    ("Sprucewake Metals Ltd.", "ON", "Raw materials", 45, 3200, 28000),
    ("Boreal Finch Freight Inc.", "MB", "Freight", 30, 450, 5200),
    ("Quill Harbour Paper Co.", "NS", "Office supplies", 15, 65, 850),
    ("Atelier Pinargent Inc.", "QC", "Machining", 30, 800, 9500),
    ("Bowcrest Relay Systems Ltd.", "AB", "Electrical parts", 45, 320, 6200),
    ("Cedarloop Networks Inc.", "BC", "IT services", 30, 650, 4300),
    ("Lantern Bay Tooling Ltd.", "ON", "Tooling", 60, 2400, 22000),
    ("Prairie Vane Oils Inc.", "SK", "Lubricants", 30, 350, 2800),
    ("Marée Vermeille Emballage Inc.", "QC", "Packaging", 45, 580, 6400),
    ("Otterbeam Industrial Ltd.", "ON", "Maintenance", 15, 240, 3800),
    ("Kestrel Wharf Safety Inc.", "NB", "Safety equipment", 30, 140, 2600),
    ("Clearfen Site Care Ltd.", "ON", "Janitorial", 15, 950, 1450),
    ("Pineforge Polymers Inc.", "AB", "Raw materials", 60, 4200, 31000),
    ("Brumelac Transport Inc.", "QC", "Freight", 30, 380, 4100),
    ("Ridgefern Lift Rentals Ltd.", "ON", "Equipment rental", 30, 800, 5600),
    ("Westwake Gauge Co.", "BC", "Calibration", 30, 290, 1950),
    ("Flaxhaven Fasteners Ltd.", "MB", "Hardware", 45, 160, 3600),
    ("Elmquay Technical Inc.", "ON", "Engineering", 30, 1500, 12000),
    ("Glacier Wren Coatings Ltd.", "AB", "Finishing", 45, 740, 7800),
    ("Juniper Span Recovery Inc.", "ON", "Waste management", 15, 260, 1100),
]


def cad(cents):
    return Decimal(cents).scaleb(-2)


def generate():
    rng = Random(20261231)
    master = [
        (f"SUP-{i:03}", name, province, category, f"Net {days}", days)
        for i, (name, province, category, days, _, _) in enumerate(SUPPLIERS, 1)
    ]
    # Each scenario specifies settlement and a range of due dates relative
    # to year-end. Even the latest due date leaves time for a first payment.
    scenarios = [
        ("paid", 95, -300, -1),
        ("partial", 12, -85, -1),
        ("partial", 8, 1, 10),
        ("unpaid", 15, -105, -1),
        ("unpaid", 2, 0, 0),
        ("unpaid", 13, 1, 14),
    ]
    pool = list(range(len(master))) * 7 + rng.sample(range(len(master)), 5)
    rng.shuffle(pool)
    invoices, payments = [], []
    for state, count, earliest, latest in scenarios:
        for _ in range(count):
            index = pool.pop()
            supplier = master[index][0]
            days, low, high = SUPPLIERS[index][-3:]
            due = AS_OF + timedelta(days=rng.randint(earliest, latest))
            issued = due - timedelta(days=days)
            cents = rng.randint(low * 100, high * 100)
            number = f"INV-{index + 1:02}-{81000 + len(invoices)}"
            key = f"AP-{len(invoices) + 1:04}"
            invoices.append((key, number, supplier, issued, due, cad(cents)))
            if state == "unpaid":
                continue

            # Allocate in integer cents so split settlements reconcile exactly.
            method = rng.choice(["EFT", "EFT", "EFT", "Cheque", "Wire"])
            remaining = cents
            if state == "partial" or rng.random() < 0.2:
                deposit = cents * rng.choice([25, 40, 50, 60, 75]) // 100
                first = issued + timedelta(days=rng.randint(1, 5))
                payments.append((first, key, number, supplier, cad(deposit), method))
                remaining -= deposit
            if state == "paid":
                settled = min(AS_OF, due + timedelta(days=rng.randint(-7, 12)))
                payments.append((settled, key, number, supplier, cad(remaining), method))

    # Re-enter five settled bills without copying their payments. Match on
    # supplier and invoice number for duplicate detection, record ID for joins.
    for original in rng.sample(invoices[:scenarios[0][1]], 5):
        invoices.append((f"AP-{len(invoices) + 1:04}", *original[1:]))
    rng.shuffle(invoices)
    payments.sort()
    payment_rows = [
        (f"PAY-{i:04}", key, number, supplier, paid_on, amount, method)
        for i, (paid_on, key, number, supplier, amount, method)
        in enumerate(payments, 1)
    ]
    return master, invoices, payment_rows


def write_dataset(filename, title, headers, rows):
    book = Workbook()
    book.properties.creator = "Tamarack Quay Manufacturing Inc. (fictional)"
    book.properties.subject = f"Fictional Canadian AP records as of {AS_OF.isoformat()}"
    sheet = book.active
    sheet.title = title
    sheet.freeze_panes = "B2"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.tabColor = "137C78"
    sheet.oddHeader.center.text = f"{title} | As of {AS_OF.isoformat()} | CAD"
    sheet.print_title_rows = "1:1"
    sheet.append(headers)
    for row in rows:
        sheet.append(row)

    table = Table(displayName=title.replace(" ", ""), ref=sheet.dimensions)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)
    sheet.row_dimensions[1].height = 26
    for index, column in enumerate(sheet.columns, 1):
        header = column[0]
        header.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        header.fill = PatternFill("solid", fgColor="173954")
        header.alignment = Alignment(vertical="center")
        width = max(len(header.value) + 7, 16)
        for cell in column[1:]:
            if isinstance(cell.value, date):
                cell.number_format = "dd-mmm-yyyy"
                width = max(width, 18)
            elif isinstance(cell.value, Decimal):
                cell.number_format = '"CAD $"#,##0.00'
                width = max(width, 22)
            else:
                width = max(width, len(str(cell.value)) + 5)
        sheet.column_dimensions[get_column_letter(index)].width = width
    book.save(OUTPUT / filename)
    print(f"Wrote {filename} ({len(rows)} records)")


def main():
    master, invoices, payments = generate()
    write_dataset(
        "supplier_master.xlsx", "Supplier Master",
        ["Supplier ID", "Supplier Name", "Province", "Supplier Category",
         "Payment Terms", "Term Days"], master,
    )
    write_dataset(
        "supplier_invoices.xlsx", "Supplier Invoices",
        ["Invoice Record ID", "Invoice Number", "Supplier ID", "Invoice Date",
         "Due Date", "Invoice Amount (CAD)"], invoices,
    )
    write_dataset(
        "supplier_payments.xlsx", "Supplier Payments",
        ["Payment ID", "Invoice Record ID", "Invoice Number", "Supplier ID",
         "Payment Date", "Payment Amount (CAD)", "Payment Method"], payments,
    )


if __name__ == "__main__":
    main()
