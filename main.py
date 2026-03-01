"""
Public Records Fee Calculator & Invoice Generator
Automates the calculation of processing fees and generation of
formatted invoices for public records requests (Florida Statute Ch. 119).
"""

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, date
import argparse
import json
import os

# Fee schedule (Florida Statute 119.07)
FEES = {
    "per_page_single_sided": 0.15,
    "per_page_double_sided": 0.20,
    "certified_copy": 1.00,
    "extensive_use_hourly": 35.00,  # per hour for requests requiring extensive clerical work
    "electronic_flat": 0.00,        # electronic records, no charge unless extensive use
}

DEPARTMENT = {
    "name": "Miami-Dade Water & Sewer Department",
    "division": "Legislative & Municipal Affairs Division",
    "address": "3071 SW 38th Ave, Coconut Grove, FL 33146",
    "phone": "(305) 547-3000",
    "email": "publicrecords@miamidade.gov",
}


def calculate_fee(request: dict) -> float:
    """Calculate total fee for a single public records request."""
    total = 0.0
    record_type = request.get("record_type", "paper")
    pages = request.get("pages", 0)
    certified = request.get("certified", False)
    extensive_hours = request.get("extensive_use_hours", 0)

    if record_type == "paper":
        sided = request.get("sided", "single")
        rate = FEES["per_page_double_sided"] if sided == "double" else FEES["per_page_single_sided"]
        total += pages * rate
    elif record_type == "electronic":
        total += FEES["electronic_flat"]

    if certified:
        total += FEES["certified_copy"]

    if extensive_hours > 0:
        total += extensive_hours * FEES["extensive_use_hourly"]

    return round(total, 2)


def generate_invoice(request: dict, output_dir: str = ".") -> str:
    """Generate a formatted Excel invoice for a public records request."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Invoice"

    # Styles
    header_font = Font(name="Calibri", bold=True, size=14, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E79")
    label_font = Font(name="Calibri", bold=True, size=11)
    normal_font = Font(name="Calibri", size=11)
    total_font = Font(name="Calibri", bold=True, size=12, color="1F4E79")
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Column widths
    col_widths = [5, 28, 15, 15, 18]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # --- Header ---
    ws.merge_cells("A1:E1")
    ws["A1"] = DEPARTMENT["name"]
    ws["A1"].font = header_font
    ws["A1"].fill = header_fill
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:E2")
    ws["A2"] = DEPARTMENT["division"]
    ws["A2"].font = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
    ws["A2"].fill = header_fill
    ws["A2"].alignment = center

    ws.merge_cells("A3:E3")
    ws["A3"] = f"{DEPARTMENT['address']}  |  {DEPARTMENT['phone']}  |  {DEPARTMENT['email']}"
    ws["A3"].font = Font(name="Calibri", size=9, color="595959")
    ws["A3"].alignment = center
    ws.row_dimensions[3].height = 18

    # --- Invoice metadata ---
    invoice_num = request.get("invoice_number", f"PRR-{datetime.now().strftime('%Y%m%d%H%M%S')}")
    req_date = request.get("request_date", date.today().strftime("%B %d, %Y"))
    due_date = request.get("due_date", "Upon receipt")

    meta = [
        ("", ""),
        ("INVOICE NUMBER:", invoice_num),
        ("REQUEST DATE:", req_date),
        ("DUE DATE:", due_date),
        ("REQUESTER:", request.get("requester_name", "N/A")),
        ("EMAIL:", request.get("requester_email", "N/A")),
        ("", ""),
    ]

    row = 4
    for label, value in meta:
        ws.merge_cells(f"A{row}:B{row}")
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = label_font
        ws.merge_cells(f"C{row}:E{row}")
        ws[f"C{row}"] = value
        ws[f"C{row}"].font = normal_font
        row += 1

    # --- Line items table header ---
    headers = ["#", "Description", "Unit", "Qty", "Amount"]
    fills = PatternFill("solid", fgColor="D6E4F0")
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=h)
        cell.font = Font(name="Calibri", bold=True, size=10)
        cell.fill = fills
        cell.alignment = center
        cell.border = border
    row += 1

    # --- Line items ---
    record_type = request.get("record_type", "paper")
    pages = request.get("pages", 0)
    sided = request.get("sided", "single")
    certified = request.get("certified", False)
    extensive_hours = request.get("extensive_use_hours", 0)

    items = []
    if record_type == "paper":
        rate = FEES["per_page_double_sided"] if sided == "double" else FEES["per_page_single_sided"]
        items.append(("Paper copies", f"${rate:.2f}/page", pages, pages * rate))
    elif record_type == "electronic":
        items.append(("Electronic records", "No charge", 1, 0.00))
    if certified:
        items.append(("Certified copy fee", f"${FEES['certified_copy']:.2f}/copy", 1, FEES["certified_copy"]))
    if extensive_hours > 0:
        items.append(("Extensive clerical use", f"${FEES['extensive_use_hourly']:.2f}/hr", extensive_hours,
                       extensive_hours * FEES["extensive_use_hourly"]))

    for i, (desc, unit, qty, amount) in enumerate(items, 1):
        data = [i, desc, unit, qty, f"${amount:.2f}"]
        for col, val in enumerate(data, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = normal_font
            cell.alignment = center if col != 2 else left
            cell.border = border
        row += 1

    # --- Total ---
    total = calculate_fee(request)
    ws.merge_cells(f"A{row}:D{row}")
    ws[f"A{row}"] = "TOTAL DUE"
    ws[f"A{row}"].font = total_font
    ws[f"A{row}"].alignment = Alignment(horizontal="right")
    ws[f"E{row}"] = f"${total:.2f}"
    ws[f"E{row}"].font = total_font
    ws[f"E{row}"].alignment = center
    ws[f"E{row}"].border = border
    row += 2

    # --- Payment instructions ---
    ws.merge_cells(f"A{row}:E{row}")
    ws[f"A{row}"] = "PAYMENT METHODS"
    ws[f"A{row}"].font = label_font
    row += 1

    payment_info = request.get("payment_instructions",
        "Check payable to Miami-Dade County  |  Online: miamidade.gov/water  |  In person: 3071 SW 38th Ave")
    ws.merge_cells(f"A{row}:E{row}")
    ws[f"A{row}"] = payment_info
    ws[f"A{row}"].font = Font(name="Calibri", size=10, color="595959")
    ws[f"A{row}"].alignment = left
    row += 2

    # --- Footer ---
    ws.merge_cells(f"A{row}:E{row}")
    ws[f"A{row}"] = "This invoice was generated in compliance with Florida Statute Chapter 119 (Public Records Law)."
    ws[f"A{row}"].font = Font(name="Calibri", size=9, italic=True, color="888888")
    ws[f"A{row}"].alignment = center

    # Save
    os.makedirs(output_dir, exist_ok=True)
    filename = os.path.join(output_dir, f"{invoice_num}.xlsx")
    wb.save(filename)
    return filename


def main():
    parser = argparse.ArgumentParser(description="Public Records Invoice Generator")
    parser.add_argument("--input", "-i", help="JSON file with request data", default=None)
    parser.add_argument("--demo", action="store_true", help="Run with demo data")
    parser.add_argument("--output", "-o", default="./invoices", help="Output directory")
    args = parser.parse_args()

    if args.demo or args.input is None:
        # Demo request
        request = {
            "invoice_number": "PRR-2024-0042",
            "requester_name": "John Smith",
            "requester_email": "jsmith@example.com",
            "request_date": "March 1, 2026",
            "due_date": "March 15, 2026",
            "record_type": "paper",
            "sided": "single",
            "pages": 47,
            "certified": True,
            "extensive_use_hours": 0,
            "payment_instructions": "Check payable to Miami-Dade County  |  Online: miamidade.gov/water  |  In person: 3071 SW 38th Ave",
        }
    else:
        with open(args.input) as f:
            request = json.load(f)

    fee = calculate_fee(request)
    output_path = generate_invoice(request, args.output)

    print(f"✅ Invoice generated: {output_path}")
    print(f"   Requester : {request.get('requester_name')}")
    print(f"   Record type: {request.get('record_type')} | Pages: {request.get('pages')}")
    print(f"   Total due  : ${fee:.2f}")


if __name__ == "__main__":
    main()
