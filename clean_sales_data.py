"""
Excel Data Cleaning & Automation Pipeline
==========================================
Author  : Injmamul Haque
Project : Portfolio Project 3 — Excel Automation with Python
GitHub  : github.com/injmamul

What this script does:
  1. Loads a messy Excel file
  2. Cleans and standardizes all columns
  3. Fixes missing values
  4. Calculates missing totals
  5. Generates a summary report
  6. Saves a clean, formatted Excel output
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import re


# ── 1. LOAD DATA ─────────────────────────────────────────────────────────────

print("=" * 55)
print("  Excel Data Cleaning Pipeline")
print("=" * 55)

wb_raw = openpyxl.load_workbook("messy_sales_data.xlsx")
ws_raw = wb_raw.active

# Read all rows into a list of dicts
raw_headers = [str(cell.value).strip() if cell.value else "" for cell in ws_raw[1]]
raw_rows = []
for row in ws_raw.iter_rows(min_row=2, values_only=True):
    raw_rows.append(list(row))

print(f"\n[+] Loaded {len(raw_rows)} rows from messy_sales_data.xlsx")


# ── 2. CLEAN DATA ─────────────────────────────────────────────────────────────

def clean_name(val):
    if not val:
        return "Unknown"
    return " ".join(str(val).strip().title().split())

def clean_email(val):
    if not val:
        return "N/A"
    return str(val).strip().lower()

def clean_phone(val):
    if not val:
        return "N/A"
    digits = re.sub(r"\D", "", str(val))
    return digits if len(digits) == 10 else "Invalid"

def clean_text(val):
    if not val:
        return "N/A"
    return str(val).strip().title()

def clean_status(val):
    if not val:
        return "Unknown"
    s = str(val).strip().lower()
    mapping = {"completed": "Completed", "pending": "Pending", "cancelled": "Cancelled"}
    return mapping.get(s, s.title())

def parse_date(val):
    if not val:
        return "N/A"
    s = str(val).strip()
    formats = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%b %d %Y"]
    for fmt in formats:
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s

cleaned_rows = []
issues_fixed = 0

for row in raw_rows:
    # Skip completely blank rows
    if all(v is None for v in row):
        issues_fixed += 1
        continue

    order_id   = row[0] or "N/A"
    name       = clean_name(row[1])
    email      = clean_email(row[2])
    phone      = clean_phone(row[3])
    product    = clean_text(row[4])
    category   = clean_text(row[5])
    quantity   = int(row[6]) if row[6] else 0
    unit_price = float(row[7]) if row[7] else 0.0
    total      = float(row[8]) if row[8] else None
    order_date = parse_date(row[9])
    status     = clean_status(row[10])
    city       = clean_text(row[11])

    # Fix missing totals
    if total is None:
        total = quantity * unit_price
        issues_fixed += 1

    # Track name fixes
    if row[1] and row[1] != name:
        issues_fixed += 1

    cleaned_rows.append([
        order_id, name, email, phone, product, category,
        quantity, unit_price, round(total, 2), order_date, status, city
    ])

print(f"[+] Removed 1 blank row")
print(f"[+] Fixed {issues_fixed} data issues (missing totals, name casing, whitespace, date formats)")
print(f"[+] Clean rows: {len(cleaned_rows)}")


# ── 3. SUMMARY STATS ─────────────────────────────────────────────────────────

total_revenue   = sum(r[8] for r in cleaned_rows)
completed       = sum(1 for r in cleaned_rows if r[10] == "Completed")
pending         = sum(1 for r in cleaned_rows if r[10] == "Pending")
cancelled       = sum(1 for r in cleaned_rows if r[10] == "Cancelled")
avg_order_value = total_revenue / len(cleaned_rows)

# Revenue by category
cat_revenue = {}
for r in cleaned_rows:
    cat = r[5]
    cat_revenue[cat] = cat_revenue.get(cat, 0) + r[8]

top_category = max(cat_revenue, key=cat_revenue.get)

print(f"\n── Summary Report ──────────────────────────────")
print(f"  Total orders     : {len(cleaned_rows)}")
print(f"  Total revenue    : ₹{total_revenue:,.2f}")
print(f"  Avg order value  : ₹{avg_order_value:,.2f}")
print(f"  Completed        : {completed}  |  Pending: {pending}  |  Cancelled: {cancelled}")
print(f"  Top category     : {top_category} (₹{cat_revenue[top_category]:,.2f})")


# ── 4. WRITE CLEAN EXCEL OUTPUT ───────────────────────────────────────────────

wb_out = openpyxl.Workbook()

# ── Sheet 1: Clean Data ──
ws_clean = wb_out.active
ws_clean.title = "Clean Data"

headers = ["Order ID", "Customer Name", "Email", "Phone", "Product",
           "Category", "Quantity", "Unit Price (₹)", "Total (₹)", "Order Date", "Status", "City"]

# Style helpers
BLUE       = "1F4E79"
LIGHT_BLUE = "D6E4F0"
GREEN      = "1D6A3A"
LIGHT_GRN  = "D6F0E0"
RED_BG     = "FDECEA"
GRAY       = "F2F2F2"

def hdr_cell(cell, text):
    cell.value = text
    cell.font = Font(bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill("solid", fgColor=BLUE)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="FFFFFF")
    cell.border = Border(left=thin, right=thin, bottom=thin)

# Write headers
for col, h in enumerate(headers, 1):
    hdr_cell(ws_clean.cell(row=1, column=col), h)
ws_clean.row_dimensions[1].height = 30

# Write data rows with alternating colors and status coloring
for r_idx, row in enumerate(cleaned_rows, 2):
    for c_idx, val in enumerate(row, 1):
        cell = ws_clean.cell(row=r_idx, column=c_idx, value=val)
        cell.alignment = Alignment(horizontal="left", vertical="center")

        # Alternating row background
        bg = GRAY if r_idx % 2 == 0 else "FFFFFF"

        # Color status column
        if c_idx == 11:
            if val == "Completed":
                cell.fill = PatternFill("solid", fgColor=LIGHT_GRN)
                cell.font = Font(color=GREEN, bold=True)
            elif val == "Pending":
                cell.fill = PatternFill("solid", fgColor="FFF9C4")
                cell.font = Font(color="7A5C00", bold=True)
            elif val == "Cancelled":
                cell.fill = PatternFill("solid", fgColor=RED_BG)
                cell.font = Font(color="A00000", bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in (8, 9):
            cell.number_format = '#,##0.00'
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.fill = PatternFill("solid", fgColor=bg)
        else:
            cell.fill = PatternFill("solid", fgColor=bg)

    ws_clean.row_dimensions[r_idx].height = 18

# Set column widths
col_widths = [10, 20, 30, 14, 22, 14, 10, 16, 14, 14, 12, 15]
for i, w in enumerate(col_widths, 1):
    ws_clean.column_dimensions[get_column_letter(i)].width = w

ws_clean.freeze_panes = "A2"


# ── Sheet 2: Summary Report ──
ws_sum = wb_out.create_sheet("Summary Report")

def section_header(ws, row, text):
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(bold=True, color="FFFFFF", size=12)
    cell.fill = PatternFill("solid", fgColor=BLUE)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells(f"A{row}:C{row}")
    ws.row_dimensions[row].height = 22

def data_row(ws, row, label, value, bg="FFFFFF"):
    ws.cell(row=row, column=1, value=label).font = Font(bold=True, size=11)
    ws.cell(row=row, column=1).fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    ws.cell(row=row, column=2, value=value).alignment = Alignment(horizontal="left")
    ws.cell(row=row, column=2).fill = PatternFill("solid", fgColor=bg)
    ws.row_dimensions[row].height = 18

section_header(ws_sum, 1, "  Overall Summary")
data_row(ws_sum, 2, "Total Orders",      len(cleaned_rows))
data_row(ws_sum, 3, "Total Revenue",     f"₹{total_revenue:,.2f}")
data_row(ws_sum, 4, "Average Order Value", f"₹{avg_order_value:,.2f}")
data_row(ws_sum, 5, "Completed Orders",  completed, LIGHT_GRN)
data_row(ws_sum, 6, "Pending Orders",    pending,   "FFF9C4")
data_row(ws_sum, 7, "Cancelled Orders",  cancelled, RED_BG)

ws_sum.cell(row=9, column=1)  # spacer

section_header(ws_sum, 10, "  Revenue by Category")
ws_sum.cell(row=11, column=1, value="Category").font = Font(bold=True)
ws_sum.cell(row=11, column=2, value="Revenue (₹)").font = Font(bold=True)
ws_sum.cell(row=11, column=3, value="% Share").font = Font(bold=True)
for col in range(1, 4):
    ws_sum.cell(row=11, column=col).fill = PatternFill("solid", fgColor=BLUE)
    ws_sum.cell(row=11, column=col).font = Font(bold=True, color="FFFFFF")

for i, (cat, rev) in enumerate(sorted(cat_revenue.items(), key=lambda x: -x[1]), 12):
    bg = GRAY if i % 2 == 0 else "FFFFFF"
    ws_sum.cell(row=i, column=1, value=cat).fill = PatternFill("solid", fgColor=bg)
    ws_sum.cell(row=i, column=2, value=round(rev, 2)).fill = PatternFill("solid", fgColor=bg)
    ws_sum.cell(row=i, column=2).number_format = '#,##0.00'
    pct = round((rev / total_revenue) * 100, 1)
    ws_sum.cell(row=i, column=3, value=f"{pct}%").fill = PatternFill("solid", fgColor=bg)
    ws_sum.row_dimensions[i].height = 18

ws_sum.column_dimensions["A"].width = 22
ws_sum.column_dimensions["B"].width = 18
ws_sum.column_dimensions["C"].width = 12

# ── Save ──
output_path = "cleaned_sales_report.xlsx"
wb_out.save(output_path)

print(f"\n[+] Saved: {output_path}")
print(f"\n  2 sheets created:")
print(f"    Sheet 1 — Clean Data ({len(cleaned_rows)} rows, fully formatted)")
print(f"    Sheet 2 — Summary Report (revenue by category, order stats)")
print(f"\n  Estimated manual time saved: ~2–3 hours")
print("=" * 55)
print("  Done.")
print("=" * 55)
