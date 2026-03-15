# Excel Data Cleaning & Automation Pipeline

A Python automation script that takes a messy, real-world Excel file and transforms it into a clean, formatted report — eliminating hours of manual work.

---

## The Problem

Businesses receive Excel files that are full of inconsistencies:
- Customer names in ALL CAPS or all lowercase
- Dates in 4 different formats (`2024-01-15`, `15/01/2024`, `Jan 15 2024`)
- Missing totals that need to be recalculated
- Blank rows scattered throughout
- Extra whitespace in cells
- Inconsistent category names (`electronics`, `ELECTRONICS`, `Electronics`)

Fixing these manually is slow, error-prone, and has to be repeated every time a new file arrives.

---

## The Solution

This script automates the entire cleaning process and generates a professional output file in seconds.

**Input:** `messy_sales_data.xlsx` — 20 orders with 17 data issues  
**Output:** `cleaned_sales_report.xlsx` — fully clean with 2 formatted sheets

---

## What the Script Does

| Step | Action |
|------|--------|
| Load | Reads the raw Excel file |
| Clean names | Standardizes to Title Case, trims whitespace |
| Clean emails | Converts all to lowercase |
| Validate phones | Checks for 10-digit format, flags invalid |
| Standardize dates | Parses 4 date formats into one (`YYYY-MM-DD`) |
| Fix categories | Normalizes inconsistent category names |
| Calculate totals | Fills missing `Total` = `Quantity × Unit Price` |
| Remove blanks | Drops empty rows automatically |
| Format output | Color-coded status column, alternating rows, number formatting |
| Summary report | Revenue by category, order status breakdown |

---

## Output Preview

**Sheet 1 — Clean Data**
- All 20 rows cleaned and formatted
- Status column color-coded: green (Completed), yellow (Pending), red (Cancelled)
- Currency columns right-aligned with `₹` formatting

**Sheet 2 — Summary Report**
- Total revenue, average order value
- Revenue breakdown by category with % share
- Order status counts

---

## Results

```
Total orders    : 20
Total revenue   : ₹1,49,400
Avg order value : ₹7,470
Issues fixed    : 17 (missing totals, casing, date formats, whitespace)
Time saved      : ~2–3 hours of manual work
```

---

## Tech Stack

- **Python 3.x**
- **openpyxl** — Excel read/write and formatting

---

## How to Run

```bash
# Install dependency
pip install openpyxl

# Generate the messy input file (for demo purposes)
python create_messy_data.py

# Run the cleaning pipeline
python clean_sales_data.py
```

---

## Files

```
├── create_messy_data.py      # Generates the sample messy Excel file
├── clean_sales_data.py       # Main cleaning and automation script
├── messy_sales_data.xlsx     # Input: raw, unclean data
├── cleaned_sales_report.xlsx # Output: clean + formatted report
└── README.md
```

---

## Use Cases

This type of automation is useful for:
- E-commerce order management teams
- Small businesses managing customer records
- Accountants receiving raw data exports from ERPs
- HR teams cleaning employee data files

---

## Author

**Injmamul Haque** — Freelance Data Analyst  
Python | Excel | Data Cleaning | Automation  
Available on [Upwork](#) | [Fiverr](#)
