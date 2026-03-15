import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import random

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Sales Data"

# Header row (messy - inconsistent naming)
headers = ["Order ID", "customer name", "EMAIL", "Phone Number", "Product  ", "  Category", "Quantity", "Unit Price", "Total", "Order Date", "STATUS", "City"]
for col, h in enumerate(headers, 1):
    ws.cell(row=1, column=col, value=h)

# Messy data rows
rows = [
    ["ORD-001", "Rahul Sharma", "rahul.sharma@gmail.com", "9876543210", "Laptop", "Electronics", 1, 45000, None, "2024-01-15", "completed", "Mumbai"],
    ["ORD-002", "PRIYA PATEL", "priya@yahoo.com", "8765432109", "Headphones", "electronics", 2, 1500, 3000, "15/01/2024", "PENDING", "Delhi"],
    ["ORD-003", "amit kumar", "AMIT.KUMAR@GMAIL.COM", "7654321098", "Mouse", "Electronics", 3, 500, 1500, "2024-01-16", "Completed", "Bangalore"],
    ["ORD-004", None, "sara@hotmail.com", "6543210987", "Keyboard", "Electronics", 1, 800, 800, "2024-01-16", "cancelled", "Chennai"],
    ["ORD-005", "Mohammed Ali", "mali@gmail.com", None, "Monitor", "Electronics", 2, 12000, 24000, "Jan 17 2024", "completed", "Hyderabad"],
    ["ORD-006", "Sneha Reddy ", " sneha.reddy@gmail.com", "9988776655", "Desk Chair ", "Furniture", 1, 8500, 8500, "2024-01-17", "pending", "  Pune"],
    ["ORD-007", "vijay singh", "vijay@gmail.com", "8877665544", "Notebook", "stationery", 10, 50, 500, "2024-01-18", "COMPLETED", "Kolkata"],
    ["ORD-008", "Anita Desai", "anita.desai@outlook.com", "7766554433", "Pen Set", "Stationery", 5, 120, 600, "18-01-2024", "Completed", "Jaipur"],
    ["ORD-009", "RAVI KUMAR", "ravi@gmail.com", "6655443322", "USB Hub", "ELECTRONICS", 2, 600, None, "2024-01-19", "pending", "Lucknow"],
    ["ORD-010", "pooja sharma", "pooja.sharma@gmail.com", "5544332211", "Bookshelf", "Furniture", 1, 4500, 4500, "2024-01-19", "completed", "Ahmedabad"],
    ["ORD-011", "Kiran Rao", "kiran.rao@gmail.com", "9123456780", "Laptop Stand", "Electronics", 1, 1200, 1200, "2024-01-20", "Completed", "Bangalore"],
    ["ORD-012", "meena joshi", "meena@yahoo.com", "8012345679", "Filing Cabinet", "furniture", 2, 3500, 7000, "20/01/2024", "PENDING", "Mumbai"],
    ["ORD-013", "SURESH BABU", "suresh.babu@gmail.com", "7901234568", "Webcam", "Electronics", 3, 1800, None, "Jan 21 2024", "cancelled", "Chennai"],
    ["ORD-014", "deepa nair", "deepa.nair@gmail.com", "6890123457", "Sticky Notes", "Stationery", 20, 30, 600, "2024-01-21", "completed", "Kochi"],
    ["ORD-015", "Arjun Mehta", "arjun@hotmail.com", "5789012346", "Gaming Chair", "Furniture", 1, 15000, 15000, "2024-01-22", "pending", "Delhi"],
    # Blank row
    [None, None, None, None, None, None, None, None, None, None, None, None],
    ["ORD-016", "Nisha Gupta", "nisha.gupta@gmail.com", "9678901235", "Printer", "Electronics", 1, 6500, 6500, "2024-01-22", "Completed", "Noida"],
    ["ORD-017", "rajesh verma", "rajesh@gmail.com", "8567890124", "A4 Paper Bundle", "stationery", 5, 300, 1500, "23-01-2024", "COMPLETED", "Agra"],
    ["ORD-018", "KAVITA SINGH", "kavita.singh@outlook.com", "7456789013", "Whiteboard", "Furniture", 1, 2800, 2800, "2024-01-23", "completed", "Chandigarh"],
    ["ORD-019", "sameer khan", "sameer.khan@gmail.com", None, "Tablet", "Electronics", 1, 18000, 18000, "2024-01-24", "pending", "Bhopal"],
    ["ORD-020", "Lata Mishra", "lata@yahoo.com", "5234567890", "Desk Lamp", "Electronics", 2, 900, None, "Jan 24 2024", "Completed", "Varanasi"],
]

for r, row in enumerate(rows, 2):
    for c, val in enumerate(row, 1):
        ws.cell(row=r, column=c, value=val)

# Style header
for col in range(1, 13):
    cell = ws.cell(row=1, column=col)
    cell.font = Font(bold=True)
    cell.fill = PatternFill("solid", fgColor="CCCCCC")

# Set column widths
widths = [10, 20, 30, 15, 20, 15, 10, 12, 12, 15, 12, 15]
for i, w in enumerate(widths, 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

wb.save("sales_data.xlsx")
print("Messy Excel file created.")
