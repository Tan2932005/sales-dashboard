import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

# Load data
df = pd.read_csv("sales.csv", parse_dates=["date"])

# Add month column
df["month"] = df["date"].dt.to_period("M")

# Monthly KPIs
monthly = df.groupby("month").agg(
    total_revenue=("amount", "sum"),
    total_orders=("amount", "count"),
    average_order_value=("amount", "mean")
).reset_index()

# Save clean output file
file_name = "final_report.xlsx"
monthly.to_excel(file_name, index=False)

# Formatting
wb = load_workbook(file_name)
ws = wb.active

# Style header row
for cell in ws[1]:
    cell.font = Font(bold=True)
    cell.fill = PatternFill(start_color="D9E1F2", fill_type="solid")

# Auto column width
for col in ws.columns:
    max_length = 0
    for cell in col:
        if cell.value:
            max_length = max(max_length, len(str(cell.value)))
    ws.column_dimensions[col[0].column_letter].width = max_length + 2

wb.save(file_name)

print("✅ Final report created successfully!")
