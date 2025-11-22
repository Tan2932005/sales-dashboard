import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

# ----------------------
# LOAD SALES DATA
# ----------------------
df = pd.read_csv("sales.csv", parse_dates=["date"])

# Add month column
df["month"] = df["date"].dt.to_period("M").astype(str)

# ----------------------
# SUMMARY CALCULATIONS
# ----------------------
monthly = df.groupby("month").agg(
    total_revenue=("revenue", "sum"),
    total_orders=("order_id", "count"),
    average_order_value=("revenue", "mean")
).reset_index()

top_customers = df.groupby("customer")["revenue"].sum().nlargest(5)

# ----------------------
# CHART 1: Revenue by Month
# ----------------------
plt.figure(figsize=(6,4))
plt.plot(monthly["month"], monthly["total_revenue"], marker="o")
plt.title("Revenue by Month")
plt.xlabel("Month")
plt.ylabel("Revenue")
plt.tight_layout()
plt.savefig("revenue_chart.png")
plt.close()

# ----------------------
# CHART 2: Total Orders by Month
# ----------------------
plt.figure(figsize=(6,4))
plt.bar(monthly["month"], monthly["total_orders"])
plt.title("Orders by Month")
plt.xlabel("Month")
plt.ylabel("Orders")
plt.tight_layout()
plt.savefig("orders_chart.png")
plt.close()

# ----------------------
# CHART 3: Top 5 Customers
# ----------------------
plt.figure(figsize=(6,4))
top_customers.plot(kind="bar")
plt.title("Top 5 Customers")
plt.xlabel("Customer")
plt.ylabel("Revenue")
plt.tight_layout()
plt.savefig("top_customers_chart.png")
plt.close()

# ----------------------
# EXPORT EXCEL REPORT
# ----------------------
file_name = "sales_dashboard_report.xlsx"
monthly.to_excel(file_name, index=False)

# Format Excel
wb = load_workbook(file_name)
ws = wb.active

# Format headers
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

print("✅ Dashboard generated successfully!")
print("📊 Charts saved as PNG files.")
print("📄 Excel report created: sales_dashboard_report.xlsx")
