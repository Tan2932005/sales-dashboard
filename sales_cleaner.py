import pandas as pd

# Load data
df = pd.read_csv("sales.csv", parse_dates=["date"])

# Clean revenue (convert to numbers)
df["revenue"] = pd.to_numeric(df["revenue"], errors="coerce")

# Drop rows with missing values
df = df.dropna(subset=["revenue", "date"])

# Standardize customer names
df["customer"] = df["customer"].str.strip().str.title()

# Save cleaned file
df.to_csv("sales_cleaned.csv", index=False)

print("✅ sales_cleaned.csv created successfully!")
