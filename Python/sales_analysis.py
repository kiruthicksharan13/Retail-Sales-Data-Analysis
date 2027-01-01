
import pandas as pd
from pathlib import Path

project_folder = Path(__file__).resolve().parent.parent

file_path = project_folder / "data" / "Online_Retail_Cleaned.xlsx"

# Read the correct worksheet
df = pd.read_excel(
    file_path,
    sheet_name="Online_Retail_Cleaned"
)

print("========== DATASET INFORMATION ==========")
print("Dataset Shape:", df.shape)
print("Columns:", df.columns.tolist())

# Calculate sales KPIs
total_revenue = df["Revenue"].sum()
total_quantity = df["Quantity"].sum()
total_orders = df["InvoiceNo"].nunique()

print("\n========== SALES SUMMARY ==========")
print(f"Total Revenue: £{total_revenue:,.2f}")
print(f"Total Quantity Sold: {total_quantity:,.0f}")
print(f"Total Orders: {total_orders:,}")

# Top 10 products by revenue
top_products = (
    df.groupby("Description")["Revenue"]
    .sum()
    .sort_values(ascending=False)
    .head(10)
)

print("\n========== TOP 10 PRODUCTS ==========")
print(top_products.to_string())

# Monthly sales analysis
df["InvoiceDate"] = pd.to_datetime(df["InvoiceDate"])

monthly_sales = (
    df.groupby(df["InvoiceDate"].dt.to_period("M"))["Revenue"]
    .sum()
)

print("\n========== MONTHLY SALES ==========")
print(monthly_sales.to_string())

# Country-wise sales analysis
country_sales = (
    df.groupby("Country")["Revenue"]
    .sum()
    .sort_values(ascending=False)
)

print("\n========== COUNTRY-WISE SALES ==========")
print(country_sales.to_string())

import matplotlib.pyplot as plt

# Top 10 products revenue chart
plt.figure(figsize=(12, 7))

top_products.sort_values().plot(
    kind="barh",
    title="Top 10 Products by Revenue",
    xlabel="Revenue (£)",
    ylabel="Product"
)

plt.tight_layout()
plt.savefig(
    project_folder / "Visualizations" / "top_10_products.png",
    dpi=300
)

plt.show()

# Monthly sales chart
plt.figure(figsize=(12, 6))

monthly_sales.plot(
    kind="bar",
    title="Monthly Sales Analysis",
    xlabel="Month",
    ylabel="Revenue (£)"
)

plt.xticks(rotation=45)
plt.tight_layout()

plt.savefig(
    project_folder / "Visualizations" / "monthly_sales.png",
    dpi=300
)

plt.show()

# Country-wise sales chart - Top 10 countries
top_countries = country_sales.head(10)

plt.figure(figsize=(12, 7))

top_countries.sort_values().plot(
    kind="barh",
    title="Top 10 Countries by Revenue",
    xlabel="Revenue (£)",
    ylabel="Country"
)

plt.tight_layout()

plt.savefig(
    project_folder / "Visualizations" / "country_sales.png",
    dpi=300
)

plt.show()

# Export analysis results to Excel

summary = pd.DataFrame({
    "Metric": [
        "Total Revenue",
        "Total Quantity Sold",
        "Total Orders"
    ],
    "Value": [
        total_revenue,
        total_quantity,
        total_orders
    ]
})

output_file = project_folder / "Excel" / "Python_Sales_Analysis.xlsx"

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    summary.to_excel(writer, sheet_name="Sales_Summary", index=False)
    top_products.to_frame("Revenue").to_excel(
        writer, sheet_name="Top_10_Products"
    )
    monthly_sales.to_frame("Revenue").to_excel(
        writer, sheet_name="Monthly_Sales"
    )
    country_sales.to_frame("Revenue").to_excel(
        writer, sheet_name="Country_Sales"
    )

print("\nExcel report exported successfully!")
print("Saved at:", output_file)
