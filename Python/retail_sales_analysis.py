
# RETAIL SALES DATA ANALYSIS
# Step 1: Import and inspect dataset

import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt

# Find project folder automatically
base_path = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Dataset location
file_path = os.path.join(base_path, "data", "Online Retail.xlsx")

print("Dataset path:", file_path)

# Check whether file exists
if not os.path.exists(file_path):
    print("ERROR: Dataset file not found!")
else:
    # Load dataset
    df = pd.read_excel(file_path)

    print("\nDATASET LOADED SUCCESSFULLY!")

    print("\nFirst 5 Records:")
    print(df.head())

    print("\nDataset Shape:")
    print(df.shape)

    print("\nColumn Names:")
    print(df.columns.tolist())

    print("\nDataset Information:")
    df.info()

    print("\nStatistical Summary:")
    print(df.describe(include="all"))

# STEP 2: DATA QUALITY INSPECTION

print("\n========== DATA QUALITY INSPECTION ==========")

# 1. Missing values
print("\n1. MISSING VALUES")
print(df.isnull().sum())

# 2. Duplicate records
print("\n2. DUPLICATE RECORDS")
print("Duplicate rows:", df.duplicated().sum())

# 3. Cancelled transactions
cancelled = df["InvoiceNo"].astype(str).str.startswith("C")
print("\n3. CANCELLED TRANSACTIONS")
print("Cancelled rows:", cancelled.sum())

# 4. Invalid quantities
print("\n4. INVALID QUANTITIES")
invalid_quantity = df["Quantity"] <= 0
print("Quantity <= 0:", invalid_quantity.sum())

# 5. Invalid unit prices
print("\n5. INVALID UNIT PRICES")
invalid_price = df["UnitPrice"] <= 0
print("UnitPrice <= 0:", invalid_price.sum())

# 6. Positive quantity and price
valid_values = (df["Quantity"] > 0) & (df["UnitPrice"] > 0)

print("\n6. VALID POSITIVE VALUES")
print("Valid rows:", valid_values.sum())

print("\n========== INSPECTION COMPLETED ==========")

# ==========================================
# STEP 3: DATA CLEANING
# ==========================================

print("\n========== DATA CLEANING STARTED ==========")

# Create a copy of original dataset
clean_df = df.copy()

# 1. Remove exact duplicate rows
before_duplicates = len(clean_df)
clean_df = clean_df.drop_duplicates()
removed_duplicates = before_duplicates - len(clean_df)

print("\nDuplicate rows removed:", removed_duplicates)

# 2. Remove cancelled invoices
before_cancelled = len(clean_df)

clean_df = clean_df[
    ~clean_df["InvoiceNo"].astype(str).str.startswith("C")
]

removed_cancelled = before_cancelled - len(clean_df)

print("Cancelled transaction rows removed:", removed_cancelled)

# 3. Remove invalid quantities
before_quantity = len(clean_df)

clean_df = clean_df[clean_df["Quantity"] > 0]

removed_quantity = before_quantity - len(clean_df)

print("Invalid quantity rows removed:", removed_quantity)

# 4. Remove invalid unit prices
before_price = len(clean_df)

clean_df = clean_df[clean_df["UnitPrice"] > 0]

removed_price = before_price - len(clean_df)

print("Invalid unit price rows removed:", removed_price)

# 5. Calculate revenue
clean_df["Revenue"] = clean_df["Quantity"] * clean_df["UnitPrice"]

# 6. Final dataset information
print("\n========== CLEANING SUMMARY ==========")

print("Original records:", len(df))
print("Cleaned records:", len(clean_df))
print("Records removed:", len(df) - len(clean_df))

print("\nRemaining missing values:")
print(clean_df.isnull().sum())

# 7. Export cleaned dataset
cleaned_path = os.path.join(
    base_path, "data", "Online_Retail_Cleaned.xlsx"
)

clean_df.to_excel(cleaned_path, index=False)

print("\nCleaned dataset exported successfully!")
print("Saved location:", cleaned_path)

# Also export CSV for Python analysis
csv_path = os.path.join(
    base_path, "data", "Online_Retail_Cleaned.csv"
)

clean_df.to_csv(csv_path, index=False)

print("Cleaned CSV exported successfully!")

print("\n========== DATA CLEANING COMPLETED ==========")

# STEP 4: VERIFY CLEANED DATASET

cleaned_path = os.path.join(
    base_path, "data", "Online_Retail_Cleaned.csv"
)

verify_df = pd.read_csv(cleaned_path)

print("\n========== CLEANED DATA VERIFICATION ==========")

print("Dataset shape:", verify_df.shape)

print("Duplicate rows:", verify_df.duplicated().sum())

print("Cancelled invoices:",
      verify_df["InvoiceNo"].astype(str).str.startswith("C").sum())

print("Invalid quantities:",
      (verify_df["Quantity"] <= 0).sum())

print("Invalid prices:",
      (verify_df["UnitPrice"] <= 0).sum())

print("Missing descriptions:",
      verify_df["Description"].isnull().sum())

print("\n========== VERIFICATION COMPLETED ==========")