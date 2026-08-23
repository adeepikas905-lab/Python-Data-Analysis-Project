import pandas as pd
import os
import matplotlib.pyplot as plt

# ==========================================
# THIRANEX - TASK 4
# DATA CLEANING & REPORTING AUTOMATION
# ==========================================

INPUT_FILE = "Excel.xlsx"

# ==========================================
# 1. CHECK INPUT FILE
# ==========================================

if not os.path.exists(INPUT_FILE):
    print("ERROR: Excel.xlsx file not found.")
    print("Please keep Excel.xlsx in the same folder as data_cleaning.py")
    exit()

# ==========================================
# 2. LOAD DATA
# ==========================================

df = pd.read_excel(INPUT_FILE)

print("\nData loaded successfully.")
print("Original rows:", len(df))

original_rows = len(df)

# ==========================================
# 3. CLEAN COLUMN NAMES
# ==========================================

df.columns = (
    df.columns
    .astype(str)
    .str.strip()
    .str.replace(" ", "_", regex=False)
)

print("Columns found:", df.columns.tolist())

# ==========================================
# 4. REMOVE DUPLICATES
# ==========================================

duplicate_count = df.duplicated().sum()

df = df.drop_duplicates()

print("Duplicate rows removed:", duplicate_count)

# ==========================================
# 5. CLEAN TEXT COLUMNS
# ==========================================

text_columns = [
    "Customer",
    "Product",
    "Category",
    "Region"
]

for column in text_columns:

    if column in df.columns:

        df[column] = (
            df[column]
            .astype("string")
            .str.strip()
            .str.title()
        )

# ==========================================
# 6. HANDLE MISSING CUSTOMER VALUES
# ==========================================

if "Customer" in df.columns:

    df["Customer"] = df["Customer"].fillna("Unknown")

# ==========================================
# 7. CONVERT DATE
# ==========================================

if "Date" in df.columns:

    df["Date"] = pd.to_datetime(
        df["Date"],
        errors="coerce",
        dayfirst=True
    )

# ==========================================
# 8. CONVERT NUMERIC COLUMNS
# ==========================================

for column in ["Quantity", "Sales"]:

    if column in df.columns:

        df[column] = pd.to_numeric(
            df[column],
            errors="coerce"
        )

# ==========================================
# 9. CALCULATE SALES IF NEEDED
# ==========================================

if "Sales" not in df.columns:

    print("Sales column not found.")

    if "Quantity" in df.columns and "Unit_Price" in df.columns:

        df["Sales"] = (
            df["Quantity"] * df["Unit_Price"]
        )

    else:

        df["Sales"] = 0

# ==========================================
# 10. REMOVE INVALID ROWS
# ==========================================

required_columns = []

for column in [
    "Order_ID",
    "Date",
    "Product",
    "Quantity"
]:

    if column in df.columns:

        required_columns.append(column)

if required_columns:

    df = df.dropna(
        subset=required_columns
    )

# Fill missing sales with zero

df["Sales"] = df["Sales"].fillna(0)

# ==========================================
# 11. SAVE CLEANED DATA
# ==========================================

df.to_csv(
    "Cleaned_Sales_Data.csv",
    index=False
)

print("Cleaned data saved successfully.")

# ==========================================
# 12. CREATE SUMMARY
# ==========================================

total_sales = df["Sales"].sum()

total_orders = df["Order_ID"].nunique()

total_quantity = df["Quantity"].sum()

average_sales = df["Sales"].mean()

# ==========================================
# 13. REGION ANALYSIS
# ==========================================

region_sales = (
    df.groupby("Region")["Sales"]
    .sum()
    .sort_values(ascending=False)
)

# ==========================================
# 14. PRODUCT ANALYSIS
# ==========================================

product_sales = (
    df.groupby("Product")["Sales"]
    .sum()
    .sort_values(ascending=False)
)

# ==========================================
# 15. CATEGORY ANALYSIS
# ==========================================

category_sales = (
    df.groupby("Category")["Sales"]
    .sum()
    .sort_values(ascending=False)
)

# ==========================================
# 16. AUTOMATED REPORT
# ==========================================

report = pd.DataFrame({

    "Metric": [
        "Total Sales",
        "Total Orders",
        "Total Quantity",
        "Average Sales",
        "Original Rows",
        "Duplicate Rows Removed",
        "Cleaned Rows"
    ],

    "Value": [
        total_sales,
        total_orders,
        total_quantity,
        average_sales,
        original_rows,
        duplicate_count,
        len(df)
    ]
})

# ==========================================
# 17. SAVE EXCEL REPORT
# ==========================================

with pd.ExcelWriter(
    "Automated_Sales_Report.xlsx",
    engine="openpyxl"
) as writer:

    df.to_excel(
        writer,
        sheet_name="Cleaned_Data",
        index=False
    )

    report.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

    region_sales.to_excel(
        writer,
        sheet_name="Region_Analysis"
    )

    product_sales.to_excel(
        writer,
        sheet_name="Product_Analysis"
    )

    category_sales.to_excel(
        writer,
        sheet_name="Category_Analysis"
    )

print("Automated Excel report created successfully.")

# ==========================================
# 18. REGION CHART
# ==========================================

plt.figure(figsize=(8, 5))

region_sales.plot(
    kind="bar"
)

plt.title("Sales by Region")
plt.xlabel("Region")
plt.ylabel("Sales")
plt.tight_layout()

plt.savefig(
    "Sales_by_Region.png"
)

plt.close()

# ==========================================
# 19. PRODUCT CHART
# ==========================================

plt.figure(figsize=(8, 5))

product_sales.plot(
    kind="bar"
)

plt.title("Sales by Product")
plt.xlabel("Product")
plt.ylabel("Sales")
plt.tight_layout()

plt.savefig(
    "Sales_by_Product.png"
)

plt.close()

# ==========================================
# 20. CATEGORY CHART
# ==========================================

plt.figure(figsize=(7, 5))

category_sales.plot(
    kind="bar"
)

plt.title("Sales by Category")
plt.xlabel("Category")
plt.ylabel("Sales")
plt.tight_layout()

plt.savefig(
    "Sales_by_Category.png"
)

plt.close()

# ==========================================
# 21. FINAL OUTPUT
# ==========================================

print("\n====================================")
print("THIRANEX TASK 4 COMPLETED")
print("====================================")

print("\nFiles created:")

print("1. Cleaned_Sales_Data.csv")
print("2. Automated_Sales_Report.xlsx")
print("3. Sales_by_Region.png")
print("4. Sales_by_Product.png")
print("5. Sales_by_Category.png")

print("\nTotal Sales:", total_sales)
print("Total Orders:", total_orders)
print("Total Quantity:", total_quantity)
print("Average Sales:", average_sales)
print("Original Rows:", original_rows)
print("Duplicate Rows Removed:", duplicate_count)
print("Cleaned Rows:", len(df))

print("\nProject automation completed successfully!")