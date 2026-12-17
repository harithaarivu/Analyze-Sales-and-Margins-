
import pandas as pd
from pathlib import Path

# =====================================
# 1. PROJECT PATHS
# =====================================

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "Input"
OUTPUT_DIR = BASE_DIR / "Output"

INPUT_FILE = INPUT_DIR / "retail-sales-raw.csv"

OUTPUT_DIR.mkdir(exist_ok=True)

print("Starting Sales Analysis...")

# =====================================
# 2. LOAD DATA
# =====================================

if not INPUT_FILE.exists():
    raise FileNotFoundError("retail-sales-raw.csv not found!")

if INPUT_FILE.stat().st_size == 0:
    raise ValueError("Input CSV is empty!")

df = pd.read_csv(INPUT_FILE, encoding="cp1252")

print("Dataset loaded successfully!")
print("Original rows:", len(df))

# =====================================
# 3. CHECK REQUIRED COLUMNS
# =====================================

required_columns = [
    "InvoiceNo",
    "StockCode",
    "Description",
    "Quantity",
    "InvoiceDate",
    "UnitPrice",
    "CustomerID",
    "Country"
]

missing_columns = [
    col for col in required_columns
    if col not in df.columns
]

if missing_columns:
    raise ValueError(
        f"Missing columns: {missing_columns}"
    )

# =====================================
# 4. INITIAL VALIDATION
# =====================================

original_rows = len(df)

initial_duplicates = int(df.duplicated().sum())

initial_missing = df.isnull().sum()

# =====================================
# 5. DATA CLEANING
# =====================================

df["Quantity"] = pd.to_numeric(
    df["Quantity"], errors="coerce"
)

df["UnitPrice"] = pd.to_numeric(
    df["UnitPrice"], errors="coerce"
)

df["InvoiceDate"] = pd.to_datetime(
    df["InvoiceDate"], errors="coerce"
)

# Remove exact duplicate records
df = df.drop_duplicates().copy()

# Fill missing product descriptions
df["Description"] = (
    df["Description"].fillna("Unknown")
)

# Keep rows with valid sales information
df = df.dropna(
    subset=["InvoiceNo", "Quantity",
            "UnitPrice", "InvoiceDate"]
).copy()

cleaned_rows = len(df)

# =====================================
# 6. SALES CALCULATION
# =====================================

df["InvoiceNo"] = df["InvoiceNo"].astype(str)

df["Sales"] = df["Quantity"] * df["UnitPrice"]

# Identify cancelled invoices
df["IsCancelled"] = df["InvoiceNo"].str.startswith("C")

# Valid positive sales rows
valid_sales = df[
    (~df["IsCancelled"]) &
    (df["Quantity"] > 0) &
    (df["UnitPrice"] > 0)
].copy()

# =====================================
# 7. MONTHLY SALES
# =====================================

valid_sales["Month"] = (
    valid_sales["InvoiceDate"]
    .dt.to_period("M")
    .astype(str)
)

monthly_sales = (
    valid_sales.groupby("Month", as_index=False)
    .agg(
        Total_Transactions=("InvoiceNo", "nunique"),
        Total_Quantity=("Quantity", "sum"),
        Net_Sales=("Sales", "sum")
    )
)

# =====================================
# 8. COUNTRY SALES
# =====================================

country_sales = (
    valid_sales.groupby("Country", as_index=False)
    .agg(
        Total_Quantity=("Quantity", "sum"),
        Net_Sales=("Sales", "sum")
    )
    .sort_values("Net_Sales", ascending=False)
)

# =====================================
# 9. PRODUCT SALES
# =====================================

product_sales = (
    valid_sales.groupby(
        ["StockCode", "Description"],
        as_index=False
    )
    .agg(
        Total_Quantity=("Quantity", "sum"),
        Net_Sales=("Sales", "sum")
    )
    .sort_values("Net_Sales", ascending=False)
)

# =====================================
# 10. SUMMARY
# =====================================

total_sales = valid_sales["Sales"].sum()

summary = pd.DataFrame({
    "Metric": [
        "Original Rows",
        "Rows After Cleaning",
        "Duplicate Rows Found",
        "Missing Description Values",
        "Missing CustomerID Values",
        "Valid Sales Rows",
        "Cancelled Invoice Rows",
        "Net Sales"
    ],
    "Value": [
        original_rows,
        cleaned_rows,
        initial_duplicates,
        int(initial_missing["Description"]),
        int(initial_missing["CustomerID"]),
        len(valid_sales),
        int(df["IsCancelled"].sum()),
        round(total_sales, 2)
    ]
})

# =====================================
# 11. VALIDATION REPORT
# =====================================

validation = pd.DataFrame({
    "Test Case": [
        "Normal input",
        "Duplicate records",
        "Missing descriptions",
        "Missing customer IDs",
        "Cancelled invoices",
        "Invalid quantity or price"
    ],
    "Expected Result": [
        "Dataset loads successfully",
        "Exact duplicates removed",
        "Description filled as Unknown",
        "Rows retained",
        "Cancelled invoices excluded",
        "Invalid sales excluded"
    ],
    "Observed Result": [
        f"{original_rows} rows loaded",
        f"{initial_duplicates} duplicates found",
        f"{int(initial_missing['Description'])} missing",
        f"{int(initial_missing['CustomerID'])} missing",
        f"{int(df['IsCancelled'].sum())} cancelled rows found",
        "Non-positive quantity/price excluded"
    ]
})

# =====================================
# 12. SAVE EXCEL REPORT
# =====================================

output_file = OUTPUT_DIR / "sales_analysis.xlsx"

with pd.ExcelWriter(
    output_file,
    engine="openpyxl"
) as writer:

    summary.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

    monthly_sales.to_excel(
        writer,
        sheet_name="Monthly Sales",
        index=False
    )

    country_sales.to_excel(
        writer,
        sheet_name="Country Sales",
        index=False
    )

    product_sales.to_excel(
        writer,
        sheet_name="Product Sales",
        index=False
    )

    validation.to_excel(
        writer,
        sheet_name="Validation",
        index=False
    )

# =====================================
# 13. FINDINGS REPORT
# =====================================

top_country = country_sales.iloc[0]

top_product = product_sales.iloc[0]

top_month = monthly_sales.loc[
    monthly_sales["Net_Sales"].idxmax()
]

report_file = OUTPUT_DIR / "findings.txt"

with open(
    report_file,
    "w",
    encoding="utf-8"
) as file:

    file.write("SALES ANALYSIS REPORT\n")
    file.write("=====================\n\n")

    file.write(f"Original rows: {original_rows}\n")
    file.write(f"Cleaned rows: {cleaned_rows}\n")
    file.write(f"Valid sales rows: {len(valid_sales)}\n")
    file.write(f"Net sales: {total_sales:.2f}\n\n")

    file.write("KEY FINDINGS\n")
    file.write("------------\n")

    file.write(
        f"1. Highest sales country: "
        f"{top_country['Country']}\n"
    )

    file.write(
        f"2. Highest sales product: "
        f"{top_product['Description']}\n"
    )

    file.write(
        f"3. Highest sales month: "
        f"{top_month['Month']}\n\n"
    )

    file.write("LIMITATIONS\n")
    file.write("-----------\n")

    file.write(
        "UnitCost is not available. "
        "Gross Profit and Gross Margin cannot be calculated.\n"
    )

    file.write(
        "Category is not available. "
        "Category-wise analysis cannot be calculated.\n"
    )

    file.write(
        "Returned flag is not available. "
        "The assignment return-rate definition cannot be calculated.\n"
    )

# =====================================
# 14. FINAL STATUS
# =====================================

print("\nANALYSIS COMPLETED SUCCESSFULLY!")

print("Original rows:", original_rows)
print("Cleaned rows:", cleaned_rows)
print("Valid sales rows:", len(valid_sales))
print("Net Sales:", round(total_sales, 2))

print("\nFiles created:")
print(output_file)
print(report_file)

print("\nAll done!")
