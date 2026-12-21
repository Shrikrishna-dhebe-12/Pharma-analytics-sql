
import sqlite3
import pandas as pd
from pathlib import Path
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

INPUT_FILE = Path("medical_pharmaceutical_messy_310_rows.csv")
OUTPUT_FILE = Path("Pharmacy_Final_Report.xlsx")

NUMERIC_COLUMNS = [
    "Quantity",
    "Unit_Price",
    "Discount",
    "Total_Amount",
    "Stock_Available"
]

DATE_COLUMNS = ["Sale_Date", "Expiry_Date"]

if not INPUT_FILE.exists():
    raise FileNotFoundError(f"Input file not found: {INPUT_FILE}")

df = pd.read_csv(INPUT_FILE)
original_rows = len(df)

for col in df.select_dtypes(include="object").columns:
    df[col] = df[col].str.strip().replace("", pd.NA)

for col in NUMERIC_COLUMNS:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors="coerce")

for col in DATE_COLUMNS:
    if col in df.columns:
        df[col] = pd.to_datetime(df[col], errors="coerce")

df = df.drop_duplicates().copy()

if "Discount" in df.columns:
    if df["Discount"].dropna().gt(1).any():
        df["Discount"] = df["Discount"] / 100

for col in ["Quantity", "Unit_Price", "Stock_Available"]:
    if col in df.columns:
        df.loc[df[col] < 0, col] = pd.NA

conn = sqlite3.connect(":memory:")

df.to_sql(
    "pharmacy_sales",
    conn,
    index=False,
    if_exists="replace"
)

queries = {
    "Monthwise_Revenue": """
        SELECT
            strftime('%Y-%m', Sale_Date) AS Sale_Month,
            ROUND(SUM(Total_Amount), 2) AS Revenue
        FROM pharmacy_sales
        GROUP BY Sale_Month
        ORDER BY Sale_Month
    """,

    "Expiring_2027": """
        SELECT Drug_Name, Batch_No, Expiry_Date
        FROM pharmacy_sales
        WHERE Expiry_Date >= '2027-01-01'
          AND Expiry_Date < '2028-01-01'
        ORDER BY Expiry_Date
    """,

    "Low_Stock": """
        SELECT Drug_Name, Stock_Available
        FROM pharmacy_sales
        WHERE Stock_Available < 50
        ORDER BY Stock_Available
    """,

    "Expiry_LowStock": """
        SELECT Drug_Name, Stock_Available, Expiry_Date
        FROM pharmacy_sales
        WHERE Stock_Available < 50
          AND Expiry_Date < '2028-01-01'
        ORDER BY Expiry_Date
    """,

    "Daily_Revenue": """
        SELECT
            Sale_Date,
            ROUND(SUM(Total_Amount), 2) AS Daily_Revenue
        FROM pharmacy_sales
        GROUP BY Sale_Date
        ORDER BY Sale_Date
    """,

    "Subquery_HighSales": """
        SELECT Drug_Name, Total_Amount
        FROM pharmacy_sales
        WHERE Total_Amount > (
            SELECT AVG(Total_Amount)
            FROM pharmacy_sales
        )
        ORDER BY Total_Amount DESC
    """,

    "Distinct_Cities": """
        SELECT DISTINCT Pharmacy_City
        FROM pharmacy_sales
        ORDER BY Pharmacy_City
    """,

    "String_Functions": """
        SELECT
            Drug_Name,
            UPPER(Drug_Name) AS Upper_Name,
            LOWER(Drug_Name) AS Lower_Name,
            LENGTH(Drug_Name) AS Name_Length
        FROM pharmacy_sales
    """,

    "Calculated_Columns": """
        SELECT
            Drug_Name,
            Quantity,
            Unit_Price,
            Discount,
            ROUND(Quantity * Unit_Price, 2) AS Gross_Amount,
            ROUND(Quantity * Unit_Price * Discount, 2) AS Discount_Amount,
            ROUND(Quantity * Unit_Price * (1 - Discount), 2) AS Final_Amount
        FROM pharmacy_sales
    """,

    "Ranking_Sales": """
        SELECT
            Drug_Name,
            Total_Amount,
            RANK() OVER (
                ORDER BY Total_Amount DESC
            ) AS Sales_Rank
        FROM pharmacy_sales
    """,

    "Top3_Medicines": """
        SELECT
            Drug_Name,
            ROUND(SUM(Total_Amount), 2) AS Revenue
        FROM pharmacy_sales
        GROUP BY Drug_Name
        ORDER BY Revenue DESC
        LIMIT 3
    """,

    "Business_Analysis": """
        SELECT
            Category,
            ROUND(SUM(Total_Amount), 2) AS Revenue,
            COUNT(*) AS Transactions
        FROM pharmacy_sales
        GROUP BY Category
        ORDER BY Revenue DESC
    """,

    "Inventory_Analysis": """
        SELECT
            Drug_Name,
            Stock_Available,
            CASE
                WHEN Stock_Available < 50 THEN 'Low Stock'
                WHEN Stock_Available <= 100 THEN 'Medium Stock'
                ELSE 'High Stock'
            END AS Stock_Status
        FROM pharmacy_sales
        ORDER BY Stock_Available
    """,

    "Prescription_Analysis": """
        SELECT
            Prescription,
            COUNT(*) AS Total_Sales,
            ROUND(SUM(Total_Amount), 2) AS Revenue
        FROM pharmacy_sales
        GROUP BY Prescription
    """,

    "Payment_Analysis": """
        SELECT
            Payment_Method,
            COUNT(*) AS Transactions,
            ROUND(SUM(Total_Amount), 2) AS Revenue,
            ROUND(AVG(Total_Amount), 2) AS Average_Transaction
        FROM pharmacy_sales
        GROUP BY Payment_Method
        ORDER BY Revenue DESC
    """,

    "Final_KPI": """
        SELECT
            COUNT(DISTINCT Invoice_ID) AS Total_Invoices,
            COUNT(DISTINCT Patient_ID) AS Total_Patients,
            COUNT(DISTINCT Drug_Name) AS Unique_Drugs,
            SUM(Quantity) AS Total_Units_Sold,
            ROUND(SUM(Total_Amount), 2) AS Total_Revenue,
            ROUND(AVG(Total_Amount), 2) AS Average_Invoice_Value,
            MAX(Total_Amount) AS Highest_Invoice,
            MIN(Total_Amount) AS Lowest_Invoice
        FROM pharmacy_sales
    """,

    "City_Analysis": """
        SELECT
            Pharmacy_City,
            COUNT(*) AS Transactions,
            ROUND(SUM(Total_Amount), 2) AS Revenue
        FROM pharmacy_sales
        GROUP BY Pharmacy_City
        ORDER BY Revenue DESC
    """,

    "Monthly_Transactions": """
        SELECT
            strftime('%Y-%m', Sale_Date) AS Sale_Month,
            COUNT(*) AS Transactions,
            ROUND(AVG(Total_Amount), 2) AS Average_Sale
        FROM pharmacy_sales
        GROUP BY Sale_Month
        ORDER BY Sale_Month
    """,

    "Expiry_Risk": """
        SELECT
            Drug_Name,
            Batch_No,
            Expiry_Date,
            Stock_Available,
            CASE
                WHEN Expiry_Date < date('now') THEN 'Expired'
                WHEN Expiry_Date <= date('now', '+90 days') THEN 'Critical'
                WHEN Expiry_Date <= date('now', '+180 days') THEN 'Warning'
                ELSE 'Safe'
            END AS Expiry_Status
        FROM pharmacy_sales
        WHERE Expiry_Date IS NOT NULL
        ORDER BY Expiry_Date
    """
}

results = {}

try:
    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl",
        datetime_format="YYYY-MM-DD"
    ) as writer:

        df.to_excel(
            writer,
            sheet_name="Clean_Data",
            index=False
        )

        for sheet_name, query in queries.items():
            try:
                result = pd.read_sql_query(query, conn)
            except Exception as error:
                result = pd.DataFrame({"Error": [str(error)]})

            result.to_excel(
                writer,
                sheet_name=sheet_name[:31],
                index=False
            )

            results[sheet_name] = len(result)

        workbook = writer.book

        for worksheet in workbook.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for cell in worksheet[1]:
                cell.font = Font(
                    bold=True,
                    color="FFFFFF",
                    size=11
                )
                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="1F4E78"
                )
                cell.alignment = Alignment(horizontal="center")

            for column in worksheet.columns:
                max_length = max(
                    (len(str(cell.value)) for cell in column if cell.value is not None),
                    default=0
                )

                column_letter = get_column_letter(column[0].column)
                worksheet.column_dimensions[column_letter].width = min(
                    max_length + 4, 40
                )

            for row in worksheet.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(vertical="center")

finally:
    conn.close()

print("\n" + "=" * 50)
print("PHARMACY DATA ANALYSIS COMPLETED")
print("=" * 50)
print(f"Original Rows: {original_rows}")
print(f"Cleaned Rows: {len(df)}")
print(f"Duplicate Rows Removed: {original_rows - len(df)}")
print(f"SQL Reports Created: {len(results)}")

for name, rows in results.items():
    print(f"{name}: {rows} rows")

print(f"\nExcel Report: {OUTPUT_FILE.resolve()}")
print("=" * 50)
