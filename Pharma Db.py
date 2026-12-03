import sqlite3
import pandas as pd

INPUT_FILE = "medical_pharmaceutical_messy_310_rows.csv"
OUTPUT_FILE = "Pharmacy_Final_Report.xlsx"

df = pd.read_csv(INPUT_FILE)

df = (
    df.apply(
        lambda col: col.str.strip()
        if col.dtype == "object"
        else col
    )
    .replace({pd.NA: None})
)

for col in [
    "Quantity",
    "Unit_Price",
    "Discount",
    "Total_Amount",
    "Stock_Available"
]:
    if col in df.columns:
        df[col] = pd.to_numeric(
            df[col],
            errors="coerce"
        )

for col in [
    "Sale_Date",
    "Expiry_Date"
]:
    if col in df.columns:
        df[col] = pd.to_datetime(
            df[col],
            errors="coerce"
        )

df = df.drop_duplicates()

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
            ROUND(SUM(Total_Amount),2) AS Revenue
        FROM pharmacy_sales
        GROUP BY Sale_Month
        ORDER BY Sale_Month
    """,

    "Expiring_2027": """
        SELECT
            Drug_Name,
            Batch_No,
            Expiry_Date
        FROM pharmacy_sales
        WHERE Expiry_Date < '2028-01-01'
        ORDER BY Expiry_Date
    """,

    "Low_Stock": """
        SELECT
            Drug_Name,
            Stock_Available
        FROM pharmacy_sales
        WHERE Stock_Available < 50
        ORDER BY Stock_Available
    """,

    "Expiry_LowStock": """
        SELECT
            Drug_Name,
            Stock_Available,
            Expiry_Date
        FROM pharmacy_sales
        WHERE Stock_Available < 50
          AND Expiry_Date < '2028-01-01'
    """,

    "Daily_Revenue": """
        SELECT
            Sale_Date,
            ROUND(SUM(Total_Amount),2) AS Daily_Revenue
        FROM pharmacy_sales
        GROUP BY Sale_Date
        ORDER BY Sale_Date
    """,

    "Subquery_HighSales": """
        SELECT
            Drug_Name,
            Total_Amount
        FROM pharmacy_sales
        WHERE Total_Amount >
        (
            SELECT AVG(Total_Amount)
            FROM pharmacy_sales
        )
    """,

    "Distinct_Cities": """
        SELECT DISTINCT
            Pharmacy_City
        FROM pharmacy_sales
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
            Quantity * Unit_Price AS Gross_Amount,
            Quantity * Unit_Price * Discount AS Discount_Amount,
            Quantity * Unit_Price * (1 - Discount) AS Final_Amount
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
            ROUND(SUM(Total_Amount),2) AS Revenue
        FROM pharmacy_sales
        GROUP BY Drug_Name
        ORDER BY Revenue DESC
        LIMIT 3
    """,

    "Business_Analysis": """
        SELECT
            Category,
            ROUND(SUM(Total_Amount),2) AS Revenue
        FROM pharmacy_sales
        GROUP BY Category
        ORDER BY Revenue DESC
    """,

    "Inventory_Analysis": """
        SELECT
            Drug_Name,
            Stock_Available,
            CASE
                WHEN Stock_Available < 50
                THEN 'Low Stock'
                WHEN Stock_Available <= 100
                THEN 'Medium Stock'
                ELSE 'High Stock'
            END AS Stock_Status
        FROM pharmacy_sales
    """,

    "Prescription_Analysis": """
        SELECT
            Prescription,
            COUNT(*) AS Total_Sales,
            ROUND(SUM(Total_Amount),2) AS Revenue
        FROM pharmacy_sales
        GROUP BY Prescription
    """,

    "Payment_Analysis": """
        SELECT
            Payment_Method,
            COUNT(*) AS Transactions,
            ROUND(SUM(Total_Amount),2) AS Revenue,
            ROUND(AVG(Total_Amount),2) AS Average_Transaction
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
            ROUND(SUM(Total_Amount),2) AS Total_Revenue,
            ROUND(AVG(Total_Amount),2) AS Average_Invoice_Value,
            MAX(Total_Amount) AS Highest_Invoice,
            MIN(Total_Amount) AS Lowest_Invoice
        FROM pharmacy_sales
    """
}

with pd.ExcelWriter(
    OUTPUT_FILE,
    engine="openpyxl"
) as writer:

    df.to_excel(
        writer,
        sheet_name="Clean_Data",
        index=False
    )

    for sheet_name, query in queries.items():
        try:
            result = pd.read_sql_query(
                query,
                conn
            )
        except Exception as error:
            result = pd.DataFrame(
                {"Error": [str(error)]}
            )

        result.to_excel(
            writer,
            sheet_name=sheet_name[:31],
            index=False
        )

conn.close()

print(
    f"✅ Report generated successfully: {OUTPUT_FILE}"
)
