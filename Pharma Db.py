import pandas as pd
import sqlite3

# Step 1: Load and clean CSV
df = pd.read_csv("medical_pharmaceutical_messy_310_rows.csv")

# Clean data (spaces trim + NULL handle + quotes escape)
df = df.map(lambda x: x.strip() if isinstance(x, str) else x)
df = df.replace({pd.NA: None})
df['Manufacturer'] = df['Manufacturer'].str.replace("'", "''")

# Step 2: Create SQLite in-memory DB
conn = sqlite3.connect(":memory:")
df.to_sql("pharmacy_sales", conn, index=False, if_exists="replace")

# Step 3: Define all queries
queries = {
    "Monthwise_Revenue": """
        SELECT strftime('%Y-%m', Sale_Date) AS Sale_Month,
               SUM(Total_Amount) AS Revenue
        FROM pharmacy_sales
        GROUP BY Sale_Month
        ORDER BY Sale_Month;
    """,
    "Expiring_2027": """
        SELECT Drug_Name, Batch_No, Expiry_Date
        FROM pharmacy_sales
        WHERE Expiry_Date < '2028-01-01'
        ORDER BY Expiry_Date;
    """,
    "Low_Stock": """
        SELECT Drug_Name, Stock_Available
        FROM pharmacy_sales
        WHERE Stock_Available < 50
        ORDER BY Stock_Available ASC;
    """,
    "Expiry_LowStock": """
        SELECT Drug_Name, Stock_Available, Expiry_Date
        FROM pharmacy_sales
        WHERE Stock_Available < 50
          AND Expiry_Date < '2028-01-01';
    """,
    "Daily_Revenue": """
        SELECT Sale_Date, SUM(Total_Amount) AS Daily_Revenue
        FROM pharmacy_sales
        GROUP BY Sale_Date
        ORDER BY Sale_Date;
    """,
    "Subquery_HighSales": """
        SELECT Drug_Name, Total_Amount
        FROM pharmacy_sales
        WHERE Total_Amount > (SELECT AVG(Total_Amount) FROM pharmacy_sales);
    """,
    "Distinct_Cities": "SELECT DISTINCT Pharmacy_City FROM pharmacy_sales;",
    "String_Functions": """
        SELECT Drug_Name, UPPER(Drug_Name) AS Upper_Name,
               LOWER(Drug_Name) AS Lower_Name,
               LENGTH(Drug_Name) AS Name_Length
        FROM pharmacy_sales;
    """,
    "Calculated_Columns": """
        SELECT Drug_Name,
               Quantity,
               Unit_Price,
               Quantity * Unit_Price AS Gross_Amount,
               (Quantity * Unit_Price * Discount) AS Discount_Amount,
               Quantity * Unit_Price * (1 - Discount) AS Final_Amount
        FROM pharmacy_sales;
    """,
    "Ranking_Sales": """
        SELECT Drug_Name, Total_Amount,
               RANK() OVER (ORDER BY Total_Amount DESC) AS Sales_Rank
        FROM pharmacy_sales;
    """,
    "Top3_Medicines": """
        SELECT Drug_Name, SUM(Total_Amount) AS Revenue
        FROM pharmacy_sales
        GROUP BY Drug_Name
        ORDER BY Revenue DESC
        LIMIT 3;
    """,
    "Business_Analysis": """
        SELECT Category, SUM(Total_Amount) AS Revenue
        FROM pharmacy_sales
        GROUP BY Category
        ORDER BY Revenue DESC;
    """,
    "Inventory_Analysis": """
        SELECT Drug_Name, Stock_Available,
               CASE
                   WHEN Stock_Available < 50 THEN 'Low Stock'
                   WHEN Stock_Available <= 100 THEN 'Medium Stock'
                   ELSE 'High Stock'
               END AS Stock_Status
        FROM pharmacy_sales;
    """,
    "Prescription_Analysis": """
        SELECT Prescription, COUNT(*) AS Total_Sales,
               SUM(Total_Amount) AS Revenue
        FROM pharmacy_sales
        GROUP BY Prescription;
    """,
    "Payment_Analysis": """
        SELECT Payment_Method,
               COUNT(*) AS Transactions,
               SUM(Total_Amount) AS Revenue,
               AVG(Total_Amount) AS Average_Transaction
        FROM pharmacy_sales
        GROUP BY Payment_Method
        ORDER BY Revenue DESC;
    """,
    "Final_KPI": """
        SELECT COUNT(DISTINCT Invoice_ID) AS Total_Invoices,
               COUNT(DISTINCT Patient_ID) AS Total_Patients,
               COUNT(DISTINCT Drug_Name) AS Unique_Drugs,
               SUM(Quantity) AS Total_Units_Sold,
               SUM(Total_Amount) AS Total_Revenue,
               AVG(Total_Amount) AS Average_Invoice_Value,
               MAX(Total_Amount) AS Highest_Invoice,
               MIN(Total_Amount) AS Lowest_Invoice
        FROM pharmacy_sales;
    """
}

# Step 4: Run queries and collect results
results = {}
for name, q in queries.items():
    try:
        results[name] = pd.read_sql_query(q, conn)
    except Exception as e:
        results[name] = pd.DataFrame({"Error": [str(e)]})

# Step 5: Save everything to Excel
with pd.ExcelWriter("Pharmacy_Final_Report.xlsx") as writer:
    df.to_excel(writer, sheet_name="Clean_Data", index=False)
    for name, data in results.items():
        data.to_excel(writer, sheet_name=name, index=False)

print("✅ Final Excel तयार झालं आहे: Pharmacy_Final_Report.xlsx")
