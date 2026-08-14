# 📊 Pharma Sales Dashboard

## 📌 Overview
This repository contains a **Pharma Sales Dashboard** project built for analyzing pharmaceutical sales data.  
It integrates **CSV datasets** and **SQL queries** to generate insights such as revenue trends, category breakdowns, payment methods, and prescription analysis.

---

## ⚙️ Features
- **Dashboard KPIs**  
  - Total Revenue  
  - Total Orders  
  - Total Customers  
  - Total Pharmacies  
  - Total Prescriptions  

- **Visualizations**  
  - Monthly Revenue Trend  
  - Revenue by Category  
  - Revenue by Pharmacy City  
  - Revenue by Prescription Type  
  - Total Sales by Payment Method  
  - Stock Availability by Drug Name  
  - Expiry Date Tracking  

---

## 📂 Data Sources
- **CSV Files**: Raw pharma sales data (orders, customers, pharmacies, prescriptions, drugs).  
- **SQL Queries**: Used to clean, transform, and aggregate data for dashboard visuals.  

---

## 🗄️ SQL Queries Used
Here are some of the key queries we worked on:

1. **Insert Data into Pharmacy Sales Table**
```sql
INSERT INTO pharmacy_sales VALUES (...);
```

2. **Revenue by Payment Method**
```sql
SELECT Payment_Method, SUM(Total_Revenue) AS Revenue
FROM pharmacy_sales
GROUP BY Payment_Method;
```

3. **Revenue by Prescription**
```sql
SELECT Prescription, SUM(Total_Amount) AS Revenue
FROM pharmacy_sales
GROUP BY Prescription;
```

4. **Revenue by Pharmacy City**
```sql
SELECT Pharmacy_City, SUM(Total_Revenue) AS Revenue
FROM pharmacy_sales
GROUP BY Pharmacy_City;
```

5. **Revenue by Category**
```sql
SELECT Category, SUM(Revenue) AS Total_Revenue
FROM pharmacy_sales
GROUP BY Category;
```

6. **Monthly Revenue Trend**
```sql
SELECT Month, SUM(Revenue) AS Monthly_Revenue
FROM pharmacy_sales
GROUP BY Month
ORDER BY Month;
```

---

## 📊 Dashboard Snapshot
- KPIs at the top for quick overview  
- Charts for revenue, category, city, and payment method  
- Tables for stock availability and batch tracking

---
<img width="801" height="452" alt="image" src="https://github.com/user-attachments/assets/37f9947b-a3fa-4f95-aad8-d11b715a6b54" />


## 🚀 How to Run
1. Load CSV data into your SQL database.  
2. Run the queries listed above to generate aggregated tables.  
3. Connect the data source to **Power BI / Tableau / Excel Dashboard**.  
4. Visualize and interact with pharma sales insights.  

---

## ✅ Next Steps
- Add more advanced queries (e.g., quarterly revenue, top drugs by sales).  
- Automate CSV ingestion with Python scripts.  
- Enhance dashboard with drill‑down filters.  

---

