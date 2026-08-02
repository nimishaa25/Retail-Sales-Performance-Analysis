# Retail-Sales-Performance-Analysis

## 📌 Project Overview

This project is an end-to-end **Retail Sales Performance Analysis Dashboard** built entirely in **Microsoft Excel**. It demonstrates practical Excel skills commonly required for **Data Analyst** roles, including data cleaning, lookup functions, feature engineering, Pivot Tables, Pivot Charts, KPI reporting, interactive dashboards, and business insights.

The project analyzes retail sales data from the **Sample Superstore** dataset to identify trends, profitability, customer performance, discount impact, and regional sales performance.

---

## 🎯 Objectives

- Analyze retail sales performance across different regions and product categories.
- Identify top-performing customers and loss-making product categories.
- Measure the impact of discounts on profitability.
- Build an interactive dashboard for business decision-making.
- Demonstrate advanced Excel techniques used in real-world analytics projects.

---

## 📂 Workbook Structure

```
Retail_Sales_Analysis.xlsx
│
├── Raw_Data
│     Original dataset (untouched)
│
├── Cleaned_Data
│     Cleaned dataset with calculated columns
│
├── Lookup_Tables
│     Customer Tier and Regional Manager lookup tables
│
├── Pivot_Analysis
│     Pivot Tables and Pivot Charts
│
├── Dashboard
│     Interactive executive dashboard
│
└── Insights_Summary
      Business findings and recommendations
```

---

# 📊 Dataset

**Dataset:** Sample Superstore

The dataset contains approximately **10,000 retail transactions** including:

- Order ID
- Order Date
- Ship Date
- Customer Information
- Region
- Product Category
- Sales
- Quantity
- Discount
- Profit

---

# 🧹 Data Cleaning

The following validation and cleaning steps were performed:

- Verified duplicate records
- Checked missing values
- Validated date formats
- Ensured numeric fields were correctly formatted
- Maintained original data in the `Raw_Data` sheet
- Performed all transformations in `Cleaned_Data`

---

# 🧮 Excel Functions Used

## Lookup Functions

### XLOOKUP

Used to retrieve Customer Tier.

Example:

```excel
=XLOOKUP([@[Customer ID]],Lookup_Tables!E:E,Lookup_Tables!G:G)
```

---

### INDEX + MATCH

Used to retrieve Regional Manager.

Example:

```excel
=INDEX(Lookup_Tables!B:B,
MATCH([@Region],Lookup_Tables!A:A,0))
```

---

## SUMIFS

Used to calculate each customer's total historical sales.

Example:

```excel
=SUMIFS(tblSales[Sales],tblSales[Customer ID],[@[Customer ID]])
```

---

## IF

Used to classify risky transactions.

Example:

```excel
=IF(AND([@Discount]>0.2,[@Profit]<0),"High Risk","Normal")
```

---

## IFS

Used to categorize discount ranges.

Example:

```excel
=IFS(
[@Discount]<=0.1,"0-10%",
[@Discount]<=0.2,"11-20%",
[@Discount]<=0.3,"21-30%",
TRUE,"30%+"
)
```

---

# 📈 Calculated Columns

Additional business metrics were created:

- Profit Margin %
- Order-to-Ship Days
- Customer Tier
- Regional Manager
- Discount Impact Flag
- Discount Bucket

---

# 📊 Pivot Table Analysis

Five business-focused Pivot Tables were created.

## 1. Sales & Profit by Region

Analyzes:

- Revenue by Region
- Profit by Region
- Category-wise performance

---

## 2. Monthly Sales Trend

Analyzes:

- Monthly sales performance
- Seasonal trends
- Year-over-year growth

---

## 3. Top 10 Customers

Ranks customers based on:

- Revenue
- Profit

---

## 4. Loss-Making Sub-Categories

Identifies product categories generating negative profit.

Examples:

- Tables
- Bookcases
- Supplies

---

## 5. Discount vs Profit Analysis

Analyzes profitability across discount ranges.

Discount Buckets:

- 0–10%
- 11–20%
- 21–30%
- 30%+

---

# 📊 Dashboard Features

The dashboard includes:

- Total Revenue KPI
- Total Profit KPI
- Profit Margin KPI
- Total Orders KPI
- Average Order Value KPI

Interactive visualizations:

- Sales by Region
- Monthly Sales Trend
- Top Customers
- Loss-Making Categories
- Discount vs Profit Analysis

Interactive slicers:

- Region
- Category
- Year

---

# 💼 Business Insights

Key findings from the analysis:

- Technology products generated the highest overall revenue.
- Tables, Bookcases, and Supplies consistently generated losses.
- Higher discount levels significantly reduced average profit.
- Sales showed strong growth from 2015 to 2017 with noticeable seasonal peaks.
- A relatively small group of customers contributed a significant share of total revenue.

---

# 📌 Business Recommendations

- Review pricing strategy for loss-making sub-categories.
- Limit discounts above 20% unless strategically justified.
- Increase marketing investment in Technology products.
- Strengthen customer retention programs for high-value customers.
- Prepare inventory ahead of seasonal demand peaks.

---

# 🛠 Skills Demonstrated

- Microsoft Excel
- Data Cleaning
- Data Validation
- Excel Tables
- XLOOKUP
- INDEX-MATCH
- SUMIFS
- IF
- IFS
- Pivot Tables
- Pivot Charts
- Interactive Slicers
- KPI Dashboard Design
- Business Analysis
- Data Visualization

---

# 📸 Dashboard Preview

> Add a screenshot of your completed dashboard here.

Example:

```
screenshots/dashboard.png
```

---

# 🚀 Future Improvements

Potential enhancements include:

- Power Query automation
- Dynamic conditional formatting
- Sparklines
- Forecasting
- Power Pivot
- Power BI version of the dashboard
- SQL backend integration

---

# 📚 Tools Used

- Microsoft Excel 365
- Sample Superstore Dataset

---

# 👩‍💻 Author

**Nimisha Bhamare**

Final Year Electronics & Telecommunication Engineering Student

Honours in Data Science

Aspiring Data Analyst | Excel | SQL | Power BI | Python

---

## ⭐ If you found this project useful, feel free to star the repository!
