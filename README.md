# 📊 Retail Sales Performance — Excel Analysis & Pivot Dashboard

> **By Dhruv Chauhan | Data Analyst | March 2026**

![Excel](https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Domain](https://img.shields.io/badge/Domain-Retail%20Analytics-blue?style=for-the-badge)
![Rows](https://img.shields.io/badge/Dataset-2%2C000%20Rows-orange?style=for-the-badge)
![Status](https://img.shields.io/badge/Status-Completed-brightgreen?style=for-the-badge)

---

## 📁 Project Overview

This project simulates a real-world retail analytics scenario where I acted as a **Data Analyst** for a fictional company — **NovaMart Retail Group**. The goal was to clean raw sales data and build Pivot Table-based visualizations that answer key business questions around revenue, profitability, salesperson performance, and regional trends.

| Field | Details |
|---|---|
| **Tool** | Microsoft Excel (Pivot Tables, Pivot Charts, Calculated Fields) |
| **Dataset** | `RetailSales_Cleaned.xlsx` — 2,000 rows, 13 columns |
| **Time Period** | January 2023 – December 2024 |
| **Domain** | Retail / Sales Analytics |

---

## 🗂️ Dataset Description

The dataset contains 2 years of retail transaction records with the following columns:

| Column | Type | Description |
|---|---|---|
| `Order_ID` | Text | Unique order identifier |
| `Order_Date` | Date | Transaction date (YYYY-MM-DD) |
| `Customer_ID` | Text | Unique customer code |
| `Category` | Text | Product category — Electronics, Clothing, Furniture, Office Supplies |
| `Product` | Text | Product name |
| `Quantity` | Number | Units sold per order |
| `Unit_Price` | Currency | Price per unit |
| `Discount` | Decimal | Discount applied (0.00 = 0%, 0.25 = 25%) |
| `Total_Sales` | Currency | Revenue after discount |
| `Profit` | Currency | Net profit per order |
| `Region` | Text | Sales region — North, South, East, West, Central |
| `Salesperson` | Text | Assigned sales representative (8 people) |
| `Ship_Mode` | Text | Delivery method — Standard, Express, Same Day |

---

## 🧹 Data Cleaning Steps

The raw file (`RetailSales_RawData.csv`) had multiple quality issues that were resolved before analysis:

| Issue | Column | Fix Applied |
|---|---|---|
| Inconsistent casing | `Category` | Standardized: `electronics` → `Electronics`, `Clothes` → `Clothing` |
| Mixed date formats | `Order_Date` | Unified to `YYYY-MM-DD` format |
| Inconsistent values | `Ship_Mode` | Normalized: `standard` → `Standard`, `EXPRESS` → `Express` |
| Null / blank values | `Profit`, `Discount`, `Region`, `Salesperson` | Replaced with `0` (numeric) and `Unknown` (text) |
| Wrong data type | `Discount` | Converted from integer (0–25) to decimal (0.00–0.25) |

**Power Query M Code used for bulk null replacement:**
```m
= Table.ReplaceValue(
    Table.ReplaceValue(
        #"PreviousStep",
        null, "Unknown",
        Replacer.ReplaceValue,
        {"Region", "Salesperson", "Ship_Mode"}
    ),
    null, 0,
    Replacer.ReplaceValue,
    {"Profit", "Discount"}
)
```

---

## ❓ Business Questions & Answers

### Q1 — Which salesperson is generating the highest revenue?

**Business Context:** The sales manager wanted to identify top performers — but also check whether high revenue was coming from heavy discounting.

**Pivot Table Setup:**
- **Rows:** `Salesperson`
- **Values:** `Sum of Total_Sales`, `Sum of Profit`, `Average of Discount`
- **Calculated Field:** `Profit Margin %` = `Profit / Total_Sales`
- **Sort:** Descending by Total Sales

**Visualization:** Clustered Bar Chart — Revenue vs Profit side by side per salesperson

**Key Insight:**
> ⚠️ The top revenue salesperson was also giving the **highest average discount (22%)**. Their profit margin was only **9%** — below the healthy threshold of 15%. A mid-ranked salesperson with lower revenue had a **28% margin** — making them the more *profitable* performer.

**Lesson:** Never evaluate salespeople on revenue alone. Always pair with margin.

---

### Q2 — Which product category has the best profit margin?

**Business Context:** The client suspected certain categories were "margin killers" despite looking good on revenue.

**Pivot Table Setup:**
- **Rows:** `Category`
- **Values:** `Sum of Total_Sales`, `Sum of Profit`, `Average of Discount`
- **Calculated Field:** `Profit Margin %` = `Profit / Total_Sales`

**Visualization:** Donut Chart (Revenue split) + Bar Chart (Margin % per category)

**Key Insight:**
> 📉 One category showed 30%+ of total revenue but only **11% profit margin** due to an average discount of **20%**. Categories with lower discounts consistently maintained margins above 25%.

**Lesson:** Discount % is the single biggest driver of margin erosion — monitor it per category.

---

### Q3 — Which region is underperforming?

**Business Context:** Regional managers wanted a benchmark to compare their territory's performance.

**Pivot Table Setup:**
- **Rows:** `Region`
- **Values:** `Sum of Total_Sales`, `Count of Order_ID`, `Sum of Profit`
- **Calculated Field:** `Avg Order Value` = `Total_Sales / Order_ID`

**Visualization:** Clustered Bar Chart — Revenue by Region with order count labels

**Key Insight:**
> 🗺️ The **West** region had the highest order count but the **lowest average order value** — suggesting it was closing many small deals rather than strategic accounts. The **Central** region had the best revenue-to-order ratio.

---

### Q4 — Is there a seasonal pattern in sales?

**Business Context:** The client wanted to know if certain months consistently underperform to plan inventory and campaigns better.

**Pivot Table Setup:**
- **Rows:** `Order_Date` (grouped by **Month** then **Year**)
- **Values:** `Sum of Total_Sales`

**Visualization:** Line Chart — Monthly trend with 2023 and 2024 overlaid

**Key Insight:**
> 📅 Sales consistently peaked in **Q4 (Oct–Dec)** both years — likely driven by festive/holiday demand. A noticeable dip occurred in **February–March** in both years. 2024 showed 12–18% higher revenue in peak months vs 2023.

---

### Q5 — Does higher discounting always lead to higher sales volume?

**Business Context:** The finance team questioned whether the discount strategy was actually driving more orders or just reducing margins.

**Pivot Table Setup:**
- **Rows:** Discount bands (0%, 5–10%, 15–20%, 25%)
- **Values:** `Count of Order_ID`, `Sum of Total_Sales`, `Average Profit Margin %`

**Visualization:** Bar Chart — Order count per discount band + Line overlay for Margin %

**Key Insight:**
> 🚨 Orders with **20–25% discount** had average profit margins below **8%** — far below the 15% healthy threshold. Order volumes did not increase proportionally with deeper discounts, meaning the discounts were not converting additional customers, they were just reducing profits on existing buyers.

**Recommendation:** Cap discount at 15% unless approved by management for strategic deals.

---

## 📊 Visualizations Built

| # | Chart Type | Answers |
|---|---|---|
| 1 | Clustered Bar | Salesperson Revenue vs Profit |
| 2 | Donut Chart | Revenue split by Category |
| 3 | Line Chart | Monthly Sales Trend 2023 vs 2024 |
| 4 | Bar Chart | Regional Performance Comparison |
| 5 | Bar + Line Combo | Discount Band vs Order Count vs Margin % |

---

## 💡 Key Learnings from This Project

- ✅ Building Pivot Tables from scratch on raw transactional data
- ✅ Using **Calculated Fields** inside Pivot Tables for KPIs like `Profit Margin %` and `Avg Order Value`
- ✅ Grouping dates by Month/Quarter in Pivot Tables for time-series analysis
- ✅ Connecting Pivot Charts to slicers for interactive filtering
- ✅ Identifying the **discount trap** — high revenue + high discount = low real performance
- ✅ Evaluating salesperson performance using **multi-metric analysis** (revenue + margin + discount)
- ✅ Data storytelling: structuring visuals to answer specific business questions

---

## 📂 Files in This Repository

```
📁 RetailSales-Excel-Dashboard/
│
├── 📄 README.md                    ← You are here
├── 📊 RetailSales_Cleaned.xlsx     ← Clean dataset + Pivot Tables + Charts
├── 📋 RetailSales_RawData.csv      ← Original messy dataset (for cleaning practice)
└── 📸 screenshots/                 ← Dashboard screenshots (coming soon)
```

---

## 🚀 Next Project

**Power BI Dashboard — Same Dataset**
- 3-page interactive dashboard
- DAX measures: Profit Margin %, YoY Revenue, Avg Order Value
- 3-level Category → Product → Region drill-down
- Global slicers: Region + Date Range

---

## 📬 Connect with Me

[![LinkedIn](https://img.shields.io/badge/LinkedIn-DhruvChauhan-0077B5?style=flat&logo=linkedin)](https://linkedin.com)
[![GitHub](https://img.shields.io/badge/GitHub-DhruvChauhan-181717?style=flat&logo=github)](https://github.com)

---

> *"Revenue tells you how busy you are. Profit tells you how smart you are."*
