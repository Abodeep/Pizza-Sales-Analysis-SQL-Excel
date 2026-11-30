# Pizza Sales Analysis & Interactive Dashboard (SQL Server & Excel)

![Pizza Sales Dashboard](img/dashboard.PNG)

Interactive end-to-end sales analytics solution built with **SQL Server (T-SQL)**, **Power Query**, **PivotTables**, and a **VBA reset macro** — turning **48,620 order lines** into actionable insights on peak demand windows, product performance, and revenue drivers.

---

## 1. Business Problem
A pizza business processing ~21,350 orders annually needs clear, data-backed answers to core operational questions:
* **Demand & Staffing:** When is order volume highest, so kitchen prep and delivery capacity can match peak hours?
* **Revenue Drivers:** Which pizza categories, sizes, and menu items generate the most revenue?
* **Menu Optimization:** Which products carry the menu, and which underperformers need promotion or review?
* **Order Value:** How large is a typical order, and where is the opportunity to grow Average Order Value (AOV)?

This project delivers those answers in a dynamic, filterable Excel dashboard that non-technical managers can explore with zero formulas.

---

## 2. Headline KPIs (Full Year 2025)

| KPI | Value |
| :--- | :--- |
| **Total Revenue** | **$817,860** |
| **Total Orders** | **21,350** |
| **Total Pizzas Sold** | **49,574** |
| **Average Order Value (AOV)** | **$38.31** |
| **Average Pizzas per Order** | **2.32** |

*All KPIs were independently validated in SQL Server against the raw transactional table before building the dashboard.*

---

## 3. Key Findings

| # | Finding | Evidence from Data |
| :--- | :--- | :--- |
| **1** | **Demand concentrates in two windows** | **63.9%** of orders occur between **12–2 PM** and **4–8 PM**. Peak single hour is **12 PM** (2,520 orders); **5–7 PM** brings 22.2% of total orders. |
| **2** | **Thursday is busiest; Saturday is quietest** | **Thursday** leads with **3,538 orders** vs. **Saturday** at **2,624 orders** (+34.8% higher on Thursday). |
| **3** | **Orders are predominantly multi-pizza** | **62%** of orders contain 2 or more pizzas (averaging **2.32 pizzas/order**). |
| **4** | **Classic leads volume, mix is balanced** | **Classic** drives **26.9%** of revenue ($220,053) and **30.0%** of units (14,888), followed by Supreme (25.5%), Chicken (24.0%), and Veggie (23.7%). |
| **5** | **Large size is the primary revenue engine** | **Large** accounts for **45.9%** of revenue, Medium **30.5%**, Regular **21.8%**, X-Large **1.7%**, and XX-Large **0.1%**. |
| **6** | **Best-selling ≠ highest-earning** | **The Classic Deluxe** is #1 by units (2,453) but #4 by revenue; Chicken pizzas lead revenue (**Thai Chicken** $43,434, **Barbecue Chicken** $42,768). |
| **7** | **Long tail of weak sellers** | **The Brie Carre** sells only **490 units** (last of 32 items, offered only in Regular size). Bottom 5 items represent just 8.6% of units. |
| **8** | **Steady monthly revenue** | Monthly revenue remains consistent year-round, ranging from **$64.0K** (Oct) to **$72.6K** (Jul). |

---

## 4. Actionable Recommendations
1. **Align Staffing with Peak Windows:** Increase kitchen prep and delivery capacity during **12–2 PM** and **4–8 PM**, especially on **Thursdays**. *Track: order prep time and orders per labor hour.*
2. **Boost Off-Peak & Saturday Volume:** Launch targeted lunch/afternoon combos for **2–4 PM** (~1,470 orders/hr) and weekend promos for **Saturdays**. *Track: order lift vs. prior 4-week baseline.*
3. **Grow AOV via 2-Pizza Bundles:** Since 62% of orders already include 2+ pizzas, introduce a 2-pizza meal deal or side/drink add-on. *Track: AOV (baseline $38.31) and pizzas per order (baseline 2.32).*
4. **Highlight High-Margin/High-Revenue Items:** Feature Chicken pizzas and *The Classic Deluxe* prominently on digital menus and upsell prompts.
5. **Audit Underperforming Menu Items:** Test offering *The Brie Carre* in additional sizes or targeted bundles; replace if volume remains flat.
6. **Pilot XL/XXL Sizes Carefully:** Only *The Greek Pizza* is currently offered in X-Large/XX-Large, explaining their 1.8% share. Pilot larger sizes on top sellers before drawing demand conclusions.

---

## 5. Dataset & Data Quality
* **Volume:** 48,620 order lines covering **21,350 distinct orders**, **32 pizza types**, **4 categories**, and **5 sizes**.
* **Timeframe:** Jan 1, 2025 – Dec 31, 2025 (358 active operating days).
* **Source:** `pizza_sales` table in SQL Server (`Pizza_DB`).
* **Validation Checks:** Zero missing values, zero duplicate `pizza_id` rows, verified `unit_price × quantity = total_price` across all rows, and validated weekday alignment with `order_date`.

---

## 6. Technical Workflow

```text
SQL Server (Pizza_DB.pizza_sales)
        │  KPI, trend & ranking queries (T-SQL)   → Independent metric validation
        ▼
Power Query (Excel)
        │  Standardize size codes (S–XXL), enforce date/time types
        ▼
PivotTables & PivotCharts
        │  8 dynamic visuals mapped to business questions
        ▼
Interactive Dashboard
        │  Custom-styled Slicers (Category, Size) + Date Timeline
        ▼
VBA Macro (ClearAllFilters.bas)
           One-click "Reset All Filters" across all slicers & timeline
```
---

## 7. Repository Structure
 
```text
Pizza-Sales-Analysis-SQL-Excel/
├── README.md
├── Dataset/
│   └── pizza_sales.csv                # Raw transactional dataset (48,620 rows)
├── Excel-Dashboard/
│   └── pizza_sales.xlsm               # Interactive dashboard, PivotTables, Power Query & macro
├── SQL/
│   └── Pizza_Sales_KPI_Queries.sql    # T-SQL validation, KPI & trend queries
├── VBA/
│   └── ClearAllFilters.bas            # VBA script for one-click filter reset
└── Image/
    ├── dashboard.PNG                  # High-resolution dashboard screenshot
    ├── clear-filter.png               # Custom reset filter icon
    └── Pizza_Background.jpg           # Dashboard theme background
```
 
---
 
## 8. How to Explore the Dashboard
 
1. Download `Excel-Dashboard/pizza_sales.xlsm` and open it in **Microsoft Excel (Desktop, Windows)**.
2. Click **Enable Content** when prompted so the *Reset All Filters* macro can run. This is the only macro in the file.
3. Open the **Dashboard** sheet and filter dynamically with the **Pizza Category** slicer, the **Pizza Size** slicer and the **Order Date** timeline. Every KPI and chart updates together.
4. Click the **Reset Filter** icon in the bottom-left control panel to clear all slicers and the timeline in one click.
> **Note on refreshing data:** the Power Query connection points to a local SQL Server database (`Pizza_DB`). *Refresh All* therefore only works on a machine with that database. Slicers, timeline, PivotTables and the reset macro work without it, because the data is stored inside the workbook.
 
---
 
## 9. Limitations
 
- **Single-year scope:** covers 2025 only, so year-over-year growth and multi-year seasonality cannot be evaluated.
- **No cost or customer data:** profit margins, customer retention and order channels (dine-in vs. delivery) are outside the dataset.
- **7 dates with no transactions:** 24–25 Sep, 5 / 12 / 19 / 26 Oct and 25 Dec.
- **Bottom-5 query scope:** the bottom-5 query in the SQL file is filtered to December (`MONTH(order_date) = 12`), while the dashboard's bottom-5 chart covers the full year.
---
 
## 10. Tools & Technologies
 
| Area | Tools |
| :--- | :--- |
| Database & Querying | Microsoft SQL Server (T-SQL) |
| ETL & Data Preparation | Power Query |
| Analysis & Modeling | PivotTables, PivotCharts |
| Visualization & Automation | Excel dashboard, custom Slicers & Timeline, VBA macro |
 
---
 
**Author:** Abdulrhman Apodeep · [LinkedIn](https://www.linkedin.com/in/abdelrahman-abodeep) · [GitHub](https://github.com/abodeep)
