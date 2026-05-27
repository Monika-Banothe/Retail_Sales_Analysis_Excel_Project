# Retail Sales Analysis — End-to-End Excel Data Analyst Project

An end-to-end data analyst project built entirely in Excel, analyzing 1,000 synthetic retail sales transactions across 4 regions, 5 categories, 15 products, and 200 customers for the year 2024.

**File:** `Retail_Sales_Analysis_Project.xlsx`

---

## Project Goal
Turn raw transactional sales data into actionable business insights using only Excel — covering the full analyst workflow: data cleaning, exploration, KPI building, visualization, and recommendations.

## Business Questions Answered
1. What is overall revenue, profit, and margin performance?
2. How do sales trend month-over-month?
3. Which product categories drive the most revenue and profit?
4. Which regions are top and bottom performers?
5. Who are our most valuable customers?

## Dataset
- **Rows:** 1,000 transactions
- **Period:** Jan – Dec 2024
- **Regions:** North, South, East, West
- **Categories:** Electronics, Clothing, Home & Kitchen, Sports, Books
- **Products:** 15 SKUs
- **Customers:** 200 unique IDs
- **Fields:** Order ID, Date, Customer ID, Region, Category, Product, Units, Unit Price, Cost, Revenue, Profit

## Workbook Structure (9 Sheets)
| # | Sheet | Purpose |
|---|-------|---------|
| 1 | README | Project overview, goals, methodology |
| 2 | Raw_Data | 1,000 raw transactions |
| 3 | Cleaning_Notes | Data preparation steps |
| 4 | Dashboard | KPI cards + Revenue-by-Region bar chart + Category pie chart |
| 5 | Monthly_Trend | Revenue/profit/orders by month with MoM growth + line chart |
| 6 | Category_Analysis | Revenue, profit, margin, units by category (with conditional formatting) |
| 7 | Region_Analysis | Per-region performance with rankings |
| 8 | Top_Customers | Top 20 customers by revenue |
| 9 | Insights | Key findings & business recommendations |

## Excel Skills Demonstrated
- **Formulas:** `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `IFERROR`, `RANK`, `INDEX/MATCH`, `TEXT`, `PROPER`
- **Conditional Formatting:** Color scales for performance comparison
- **Charts:** Bar, pie, and line charts
- **Dashboard Design:** KPI cards and structured layout
- **Data Modeling:** Clean separation of raw data, analysis, and presentation layers
- **Total formulas:** 4,175 — verified with **0 errors**

## How to Use
1. Download `Retail_Sales_Analysis_Project.xlsx`
2. Open in Microsoft Excel (2016+) or LibreOffice Calc
3. Start at the **README** sheet → explore the **Dashboard** → drill into analysis sheets
4. All formulas are live — edit `Raw_Data` to see analyses update automatically

## Key Insights (Preview)
- Highest-performing region and category identified with margin analysis
- Clear seasonal trends visible in monthly revenue
- Top 20 customers contribute a disproportionate share of revenue (Pareto pattern)

## Tech Stack
- Microsoft Excel / LibreOffice Calc
- Synthetic dataset generated with Python (`openpyxl`)

## License
MIT — free to use for learning, portfolios, and teaching.

---
*Built as a portfolio-ready end-to-end Excel data analyst project.*
