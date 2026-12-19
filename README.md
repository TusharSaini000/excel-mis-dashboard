# Excel MIS Dashboard — Retail Sales Analysis

An Excel MIS (Management Information System) dashboard analysing 600 retail orders from January to June 2026. It answers the kind of questions an MIS Executive reports on every week: total revenue and profit, category and region performance, monthly trend, top products, and instant product-wise lookup.

**Tools:** Microsoft Excel — KPI dashboard, charts, conditional formatting, `SUMIFS` / `COUNTIFS` / `SUMIF` / `COUNTIF`, `XLOOKUP`, Excel Table with filters.

## Dataset

The **Data** sheet contains 600 orders with order date, customer, category, product, region, city, quantity, unit price, discount, revenue and profit.

> This is a **sample / practice dataset created for learning and portfolio purposes** — it is not real company data.

## What's inside

| Sheet | What it does |
|---|---|
| **Dashboard** | One-page MIS view: 5 KPI cards (Total Revenue, Total Profit, Total Orders, Avg Order Value, Profit Margin), Top 5 products table, key insights, and 3 charts — monthly revenue trend, revenue by category, revenue by region. Print-ready (landscape A4). |
| **Data** | The raw 600-row dataset as a formatted Excel Table (`RetailSales`) with filters and frozen header row. |
| **Summary** | MIS summary tables — category-wise, region-wise, month-wise (with month-on-month growth) and product-wise revenue, profit, orders, units, margin and share, with data bars and colour scales. |
| **Lookup** | A product lookup tool: pick a product name from the dropdown and `XLOOKUP` instantly returns its category, orders, units sold, revenue, profit, margin and unit price. |

## How it works (honest note)

The summary tables are built with **`SUMIFS` / `COUNTIFS` formulas** (Pivot-style summaries) rather than static PivotTables, so every figure is a live formula linked to the Data sheet and updates automatically when the data changes. The same applies to the dashboard KPIs and charts — no hard-coded totals anywhere.

## Excel skills demonstrated

- KPI dashboard design with live formula-linked cards
- Pivot-style MIS summaries using `SUMIFS`, `COUNTIFS`, `SUMIF`, `COUNTIF`
- `XLOOKUP` for product lookup (with `IFNA` error handling and a dropdown list)
- Line and bar charts linked to summary ranges
- Conditional formatting — data bars and colour scales
- Excel Table, filters, frozen panes, Indian (₹) number formatting, print setup

## Key findings

- Total revenue was **₹10,61,697** from 600 orders, with profit of **₹3,63,163**, an average order value of **₹1,769** and a profit margin of about **34.2%**.
- **Electronics** was the top category by revenue (₹2,86,272), followed by Home & Kitchen and Sports. Beauty contributed the least.
- The **North** region generated the highest revenue (₹3,54,184), about one-third of total sales.
- The single best-selling product was the **Mixer Grinder** (₹1,33,946), ahead of Smart Watch and Cricket Bat.
- Monthly revenue dipped in February (₹1,41,496), then recovered and peaked in **June (₹2,23,627)**, the strongest month in the period.

## How to use

1. Open `Excel-MIS-Dashboard.xlsx` in Microsoft Excel 365 / 2021 or later (needed for `XLOOKUP`) — it starts on the **Dashboard** sheet.
2. Check the **Summary** sheet for detailed category / region / month / product tables.
3. On the **Lookup** sheet, choose any product from the yellow dropdown cell to see its performance.
4. To refresh with new data, replace or extend the rows on the **Data** sheet and extend the formula ranges accordingly.

## Author

**Tushar Saini** — Data Analyst / MIS Executive, Jaipur
GitHub: [github.com/TusharSaini000](https://github.com/TusharSaini000)
📧 ts8004161@gmail.com
