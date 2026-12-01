# Sales Performance Dashboard - Excel

An interactive sales analysis dashboard built entirely in Microsoft Excel. It turns four years of order data into a one-screen view of sales, profit, geography, customers and products, with slicers for year, category and state.

> **Dataset:** sales data covering **9,993 order lines**, **793 customers**, **1,850 products** and **49 US states and districts**, across 3 product categories and 17 sub-categories (3 January 2014 – 30 December 2017). All figures are in USD.

---

## 📊 Dashboard Preview

![Sales Performance Dashboard](images/sales-analysis-dashboard.png)

The dashboard gives managers a single view of how the business is performing, with slicers to explore the data without touching the underlying tables.

| Component | Type | What it shows |
|---|---|---|
| **KPI cards** | Cards | Total sales, profit, orders and customers |
| **Sales Trend by Year** | Line chart | Sales for each year, 2014 to 2017 |
| **Sales Trend by Month** | Column chart | Sales for each calendar month, summed across all years |
| **Sales & Profit by Category and Sub-Category** | Clustered column chart | Sales and profit side by side for 3 categories and 17 sub-categories |
| **Sales by State** | Filled map | Total sales for every state |
| **Top 5 Customers (Profit)** | Horizontal bar chart | The five most profitable customers |
| **Top 5 Products (Profit)** | Horizontal bar chart | The five most profitable products |
| **Year / Category / State** | Slicers | Filter the charts without editing any data |

---

## 💼 Business Value

Sales teams often know their revenue but not where the profit comes from. Sales figures sit in one report, profit in another, and questions about regions, products or customers turn into manual pivot work. This project shows how one cleaned dataset and a handful of PivotTables can answer those questions in a single view.

**What the dashboard delivers**

- **Profit alongside sales.** Seeing both for every sub-category exposes products that sell well but lose money, which a sales-only report hides.
- **Self-service exploration.** Managers can filter by year, category or state in a click, instead of requesting a new report each time.
- **Focus on what matters.** Top 5 views of customers and products show where profit is concentrated, so retention and stock decisions can be targeted.
- **Seasonality and trend in one place.** Yearly and monthly charts show both the long-term direction and the repeating peaks.
- **Low barrier to adoption.** It runs in Excel, so there is no new software, licensing or training overhead.

**Decisions it can support**

| Business question | Dashboard view | Example decision |
|---|---|---|
| Is the business growing, and when does it peak? | Sales Trend by Year + by Month | Plan inventory, staffing and promotions around peak months |
| Which categories and sub-categories make money? | Sales & Profit by Category and Sub-Category | Review pricing, supplier cost and product mix for loss-making lines |
| Where do sales come from? | Sales by State + State slicer | Focus regional marketing and reduce reliance on a few states |
| Who are the most profitable customers? | Top 5 Customers (Profit) | Prioritise retention and account management |
| Which products drive profit? | Top 5 Products (Profit) | Protect stock availability and feature them in promotions |
| How is the business doing overall? | KPI cards | Track headline performance at a glance |

### Sample insights from the data

These figures come straight from the workbook and can be reproduced with the dashboard's charts and slicers.

| Area | Finding |
|---|---|
| **Overall** | **$2.30M** in sales and **$286.4K** in profit, a **12.5%** profit margin, across 9,993 order lines and 793 customers |
| **Growth** | Sales grew **51.5%** from $484.0K in 2014 to $733.2K in 2017, after a 2.8% dip in 2015, then rose 29.5% in 2016 and 20.4% in 2017 |
| **Seasonality** | **November ($352.5K), December ($325.3K) and September ($307.7K)** are the strongest months and bring in 42.9% of sales. January and February together contribute only 6.7% |
| **Category** | **Technology** leads with 36.4% of sales and **50.8% of profit** (17.4% margin). **Furniture** brings in 32.3% of sales but only **6.4% of profit** (2.5% margin) |
| **Loss-making sub-categories** | **Tables (-$17.7K), Bookcases (-$3.5K) and Supplies (-$1.2K)** lose money despite $368.5K in combined sales |
| **Top profit drivers** | **Copiers ($55.6K), Phones ($44.5K) and Accessories ($41.9K)** are the top three sub-categories by profit |
| **Geography** | **California (19.9%) and New York (13.5%)** together account for a third of sales, and the top five states for 52.0%. Texas is third at 7.4% |
| **Top customers** | The five most profitable customers earn between **$5.4K and $9.0K** each, together only 11.4% of profit, so profit does not depend on any single account |
| **Top products** | The **Canon imageCLASS 2200 Advanced Copier** alone earned $25.2K, or **8.8% of total profit**. The top five products make up 17.0% |

> **Note:** The month chart adds up each calendar month across all four years, so it shows seasonality rather than one year's trend. Use the Year slicer to view a single year.

---

## 🧱 Data Workflow

1. **Define the business problem.** The `Business Problem` sheet states the objective and lists the six analyses performed.
2. **Prepare the data.** The `Cleaned Data` sheet holds the dataset as an Excel Table (`SalesData`) with 11 columns and no blank cells or duplicate rows.
3. **Derive time fields.** `Month` and `Year` are calculated from `Order Date` with formulas.
4. **Summarise** the table with five PivotTables, and a state sales table for the map.
5. **Visualise** the results as PivotCharts and a filled map, and add KPI cards.
6. **Add interactivity** with Year, Category and State slicers.

### Worksheet guide

| Sheet | Purpose |
|---|---|
| `Business Problem` | Project objective and the list of analyses performed |
| `Cleaned Data` | The `SalesData` table (A1:K9994) and the KPI formula block (M2:M14) |
| `Pivot Tables` | Five PivotTables plus the state sales table that feeds the map |
| `Dashboard` | Final dashboard: KPI cards, charts, map and slicers |

### PivotTable guide

| PivotTable | Rows | Values | Feeds |
|---|---|---|---|
| `PivotTable4` | Year | Sum of Sales | Sales Trend by Year |
| `PivotTable6` | Month | Sum of Sales | Sales Trend by Month |
| `PivotTable8` | Category, Sub-Category | Sum of Sales, Sum of Profit | Sales & Profit by Category and Sub-Category |
| `PivotTable9` | Customer Name (Top 5) | Sum of Profit | Top 5 Customers |
| `PivotTable10` | Product Name (Top 5) | Sum of Profit | Top 5 Products |

---

## 🧮 Formula Highlights

Formulas are shown as used in the workbook.

**Derived time fields** (row 2 example): turn each order date into a month label and a year for the PivotTables.

```excel
=TEXT(A2, "mmm")      // Month label, e.g. Jan
=YEAR(A2)             // Year, e.g. 2014
```

**KPI block**: four headline figures, written against the `SalesData` table so they always cover exactly the data rows.

```excel
=SUM(SalesData[Sales])                        // Total sales
=SUM(SalesData[Profit])                       // Total profit
=COUNTA(SalesData[Order Date])                // Total order lines
=COUNTA(UNIQUE(SalesData[Customer Name]))     // Unique customers
```

**Top 5 views**: both Top 5 PivotTables use a *Top 10* value filter set to 5 items by *Sum of Profit*, so they stay ranked by profit whenever the data is refreshed.

---

## 🛠️ Skills Demonstrated

| Category | Skills |
|---|---|
| **Data preparation** | Excel Tables, derived columns, data validation checks (blanks and duplicates), PivotTable source management |
| **Formulas** | `SUM`, `COUNTA`, `UNIQUE`, `TEXT`, `YEAR`, structured table references |
| **Analysis** | PivotTables, Top-N filtering, trend and seasonality analysis, profitability analysis by category and sub-category, geographic analysis |
| **Dashboard design** | PivotCharts, filled map, KPI cards, slicers, layout and formatting |
| **Business intelligence** | Turning raw sales data into KPIs and decision-ready views |

---

## 🚀 Getting Started

1. Download **`Sales Analysis - Workbook.xlsx`** from this repository.
2. Open it in **Microsoft 365 or Excel 2021** (the workbook uses `UNIQUE` and a filled map, which older versions do not support). The desktop app is recommended for full slicer and map support.
3. Enable editing, then go to the **Dashboard** sheet and use the slicers to explore the data.
4. To work from the source data, use the **Cleaned Data** sheet. After changing data, use **Data → Refresh All** to update the PivotTables and charts.

> **Tips:** The Year and Category slicers filter all five PivotCharts. The State slicer filters the Sales & Profit by Category and Sub-Category chart. The KPI cards and the Sales by State map show full-period totals and do not respond to slicers. The map reads from a static table on the `Pivot Tables` sheet (L2:M51), so update that table by hand if the data changes.

---

## 📁 Repository Structure

```text
sales-dashboard-excel/
├── sales-analysis.xlsx              # Final workbook: cleaned data, PivotTables, dashboard
├── raw-data.csv                     # csv file of raw data
├── images/
│   └── sales-analysis-dashboard.png  # Dashboard screenshot used in this README
└── README.md
```

---

## 🔭 Potential Enhancements

- **Link the KPI cards and map to the data** so they respond to slicers and refresh. The cards are currently typed values and the map reads from a static table.
- Add an **Order ID** column to count true unique orders and calculate average order value. The current data has one row per order line.
- Add a **profit margin %** KPI and a margin view by sub-category to make the loss-making lines easier to spot.
- Chart **profit over time** alongside sales. The year and month charts currently show sales only.
- Add **discount and shipping cost** fields, if available in the source data, to explain why some sub-categories lose money.
- Rebuild the reporting layer in **Power BI** for larger datasets and scheduled refresh.

---

## 👤 Author

**Riffansari** · [GitHub](https://github.com/riffansari)

*This project uses sample data for portfolio and learning purposes.*
