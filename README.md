# Sales Data Analysis & Interactive Excel Dashboard

![Microsoft Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Power Query](https://img.shields.io/badge/Power%20Query-M%20Language-2B579A?style=for-the-badge)
![Power Pivot](https://img.shields.io/badge/Power%20Pivot-DAX%20%26%20Star%20Schema-F2C811?style=for-the-badge&logoColor=black)

An end-to-end retail sales analysis project built in **Microsoft Excel** using **Power Query (M)** for automated ETL & data cleaning, **Power Pivot** for relational Star Schema modeling, **DAX** for KPI metrics, and a 6-chart **Executive PivotChart Dashboard** with 3 synchronized slicers.

> **Dataset Note:** This project uses a synthetic practice retail dataset covering a **rolling 12-month period (Dec 6, 2023 – Dec 5, 2024)** across 5 branches, 5 brands, 5 product categories, and 1,000 customer & product records (`997` valid sales orders after cleaning).

---

## Dashboard Preview

![Sales Performance Dashboard](assets/dashboard_preview.png)

*Interactive dashboard featuring 4 dynamic KPI cards (`Total Sales`, `Active Customers`, `Total Orders`, `Avg Order Value`), 6 analytical visuals (`Sales by Brand`, `Monthly Sales Trend`, `Sales by Branch`, `Sales by Category & Brand`, `Sales by Payment Method`, `Top 10 Countries by Sales`), and 3 cross-filtering Slicers (`Brand`, `Payment Method`, `Invoice Tier`).*

---

## Executive KPIs & Key Findings

| Metric | Value | Notes |
| :--- | :--- | :--- |
| **Total Sales** | **$976,459.99** | Combined valid transactions (Dec 2023 – Dec 2024) |
| **Active Customers** | **638 / 1,000 (63.8%)** | Unique purchasing customers (`36.2%` inactive) |
| **Total Orders** | **997** | 62 valid orders from 2023 + 935 from 2024 (3 invalid-date rows removed) |
| **Avg Order Value (AOV)** | **$979.40** | `Total Sales / Total Orders` |
| **Total Quantity Sold** | **10,730 units** | Sum of cleaned order quantities across valid transactions |
| **Top Brand** | **Brand D ($219,828.31)** | `22.5%` of total revenue |
| **Top Category** | **Fashion ($221,302.03)** | `22.7%` of total revenue |
| **Top Branch** | **Branch 3 ($206,833.30)** | `21.2%` of total revenue |
| **Top Payment Method** | **PayPal ($268,474.44)** | `27.5%` of total revenue |

### Analytical Highlights
1. **Brand Performance:** **Brand D** leads at `$219,828.31` (22.5%), closely followed by **Brand B** (`$214,019.38`, 21.9%), while **Brand A** trails at `$164,378.21` (16.8%).
2. **Category Mix:** **Fashion** (`$221,302.03`, 22.7%) and **Electronics** (`$202,035.27`, 20.7%) are the top revenue drivers. Within Fashion, **Brand B** alone contributes `$66,804.32` (30.2% of category revenue).
3. **Branch Balance:** Revenue across the 5 branches is tightly balanced (`18.7%` – `21.2%`), led by **Branch 3** (`$206,833.30`) and **Branch 4** (`$200,794.31`), with **Branch 5** lowest at `$182,583.18`.
4. **Payment Channels & Unused Method:** **PayPal** (`27.5%`) and **Credit Card** (`25.5%`) account for over half of revenue, while **Gift Card** (present in `PaymentMethods`) recorded **$0 (0 transactions)** across the entire period — visibly flagged in the `Payment Method` slicer.
5. **Seasonality & Partial-Month Caveat:** In 2024 (`$908,895.77` total), sales peaked in **January (`$97,353.21`)** and **August (`$94,159.32`)**, while **November (`$74,302.64`)** was the lowest full month. **December 2023 (`$67,564.22`, Dec 6–31)** and **December 2024 (`$9,129.24`, Dec 1–5)** are partial months forming a single rolling 365-day window rather than two full calendar years.

---

## Data Model (Star Schema)

Built in **Power Pivot** with 7 active model tables (`Sales` fact table, 5 dimension tables, and a `Calendar` date table; `2023` & `2024` staging queries remain Connection Only):

```mermaid
erDiagram
    Sales ||--o{ Customers : "CustomerID"
    Sales ||--o{ Products : "ProductID"
    Products ||--o{ Brands : "Brand / BrandName"
    Sales ||--o{ Branchs : "BranchID"
    Sales ||--o{ PaymentMethods : "PaymentMethod"
    Sales ||--o{ Calendar : "Date"
```

### DAX Measures (`Sales` Table)
- `Total Sales = SUM(Sales[TotalAmount])`
- `Active Customers = DISTINCTCOUNT(Sales[CustomerID])`
- `Total Orders = DISTINCTCOUNT(Sales[SaleID])`
- `Avg Order Value = DIVIDE([Total Sales], [Total Orders], 0)`
- `Total Quantity = SUM(Sales[Quantity])`

---

## Data Cleaning & ETL (Power Query)

All raw workbooks in `data/raw/` contain intentional data quality issues handled automatically via [`power-query/queries.m`](power-query/queries.m):

- **Parameterized Source Path:** Single `FolderPath` query parameter feeds all 7 source workbooks.
- **Schema Cleanup & Deduplication:** Selected only valid schema columns (dropping blank `Column3`–`Column8` artifacts) and deduplicated primary keys via `Table.Distinct`.
- **Column Splitting:** Split `Customers[CustomerName;Email]` on `;` into `Name` and `Email`.
- **Missing Value Imputation:** Applied `Table.FillDown` to populate `765` missing values in `Customers[Country]` and `995` missing values in `Products[Category]`.
- **Error Handling & Filtering:** Replaced `"Failed"` text errors in `Products[Price]`, `Sales 2023[Quantity]`, and `Sales 2024[Quantity]` with `0`, and removed rows with invalid dates in `Sales 2023`.
- **Standardization & Feature Engineering:** Unified Proper Case across all dimensions/facts (normalizing `"Paypal"` -> `"PayPal"`), consolidated `2023` + `2024` into `Sales`, and added an `InvoiceTier` conditional column (`Low < $500`, `Medium < $1,000`, `High >= $1,000`).

---

## Repository Structure

```text
sales-data-analysis-excel/
├── assets/
│   └── dashboard_preview.png         # Exported Dashboard preview from Project.xlsx
├── data/
│   └── raw/                          # Original source Excel files (7 files)
│       ├── Branches.xlsx
│       ├── Brands.xlsx
│       ├── Customers.xlsx
│       ├── PaymentMethods.xlsx
│       ├── Products.xlsx
│       ├── Sales 2023.xlsx
│       └── Sales 2024.xlsx
├── docs/
│   ├── project_brief_ar.md           # Original project specification (Arabic)
│   └── technical_audit_log.md        # Summary of ETL, Model & Dashboard quality upgrades
├── power-query/
│   └── queries.m                     # Live Power Query (M) script extracted from Project.xlsx
├── workbook/
│   └── Project.xlsx                  # Main Excel workbook (Power Query + Power Pivot + Dashboard)
├── .gitignore
└── README.md
```

---

## How to Open & Refresh Locally

1. Clone this repository:
   ```bash
   git clone https://github.com/AbdullrhmanElhelw/sales-data-analysis-excel.git
   ```
2. Open [`workbook/Project.xlsx`](workbook/Project.xlsx) in **Microsoft Excel** (Windows desktop with Power Pivot enabled).
3. Go to **Data -> Queries & Connections**, edit the `FolderPath` query to match your local `data\raw\` directory path (ending with `\`), then click **Data -> Refresh All**.
