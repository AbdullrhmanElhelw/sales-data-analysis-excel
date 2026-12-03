# Technical Audit & Quality Upgrades Log

This log documents the data quality checks, ETL fixes, Data Model optimizations, and Dashboard refinements implemented in [`workbook/Project.xlsx`](../workbook/Project.xlsx).

## 1. Power Query (M) ETL Fixes
- **Portable `FolderPath` Parameter:** Replaced 7 hardcoded local file paths (`Desktop\Row Data\...`) with a single `FolderPath` query parameter so the workbook can be refreshed cleanly on any machine after updating one value.
- **2023 Staging Bug Fix:** Replaced fragile `Table.FirstN(..., 65)` in query `2023` with dynamic `Table.SelectRows(..., each [SaleID] <> null)`, enforced `Int64.Type` on `Quantity`, and applied `Table.ReplaceErrorValues(..., {{"Quantity", 0}})` to handle Row 65 (`Quantity = "Failed"`).
- **Primary Key Deduplication:** Added `Table.Distinct` on primary keys across all dimension and fact queries (`BranchID`, `BrandID`, `CustomerID`, `PaymentID`, `ProductID`, `SaleID`).
- **Standardized Casing:** Unified mixed `Text.Upper` / `Text.Proper` formatting to consistent Proper Case across `Branchs`, `Brands`, `Customers`, `Products`, `PaymentMethods`, and `Sales`, explicitly normalizing `"Paypal"` to `"PayPal"`.
- **Invoice Segmentation (`InvoiceTier`):** Added a Conditional Column classifying each order into `Low` (`< $500`), `Medium` (`$500–$999.99`), or `High` (`>= $1,000`).

## 2. Power Pivot Data Model & DAX
- **Staging Query Cleanup:** Converted `2023` and `2024` staging queries to **Connection Only**, retaining only the 7 Star Schema tables (`Sales`, `Customers`, `Products`, `Brands`, `Branchs`, `PaymentMethods`, `Calendar`) in the Data Model.
- **Expanded DAX Measures:** Kept `Total Sales` and `Active Customers`, and added:
  - `Total Orders = DISTINCTCOUNT(Sales[SaleID])` (`997`)
  - `Avg Order Value = DIVIDE([Total Sales], [Total Orders], 0)` (`$979.40`)
  - `Total Quantity = SUM(Sales[Quantity])` (`10,730`)

## 3. PivotTables & Dashboard Polish
- **Corrected `Source` Sheet Headers & Formatting:** Fixed mislabeled PivotTable headers (`D14` -> `Payment Method`, `L5` -> `Category`), added PivotTables for `Total Orders`, `Avg Order Value`, `Total Quantity`, and `Top 10 Countries by Sales`, and formatted KPI cells with currency/comma formatting.
- **6-Chart Executive Grid:** Added missing **Sales by Branch** and **Top 10 Countries by Sales** bar charts, fixed `Chart_Branch` axis baseline to `$0`, standardized all 6 chart titles and `$#,##0` currency axes, added a bottom Brand legend to `Sales by Category & Brand`, and hid PivotChart field buttons.
- **4 KPI Cards & 3 Synchronized Slicers:** Redesigned the header banner with 4 dynamic KPI cards (`Total Sales`, `Active Customers`, `Total Orders`, `Avg Order Value`), re-bound the `Payment Method` slicer to `PaymentMethods[PaymentMethod]` (exposing `Gift Card` with `$0` activity), and added an `Invoice Tier` slicer connected to all PivotTables.
- **Analytical Transparency:** Added a dashboard footnote clarifying that Dec 2023 (26 days) and Dec 2024 (5 days) are partial months forming one rolling 12-month window.
