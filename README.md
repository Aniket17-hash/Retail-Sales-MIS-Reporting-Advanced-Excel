# Retail Sales MIS Reporting & Interactive Dashboard (Advanced Excel)

## Project overview
A portfolio project that simulates the work of an MIS Executive / Excel Reporting Analyst. It uses **1,500 synthetic retail sales transactions** for calendar year 2025 to demonstrate data preparation, formula-based analysis, management reporting and dashboarding.

> Dataset disclaimer: all transactions and business entities are synthetic and created for learning. They are not actual company data.

## Files
- `Retail_Sales_MIS_Reporting_Dashboard.xlsx` — multi-sheet Excel workbook containing raw data, product master, formula-based sales analysis, MIS summaries, dashboard and PivotTable/Power Query practice guide.
- `raw_sales_data.csv` — source transaction dataset.

## Skills demonstrated
- Advanced Excel formulas: `VLOOKUP`, `IFERROR`, `IF`, `SUMIFS`, `COUNTIFS`, `TEXT`
- Data preparation and calculated columns
- KPI reporting and management summaries
- Conditional formatting and data validation
- Excel charts and dashboard layout
- PivotTable-ready data modelling
- Guided extension using PivotTables, slicers and Power Query

## Workbook structure
1. `Read_Me` — project overview and usage notes.
2. `Raw_Data` — source transaction table.
3. `Product_Master` — product lookup reference.
4. `Sales_Analysis` — formula-driven enrichment and calculations.
5. `MIS_Summary` — monthly, regional, category and salesperson summaries.
6. `Dashboard` — KPI cards and charts; select a month in cell B3 to filter KPI cards.
7. `Pivot_PowerQuery_Guide` — steps to build native PivotTables, slicers and a Power Query cleaning workflow in desktop Excel.

## How to use
1. Download the workbook and CSV.
2. Open the workbook in Microsoft Excel (desktop recommended).
3. Review `Raw_Data` and `Product_Master`.
4. Trace formulas in `Sales_Analysis`.
5. Explore `MIS_Summary` and change the month selector in `Dashboard!B3`.
6. Complete the extension tasks in `Pivot_PowerQuery_Guide`: create PivotTables, add slicers, and build a Power Query cleaning query.

If formulas do not recalculate on open, press `Ctrl + Alt + F9`.

## Validation tasks
- Confirm there are 1,500 source transactions.
- Check that each `Order_ID` is unique.
- Verify `Gross_Sales = Quantity × Unit_Price`.
- Verify `Discount_Amount = Gross_Sales × Discount_Rate`.
- Verify `Net_Sales = Gross_Sales − Discount_Amount`.
- Reconcile the sum of monthly net sales with total net sales.

## Suggested GitHub repository description
**Advanced Excel portfolio project featuring retail sales analysis, formula-driven MIS reports, KPI dashboard, and guided PivotTable/Power Query workflow using synthetic data.**

## Resume bullet (use after you have personally tested and understood it)
**Retail Sales MIS Reporting & Interactive Dashboard | Microsoft Excel**
- Analysed 1,500 synthetic sales transactions using lookup, logical and conditional formulas to enrich and validate sales data.
- Built formula-driven monthly, regional, category and salesperson MIS summaries using `SUMIFS` and `COUNTIFS`.
- Designed an Excel dashboard with KPI cards and charts to monitor net sales, order volume, units sold and average order value.
- Prepared a PivotTable and Power Query extension workflow for interactive reporting and repeatable data cleaning.

Only claim PivotTables, slicers or Power Query as implemented skills after completing and testing those steps yourself.
