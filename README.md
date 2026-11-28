# Automated Data Preprocessing & Reporting Pipeline (Task 4)

A reproducible Python + Excel automation workflow that ingests messy sales data, cleans missing values, duplicates, and inconsistent formats, and automatically produces a styled multi-sheet Excel report, Power BI–ready CSV, Markdown summary, and visual charts.

## Project Structure

- `generate_sample_data.py` — Generates a realistic dirty sales dataset (`data/raw_sales_data.csv`) with missing values, placeholder strings (`N/A`, `null`), exact/ID duplicates, mixed date formats, currency strings (`$1,250.00`), negative quantities, and inconsistent category/region casing.
- `automate_pipeline.py` — End-to-end automated pipeline:
  1. **Data Profiling & Standardization**: Trims whitespace, normalizes placeholders to `NaN`, and standardizes `region`, `category`, `status`, and `payment_method`.
  2. **Deduplication**: Drops exact duplicates and resolves duplicate `order_id` records by retaining the most complete record.
  3. **Date & Numeric Parsing**: Normalizes mixed date formats to ISO `YYYY-MM-DD`, strips currency formatting, fixes invalid non-positive quantities, imputes missing prices/quantities using product/category medians, and recalculates `total_amount`.
  4. **Visual Summaries**: Saves 4 charts in `output/charts/`:
     - `01_revenue_by_region_category.png`
     - `02_monthly_sales_trend.png`
     - `03_data_quality_before_after.png`
     - `04_order_status_payment_summary.png`
  5. **Automated Reporting**: Generates `output/automated_sales_report.xlsx` (4 sheets: *Executive Summary* with formulas & embedded charts, *KPI Breakdown*, *Cleaned Data*, and *Data Quality Audit*), `output/cleaned_sales_data.csv`, and `output/executive_summary.md`.
- `test_pipeline.py` — Automated unit and end-to-end tests.

## How to Run

```powershell
# 1. Generate sample dirty data
python generate_sample_data.py

# 2. Run the automated preprocessing and reporting pipeline
python automate_pipeline.py

# Or run on your own CSV / Excel file:
python automate_pipeline.py --input path\to\your_file.csv --output-dir output

# 3. Run automated verification tests
python -m unittest test_pipeline.py -v
```

## Power BI / Excel Integration

- Open `output/automated_sales_report.xlsx` directly in **Microsoft Excel** for immediate KPIs, dynamic `SUMIFS`/`AVERAGEIFS` formulas, embedded charts, and audit metrics.
- Connect **Power BI Desktop** (*Get Data -> Text/CSV*) to `output/cleaned_sales_data.csv` (or `output/automated_sales_report.xlsx` -> `Cleaned Data` sheet) and click **Refresh** whenever `automate_pipeline.py` runs on new incoming files.
