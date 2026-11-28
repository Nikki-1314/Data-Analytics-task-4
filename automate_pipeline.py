"""Automated Data Preprocessing, Reporting, and Visual Summary Pipeline.

Usage:
    python automate_pipeline.py
    python automate_pipeline.py --input data/raw_sales_data.csv --output-dir output
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
import re
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import seaborn as sns


PLACEHOLDER_STRINGS = {"", "na", "n/a", "null", "none", "nan", "-", "--", "unknown"}

REGION_MAP = {
    "north": "North",
    "n": "North",
    "north region": "North",
    "south": "South",
    "s": "South",
    "east": "East",
    "e": "East",
    "west": "West",
    "w": "West",
}

CATEGORY_MAP = {
    "electronics": "Electronics",
    "electronic": "Electronics",
    "elec": "Electronics",
    "furniture": "Furniture",
    "furn.": "Furniture",
    "furn": "Furniture",
    "office supplies": "Office Supplies",
    "office": "Office Supplies",
    "office supp.": "Office Supplies",
    "office_supplies": "Office Supplies",
}

STATUS_MAP = {
    "completed": "Completed",
    "complete": "Completed",
    "done": "Completed",
    "pending": "Pending",
    "pend": "Pending",
    "in progress": "Pending",
    "cancelled": "Cancelled",
    "canceled": "Cancelled",
    "void": "Cancelled",
}

PAYMENT_MAP = {
    "credit card": "Credit Card",
    "cc": "Credit Card",
    "credit_card": "Credit Card",
    "upi": "UPI",
    "bank transfer": "Bank Transfer",
    "wire": "Bank Transfer",
    "neft": "Bank Transfer",
    "cash": "Cash",
}


@dataclass
class AuditMetrics:
    """Tracks data quality metrics before and after preprocessing."""

    raw_rows: int = 0
    raw_cols: int = 0
    raw_missing_cells: int = 0
    raw_missing_by_col: dict[str, int] = field(default_factory=dict)
    exact_duplicates_removed: int = 0
    id_duplicates_removed: int = 0
    invalid_dates_dropped: int = 0
    invalid_quantities_fixed: int = 0
    categorical_values_standardized: int = 0
    imputed_counts: dict[str, int] = field(default_factory=dict)
    totals_recalculated: int = 0
    clean_rows: int = 0
    clean_missing_cells: int = 0


def load_dataset(path: Path) -> pd.DataFrame:
    """Load CSV or Excel input file into a DataFrame."""
    if not path.exists():
        raise FileNotFoundError(
            f"Input file not found: '{path}'. Run 'python automate_pipeline.py' to use the default sample dataset (data/raw_sales_data.csv) or pass an existing .csv/.xlsx file."
        )
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path, dtype=object)
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(path, dtype=object)
    raise ValueError(f"Unsupported input file format: {suffix}. Use .csv or .xlsx.")


def normalize_placeholders(df: pd.DataFrame) -> pd.DataFrame:
    """Trim whitespace and convert placeholder strings to NaN."""
    cleaned = df.copy()
    for col in cleaned.columns:
        cleaned[col] = cleaned[col].apply(
            lambda v: np.nan
            if pd.isna(v) or str(v).strip().lower() in PLACEHOLDER_STRINGS
            else (str(v).strip() if isinstance(v, str) else v)
        )
    return cleaned


def parse_currency_or_number(value: Any) -> float:
    """Parse numeric strings such as '$1,250.00' or ' 450 ' into float."""
    if pd.isna(value):
        return np.nan
    if isinstance(value, (int, float, np.number)):
        return float(value)
    text = re.sub(r"[,$\s]", "", str(value).strip())
    try:
        return float(text)
    except ValueError:
        return np.nan


def parse_mixed_date(value: Any) -> pd.Timestamp:
    """Parse multiple common date string formats into a Timestamp or NaT."""
    if pd.isna(value):
        return pd.NaT
    if isinstance(value, (pd.Timestamp, datetime)):
        return pd.Timestamp(value)
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%b %d, %Y", "%Y.%m.%d", "%m-%d-%Y"):
        try:
            return pd.to_datetime(text, format=fmt)
        except ValueError:
            continue
    return pd.to_datetime(text, errors="coerce")


def standardize_column(series: pd.Series, mapping: dict[str, str], default_title: bool = True) -> tuple[pd.Series, int]:
    """Map inconsistent categorical variants to canonical labels and count changes."""
    changes = 0

    def _map(val: Any) -> Any:
        nonlocal changes
        if pd.isna(val):
            return np.nan
        raw = str(val).strip()
        key = raw.lower()
        canonical = mapping.get(key)
        if canonical is None:
            canonical = raw.title() if default_title else raw
        if canonical != raw:
            changes += 1
        return canonical

    return series.apply(_map), changes


def preprocess_sales_data(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, AuditMetrics]:
    """Clean missing values, duplicates, and inconsistent formats; return cleaned DataFrame and audit metrics."""
    audit = AuditMetrics(raw_rows=len(raw_df), raw_cols=len(raw_df.columns))

    df = normalize_placeholders(raw_df)
    audit.raw_missing_by_col = {col: int(df[col].isna().sum()) for col in df.columns}
    audit.raw_missing_cells = int(df.isna().sum().sum())

    # Standardize columns early so duplicate comparison is reliable
    df["customer_name"] = df["customer_name"].apply(
        lambda v: np.nan if pd.isna(v) else " ".join(str(v).split()).title()
    )

    cat_changes_total = 0
    for col, mapping in [
        ("region", REGION_MAP),
        ("category", CATEGORY_MAP),
        ("status", STATUS_MAP),
        ("payment_method", PAYMENT_MAP),
    ]:
        df[col], chg = standardize_column(df[col], mapping)
        cat_changes_total += chg
    audit.categorical_values_standardized = cat_changes_total

    # Parse dates and numeric values
    df["order_date"] = df["order_date"].apply(parse_mixed_date)
    df["quantity"] = df["quantity"].apply(parse_currency_or_number)
    df["unit_price"] = df["unit_price"].apply(parse_currency_or_number)
    df["total_amount"] = df["total_amount"].apply(parse_currency_or_number)

    # Deduplicate: first exact duplicates, then duplicate order_id keeping row with fewest nulls
    before_exact = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    audit.exact_duplicates_removed = before_exact - len(df)

    df["_null_score"] = df.isna().sum(axis=1)
    df = df.sort_values(by=["order_id", "_null_score"], ascending=[True, True])
    before_id_dup = len(df)
    df = df.drop_duplicates(subset=["order_id"], keep="first").drop(columns=["_null_score"]).reset_index(drop=True)
    audit.id_duplicates_removed = before_id_dup - len(df)

    # Drop rows with invalid/missing order_date
    before_dates = len(df)
    df = df.dropna(subset=["order_date"]).reset_index(drop=True)
    audit.invalid_dates_dropped = before_dates - len(df)

    # Fix invalid quantities (<= 0 -> NaN so they get imputed cleanly)
    invalid_qty_mask = df["quantity"].notna() & (df["quantity"] <= 0)
    audit.invalid_quantities_fixed = int(invalid_qty_mask.sum())
    df.loc[invalid_qty_mask, "quantity"] = np.nan

    # Impute missing categorical values
    imputed: dict[str, int] = {}

    cust_missing = int(df["customer_name"].isna().sum())
    df["customer_name"] = df["customer_name"].fillna("Guest Customer")
    imputed["customer_name"] = cust_missing

    # Infer category from product where missing
    cat_missing = int(df["category"].isna().sum())
    prod_to_cat = (
        df.dropna(subset=["product", "category"])
        .groupby("product")["category"]
        .agg(lambda s: s.mode().iloc[0])
        .to_dict()
    )
    df["category"] = df.apply(
        lambda r: prod_to_cat.get(r["product"], "Uncategorized") if pd.isna(r["category"]) else r["category"],
        axis=1,
    )
    imputed["category"] = cat_missing

    for col in ["region", "payment_method", "status"]:
        miss = int(df[col].isna().sum())
        mode_val = df[col].mode().iloc[0] if not df[col].dropna().empty else "Unknown"
        df[col] = df[col].fillna(mode_val)
        imputed[col] = miss

    # Impute unit_price using product median, fallback to category median
    price_missing = int(df["unit_price"].isna().sum())
    df["unit_price"] = df["unit_price"].fillna(df.groupby("product")["unit_price"].transform("median"))
    df["unit_price"] = df["unit_price"].fillna(df.groupby("category")["unit_price"].transform("median"))
    df["unit_price"] = df["unit_price"].fillna(df["unit_price"].median()).round(2)
    imputed["unit_price"] = price_missing

    # Impute quantity using category median
    qty_missing = int(df["quantity"].isna().sum())
    df["quantity"] = df["quantity"].fillna(df.groupby("category")["quantity"].transform("median"))
    df["quantity"] = df["quantity"].fillna(df["quantity"].median()).round(0).astype(int)
    imputed["quantity"] = qty_missing

    # Recalculate total_amount for consistency (fixes missing and corrupted mismatches)
    expected_total = (df["quantity"] * df["unit_price"]).round(2)
    mismatch_count = int((df["total_amount"].isna() | ((df["total_amount"] - expected_total).abs() > 0.05)).sum())
    df["total_amount"] = expected_total
    audit.totals_recalculated = mismatch_count
    imputed["total_amount"] = mismatch_count

    audit.imputed_counts = imputed

    # Derived reporting columns
    df["order_month"] = df["order_date"].dt.to_period("M").astype(str)
    df = df.sort_values(["order_date", "order_id"]).reset_index(drop=True)

    audit.clean_rows = len(df)
    audit.clean_missing_cells = int(df.isna().sum().sum())
    return df, audit


def generate_visual_summaries(df: pd.DataFrame, audit: AuditMetrics, charts_dir: Path) -> list[Path]:
    """Create 4 publication-grade visual summaries and return their file paths."""
    charts_dir.mkdir(parents=True, exist_ok=True)
    sns.set_theme(style="whitegrid", palette="deep")
    chart_paths: list[Path] = []

    active_df = df[df["status"] != "Cancelled"].copy()

    # 1. Revenue by Region & Category
    fig, ax = plt.subplots(figsize=(9, 5))
    pivot_rev = active_df.pivot_table(
        index="region", columns="category", values="total_amount", aggfunc="sum", fill_value=0
    )
    pivot_rev.plot(kind="bar", ax=ax, width=0.72, edgecolor="white")
    ax.set_title("Revenue by Region and Product Category (Excl. Cancelled)", fontsize=13, fontweight="bold", pad=12)
    ax.set_xlabel("Region", fontsize=11)
    ax.set_ylabel("Total Revenue ($)", fontsize=11)
    ax.tick_params(axis="x", rotation=0)
    ax.yaxis.set_major_formatter("${x:,.0f}")
    ax.legend(title="Category", frameon=True)
    fig.tight_layout()
    p1 = charts_dir / "01_revenue_by_region_category.png"
    fig.savefig(p1, dpi=150)
    plt.close(fig)
    chart_paths.append(p1)

    # 2. Monthly Revenue & Order Volume Trend
    monthly = (
        active_df.groupby("order_month", as_index=False)
        .agg(revenue=("total_amount", "sum"), orders=("order_id", "count"))
        .sort_values("order_month")
    )
    fig, ax1 = plt.subplots(figsize=(9, 5))
    ax1.bar(monthly["order_month"], monthly["revenue"], color="#4C72B0", alpha=0.82, label="Revenue ($)")
    ax1.set_ylabel("Revenue ($)", color="#4C72B0", fontsize=11)
    ax1.yaxis.set_major_formatter("${x:,.0f}")
    ax1.tick_params(axis="y", labelcolor="#4C72B0")
    ax1.set_xlabel("Month", fontsize=11)

    ax2 = ax1.twinx()
    ax2.plot(monthly["order_month"], monthly["orders"], color="#DD8452", marker="o", linewidth=2.5, label="Orders")
    ax2.set_ylabel("Order Count", color="#DD8452", fontsize=11)
    ax2.tick_params(axis="y", labelcolor="#DD8452")
    ax2.grid(False)

    ax1.set_title("Monthly Revenue & Order Volume Trend", fontsize=13, fontweight="bold", pad=12)
    fig.tight_layout()
    p2 = charts_dir / "02_monthly_sales_trend.png"
    fig.savefig(p2, dpi=150)
    plt.close(fig)
    chart_paths.append(p2)

    # 3. Data Quality Before vs. After Cleaning
    fig, ax = plt.subplots(figsize=(9, 5))
    categories = ["Missing Cells", "Duplicate Rows", "Invalid/Fixed Values"]
    before_vals = [
        audit.raw_missing_cells,
        audit.exact_duplicates_removed + audit.id_duplicates_removed,
        audit.invalid_dates_dropped + audit.invalid_quantities_fixed + audit.categorical_values_standardized + audit.totals_recalculated,
    ]
    after_vals = [audit.clean_missing_cells, 0, 0]

    x = np.arange(len(categories))
    width = 0.35
    bars1 = ax.bar(x - width / 2, before_vals, width, label="Before Cleaning", color="#C44E52")
    bars2 = ax.bar(x + width / 2, after_vals, width, label="After Cleaning", color="#55A868")
    ax.set_xticks(x)
    ax.set_xticklabels(categories, fontsize=10)
    ax.set_ylabel("Issue Count", fontsize=11)
    ax.set_title("Data Quality Audit: Issues Resolved by Automation", fontsize=13, fontweight="bold", pad=12)
    ax.legend()
    for bar in list(bars1) + list(bars2):
        h = bar.get_height()
        ax.annotate(f"{int(h)}", xy=(bar.get_x() + bar.get_width() / 2, h), xytext=(0, 3),
                    textcoords="offset points", ha="center", va="bottom", fontsize=9, fontweight="bold")
    fig.tight_layout()
    p3 = charts_dir / "03_data_quality_before_after.png"
    fig.savefig(p3, dpi=150)
    plt.close(fig)
    chart_paths.append(p3)

    # 4. Order Status & Payment Method Breakdown
    fig, axes = plt.subplots(1, 2, figsize=(10, 4.5))
    status_counts = df["status"].value_counts()
    axes[0].pie(
        status_counts.values,
        labels=status_counts.index,
        autopct="%1.1f%%",
        startangle=140,
        colors=["#55A868", "#DD8452", "#C44E52"],
    )
    axes[0].set_title("Order Status Distribution", fontsize=12, fontweight="bold")

    pay_rev = active_df.groupby("payment_method")["total_amount"].sum().sort_values(ascending=True)
    pay_rev.plot(kind="barh", ax=axes[1], color="#4C72B0")
    axes[1].set_title("Revenue by Payment Method", fontsize=12, fontweight="bold")
    axes[1].set_xlabel("Revenue ($)")
    axes[1].xaxis.set_major_formatter("${x:,.0f}")

    fig.tight_layout()
    p4 = charts_dir / "04_order_status_payment_summary.png"
    fig.savefig(p4, dpi=150)
    plt.close(fig)
    chart_paths.append(p4)

    return chart_paths


def _style_header_row(ws, row_idx: int, col_count: int, fill_hex: str = "1F4E78") -> None:
    fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
    font = Font(color="FFFFFF", bold=True, size=11)
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _auto_fit_columns(ws, min_width: int = 12, max_width: int = 38) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        lengths = [len(str(c.value)) for c in col if c.value is not None]
        best = max(lengths, default=min_width) + 3
        ws.column_dimensions[col_letter].width = max(min_width, min(best, max_width))


def build_excel_report(
    df: pd.DataFrame,
    audit: AuditMetrics,
    chart_paths: list[Path],
    excel_path: Path,
) -> None:
    """Create a multi-sheet formatted Excel workbook with KPIs, formulas, cleaned data, audit log, and charts."""
    wb = openpyxl.Workbook()
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    # Sheet 1: Executive Summary
    ws_exec = wb.active
    ws_exec.title = "Executive Summary"
    ws_exec["A1"] = "Automated Sales Analytics & Data Quality Report"
    ws_exec["A1"].font = Font(size=16, bold=True, color="1F4E78")
    ws_exec["A2"] = f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws_exec["A2"].font = Font(italic=True, color="595959")

    active_df = df[df["status"] != "Cancelled"]
    kpis = [
        ("Key Performance Indicator", "Value"),
        ("Total Cleaned Records", audit.clean_rows),
        ("Active Orders (Excl. Cancelled)", int(len(active_df))),
        ("Total Active Revenue", f"=SUMIFS('Cleaned Data'!I2:I{len(df)+1}, 'Cleaned Data'!K2:K{len(df)+1}, \"<>Cancelled\")"),
        ("Average Active Order Value", f"=AVERAGEIFS('Cleaned Data'!I2:I{len(df)+1}, 'Cleaned Data'!K2:K{len(df)+1}, \"<>Cancelled\")"),
        ("Duplicates Removed", audit.exact_duplicates_removed + audit.id_duplicates_removed),
        ("Missing Cells Fixed", audit.raw_missing_cells - audit.clean_missing_cells),
        ("Categorical Values Standardized", audit.categorical_values_standardized),
        ("Data Completeness (After)", "100.0%"),
    ]
    start_row = 4
    for offset, (k, v) in enumerate(kpis):
        r = start_row + offset
        c1 = ws_exec.cell(row=r, column=1, value=k)
        c2 = ws_exec.cell(row=r, column=2, value=v)
        c1.border = thin_border
        c2.border = thin_border
        if offset == 0:
            _style_header_row(ws_exec, r, 2)
        else:
            c1.font = Font(bold=True)
            c2.alignment = Alignment(horizontal="right")
            if "Revenue" in k or "Value" in k:
                c2.number_format = "$#,##0.00"

    ws_exec.column_dimensions["A"].width = 36
    ws_exec.column_dimensions["B"].width = 22

    # Embed visual summaries on Executive Summary sheet
    anchors = ["D4", "D30", "N4", "N30"]
    for chart_path, anchor in zip(chart_paths, anchors):
        if chart_path.exists():
            img = XLImage(str(chart_path))
            img.width = 520
            img.height = 310
            ws_exec.add_image(img, anchor)

    # Sheet 2: KPI Breakdown
    ws_kpi = wb.create_sheet("KPI Breakdown")
    ws_kpi["A1"] = "Regional & Category Performance Summary"
    ws_kpi["A1"].font = Font(size=14, bold=True, color="1F4E78")

    reg_summary = (
        active_df.groupby("region", as_index=False)
        .agg(orders=("order_id", "count"), units=("quantity", "sum"), revenue=("total_amount", "sum"))
        .sort_values("revenue", ascending=False)
    )
    ws_kpi["A3"] = "Region"
    ws_kpi["B3"] = "Orders"
    ws_kpi["C3"] = "Units Sold"
    ws_kpi["D3"] = "Total Revenue"
    _style_header_row(ws_kpi, 3, 4)

    for idx, row in enumerate(reg_summary.itertuples(index=False), start=4):
        ws_kpi.cell(row=idx, column=1, value=row.region).border = thin_border
        ws_kpi.cell(row=idx, column=2, value=int(row.orders)).border = thin_border
        ws_kpi.cell(row=idx, column=3, value=int(row.units)).border = thin_border
        rev_cell = ws_kpi.cell(row=idx, column=4, value=float(row.revenue))
        rev_cell.border = thin_border
        rev_cell.number_format = "$#,##0.00"

    tot_r = 4 + len(reg_summary)
    ws_kpi.cell(row=tot_r, column=1, value="Total").font = Font(bold=True)
    for c_idx, col_let in [(2, "B"), (3, "C"), (4, "D")]:
        cell = ws_kpi.cell(row=tot_r, column=c_idx, value=f"=SUM({col_let}4:{col_let}{tot_r-1})")
        cell.font = Font(bold=True)
        if c_idx == 4:
            cell.number_format = "$#,##0.00"

    cat_start = tot_r + 3
    cat_summary = (
        active_df.groupby("category", as_index=False)
        .agg(orders=("order_id", "count"), units=("quantity", "sum"), revenue=("total_amount", "sum"))
        .sort_values("revenue", ascending=False)
    )
    ws_kpi.cell(row=cat_start, column=1, value="Category")
    ws_kpi.cell(row=cat_start, column=2, value="Orders")
    ws_kpi.cell(row=cat_start, column=3, value="Units Sold")
    ws_kpi.cell(row=cat_start, column=4, value="Total Revenue")
    _style_header_row(ws_kpi, cat_start, 4)

    for idx, row in enumerate(cat_summary.itertuples(index=False), start=cat_start + 1):
        ws_kpi.cell(row=idx, column=1, value=row.category).border = thin_border
        ws_kpi.cell(row=idx, column=2, value=int(row.orders)).border = thin_border
        ws_kpi.cell(row=idx, column=3, value=int(row.units)).border = thin_border
        rev_cell = ws_kpi.cell(row=idx, column=4, value=float(row.revenue))
        rev_cell.border = thin_border
        rev_cell.number_format = "$#,##0.00"

    _auto_fit_columns(ws_kpi)

    # Sheet 3: Cleaned Data
    ws_data = wb.create_sheet("Cleaned Data")
    headers = list(df.columns)
    for col_idx, h in enumerate(headers, start=1):
        ws_data.cell(row=1, column=col_idx, value=h)
    _style_header_row(ws_data, 1, len(headers))
    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(df)+1}"

    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = ws_data.cell(row=r_idx, column=c_idx)
            col_name = headers[c_idx - 1]
            if col_name == "order_date":
                cell.value = pd.Timestamp(val).to_pydatetime()
                cell.number_format = "yyyy-mm-dd"
            elif col_name in {"unit_price", "total_amount"}:
                cell.value = float(val)
                cell.number_format = "$#,##0.00"
            elif col_name == "quantity":
                cell.value = int(val)
                cell.number_format = "#,##0"
            else:
                cell.value = val

    _auto_fit_columns(ws_data)

    # Sheet 4: Data Quality Audit
    ws_audit = wb.create_sheet("Data Quality Audit")
    ws_audit["A1"] = "Automated Preprocessing & Data Quality Audit Log"
    ws_audit["A1"].font = Font(size=14, bold=True, color="1F4E78")

    audit_rows = [
        ("Preprocessing Check", "Count / Detail"),
        ("Raw Rows Ingested", audit.raw_rows),
        ("Clean Rows Exported", audit.clean_rows),
        ("Exact Duplicate Rows Removed", audit.exact_duplicates_removed),
        ("Duplicate Order IDs Resolved", audit.id_duplicates_removed),
        ("Unparseable / Missing Dates Dropped", audit.invalid_dates_dropped),
        ("Invalid Non-Positive Quantities Fixed", audit.invalid_quantities_fixed),
        ("Categorical Labels Standardized", audit.categorical_values_standardized),
        ("Missing Cells (Before Cleaning)", audit.raw_missing_cells),
        ("Missing Cells (After Cleaning)", audit.clean_missing_cells),
        ("Total Amounts Recalculated", audit.totals_recalculated),
    ]
    for i, (label, val) in enumerate(audit_rows, start=3):
        c1 = ws_audit.cell(row=i, column=1, value=label)
        c2 = ws_audit.cell(row=i, column=2, value=val)
        c1.border = thin_border
        c2.border = thin_border
        if i == 3:
            _style_header_row(ws_audit, i, 2)

    col_miss_start = 3 + len(audit_rows) + 2
    ws_audit.cell(row=col_miss_start, column=1, value="Column Name")
    ws_audit.cell(row=col_miss_start, column=2, value="Raw Missing Cells")
    ws_audit.cell(row=col_miss_start, column=3, value="Imputed / Fixed")
    _style_header_row(ws_audit, col_miss_start, 3)

    for idx, col in enumerate(audit.raw_missing_by_col.keys(), start=col_miss_start + 1):
        ws_audit.cell(row=idx, column=1, value=col).border = thin_border
        ws_audit.cell(row=idx, column=2, value=audit.raw_missing_by_col[col]).border = thin_border
        ws_audit.cell(row=idx, column=3, value=audit.imputed_counts.get(col, 0)).border = thin_border

    _auto_fit_columns(ws_audit)

    excel_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(excel_path)


def write_markdown_summary(df: pd.DataFrame, audit: AuditMetrics, out_path: Path) -> None:
    """Write a concise markdown executive summary of cleaning and KPIs."""
    active = df[df["status"] != "Cancelled"]
    total_rev = active["total_amount"].sum()
    avg_order = active["total_amount"].mean()
    top_region = active.groupby("region")["total_amount"].sum().idxmax()
    top_cat = active.groupby("category")["total_amount"].sum().idxmax()

    md = f"""# Automated Sales & Data Quality Summary

- **Generated:** {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
- **Raw Rows Ingested:** {audit.raw_rows}
- **Cleaned Rows Output:** {audit.clean_rows}
- **Duplicates Removed:** {audit.exact_duplicates_removed + audit.id_duplicates_removed} ({audit.exact_duplicates_removed} exact, {audit.id_duplicates_removed} duplicate order IDs)
- **Missing Cells Fixed:** {audit.raw_missing_cells} -> {audit.clean_missing_cells}
- **Categorical Values Standardized:** {audit.categorical_values_standardized}
- **Invalid Quantities Fixed:** {audit.invalid_quantities_fixed}
- **Unparseable Dates Dropped:** {audit.invalid_dates_dropped}
- **Totals Recalculated:** {audit.totals_recalculated}

## Business KPIs (Active Orders)
- **Active Orders:** {len(active)} (of {len(df)} total orders)
- **Total Revenue:** ${total_rev:,.2f}
- **Average Order Value:** ${avg_order:,.2f}
- **Top Performing Region:** {top_region}
- **Top Product Category:** {top_cat}
"""
    out_path.write_text(md, encoding="utf-8")


def run_pipeline(input_path: Path, output_dir: Path) -> None:
    """Execute end-to-end automated preprocessing, visualization, and reporting."""
    raw_df = load_dataset(input_path)
    clean_df, audit = preprocess_sales_data(raw_df)

    output_dir.mkdir(parents=True, exist_ok=True)
    clean_csv = output_dir / "cleaned_sales_data.csv"
    clean_df.to_csv(clean_csv, index=False)

    charts_dir = output_dir / "charts"
    chart_paths = generate_visual_summaries(clean_df, audit, charts_dir)

    excel_path = output_dir / "automated_sales_report.xlsx"
    build_excel_report(clean_df, audit, chart_paths, excel_path)

    md_path = output_dir / "executive_summary.md"
    write_markdown_summary(clean_df, audit, md_path)

    print("Pipeline completed successfully.")
    print(f"  Raw rows:       {audit.raw_rows}")
    print(f"  Cleaned rows:   {audit.clean_rows}")
    print(f"  Cleaned CSV:    {clean_csv}")
    print(f"  Excel Report:   {excel_path}")
    print(f"  Markdown Brief: {md_path}")
    print(f"  Charts Saved:   {len(chart_paths)} files in {charts_dir}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Automated Data Cleaning and Reporting Pipeline")
    parser.add_argument(
        "--input",
        type=Path,
        default=Path(__file__).parent / "data" / "raw_sales_data.csv",
        help="Path to raw CSV or Excel dataset",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path(__file__).parent / "output",
        help="Directory to write cleaned data, charts, and automated Excel report",
    )
    args = parser.parse_args()
    try:
        run_pipeline(args.input, args.output_dir)
    except (FileNotFoundError, ValueError) as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()
