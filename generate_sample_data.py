"""Generate a realistic dirty retail sales dataset for Task 4 automation demo."""

from pathlib import Path
import random
import numpy as np
import pandas as pd


def create_dirty_sales_dataset(output_path: Path, seed: int = 42) -> pd.DataFrame:
    """Create a synthetic sales CSV containing missing values, duplicates, and formatting issues."""
    rng = random.Random(seed)
    np_rng = np.random.default_rng(seed)

    products = [
        ("Laptop Pro 15", "Electronics", 1250.00),
        ("Wireless Mouse", "Electronics", 35.00),
        ("USB-C Hub", "Electronics", 55.00),
        ("Ergonomic Chair", "Furniture", 320.00),
        ("Standing Desk", "Furniture", 540.00),
        ("Monitor Stand", "Furniture", 75.00),
        ("Printer Paper Box", "Office Supplies", 42.00),
        ("Gel Pens Pack", "Office Supplies", 15.00),
        ("Notebook Set", "Office Supplies", 24.00),
    ]

    # Intentional dirty variants for standardization testing
    category_variants = {
        "Electronics": ["Electronics", "electronics", " ELEC ", "electronic", "Electronics "],
        "Furniture": ["Furniture", "furniture", "furn.", "FURNITURE", " Furniture "],
        "Office Supplies": ["Office Supplies", "office supplies", "Office", "OFFICE SUPP.", "office_supplies"],
    }
    region_variants = {
        "North": ["North", "north", "N", " NORTH ", "North Region"],
        "South": ["South", "south", "S", "SOUTH", "south "],
        "East": ["East", "east", "E", " EAST"],
        "West": ["West", "west", "W", "WEST ", "West"],
    }
    status_variants = {
        "Completed": ["Completed", "completed", "Complete", "DONE", "Completed "],
        "Pending": ["Pending", "pending", "PEND", "In Progress"],
        "Cancelled": ["Cancelled", "cancelled", "Canceled", "VOID"],
    }
    payment_variants = {
        "Credit Card": ["Credit Card", "credit card", "CC", "Credit_Card"],
        "UPI": ["UPI", "upi", "Upi"],
        "Bank Transfer": ["Bank Transfer", "bank transfer", "Wire", "NEFT"],
        "Cash": ["Cash", "cash", "CASH"],
    }
    customer_names = [
        "Aarav Sharma", "Priya Nair", "Rohan Verma", "Sneha Iyer",
        "Vikram Patel", "Ananya Gupta", "Karthik Rao", "Meera Joshi",
        "Rahul Mehta", "Divya Menon", "Siddharth Kulkarni", "Neha Reddy",
    ]

    date_formats = [
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%b %d, %Y",
        "%Y.%m.%d",
        "%m-%d-%Y",
    ]

    base_dates = pd.date_range("2026-01-01", "2026-06-30", freq="D")
    rows = []

    for i in range(1, 241):
        order_id = f"ORD-{1000 + i}"
        dt = pd.Timestamp(rng.choice(base_dates))
        fmt = rng.choice(date_formats)
        order_date = dt.strftime(fmt)

        product, canonical_cat, base_price = rng.choice(products)
        region_key = rng.choice(list(region_variants.keys()))
        status_key = rng.choices(
            list(status_variants.keys()), weights=[0.74, 0.16, 0.10], k=1
        )[0]
        payment_key = rng.choice(list(payment_variants.keys()))

        qty = int(np_rng.integers(1, 11))
        unit_price = round(base_price * rng.uniform(0.95, 1.05), 2)

        # Format price inconsistently sometimes
        if rng.random() < 0.18:
            price_val = f"${unit_price:,.2f}"
        elif rng.random() < 0.10:
            price_val = f" {unit_price} "
        else:
            price_val = unit_price

        customer = rng.choice(customer_names)
        if rng.random() < 0.15:
            customer = customer.lower()
        elif rng.random() < 0.10:
            customer = f"  {customer}  "

        total_amount = round(qty * unit_price, 2)

        rows.append(
            {
                "order_id": order_id,
                "order_date": order_date,
                "customer_name": customer,
                "region": rng.choice(region_variants[region_key]),
                "category": rng.choice(category_variants[canonical_cat]),
                "product": product,
                "quantity": qty,
                "unit_price": price_val,
                "total_amount": total_amount,
                "payment_method": rng.choice(payment_variants[payment_key]),
                "status": rng.choice(status_variants[status_key]),
            }
        )

    df = pd.DataFrame(rows).astype(object)

    # Inject missing values & placeholder strings across columns
    for col, rate in [
        ("customer_name", 0.06),
        ("region", 0.05),
        ("category", 0.05),
        ("quantity", 0.06),
        ("unit_price", 0.05),
        ("total_amount", 0.08),
        ("payment_method", 0.04),
        ("order_date", 0.03),
    ]:
        idx = np_rng.choice(df.index, size=max(1, int(len(df) * rate)), replace=False)
        for ix in idx:
            df.loc[ix, col] = rng.choice([np.nan, "", "N/A", "null"])

    # Inject invalid / outlier values
    bad_qty_idx = np_rng.choice(df.index, size=4, replace=False)
    for ix in bad_qty_idx:
        df.loc[ix, "quantity"] = rng.choice([-2, -5, 0])

    bad_date_idx = np_rng.choice(df.index, size=3, replace=False)
    for ix in bad_date_idx:
        df.loc[ix, "order_date"] = "invalid_date"

    # Inject corrupted total_amount mismatches
    mismatch_idx = np_rng.choice(df.index, size=8, replace=False)
    for ix in mismatch_idx:
        df.loc[ix, "total_amount"] = 99999.99

    # Inject exact duplicate rows and duplicate order_ids with partial nulls
    exact_dups = df.sample(n=8, random_state=seed)
    partial_dups = df.sample(n=6, random_state=seed + 1).copy()
    partial_dups["customer_name"] = np.nan
    partial_dups["region"] = "  "

    df_dirty = pd.concat([df, exact_dups, partial_dups], ignore_index=True)
    df_dirty = df_dirty.sample(frac=1.0, random_state=seed).reset_index(drop=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    df_dirty.to_csv(output_path, index=False)
    return df_dirty


if __name__ == "__main__":
    out = Path(__file__).parent / "data" / "raw_sales_data.csv"
    generated = create_dirty_sales_dataset(out)
    print(f"Generated dirty dataset: {out} ({len(generated)} rows, {len(generated.columns)} cols)")
