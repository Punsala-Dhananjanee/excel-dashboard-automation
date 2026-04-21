"""
data_loader.py – Load and validate sales data from CSV or Excel.
"""

import pandas as pd
import os

REQUIRED_COLUMNS = {"Date", "Region", "Product", "Sales", "Units", "Cost"}


def load_data(filepath: str) -> pd.DataFrame:
    """Load CSV or Excel file and return a clean DataFrame."""
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"Data file not found: {filepath}")

    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".csv":
        df = pd.read_csv(filepath)
    elif ext in (".xlsx", ".xls"):
        df = pd.read_excel(filepath)
    else:
        raise ValueError(f"Unsupported file type: {ext}")

    return validate_and_clean(df)


def validate_and_clean(df: pd.DataFrame) -> pd.DataFrame:
    """Validate columns, parse dates, drop nulls."""
    missing = REQUIRED_COLUMNS - set(df.columns)
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    df["Date"] = pd.to_datetime(df["Date"])
    df["Sales"] = pd.to_numeric(df["Sales"], errors="coerce")
    df["Units"] = pd.to_numeric(df["Units"], errors="coerce")
    df["Cost"]  = pd.to_numeric(df["Cost"],  errors="coerce")

    before = len(df)
    df.dropna(subset=list(REQUIRED_COLUMNS), inplace=True)
    after = len(df)

    if before != after:
        print(f"⚠️  Dropped {before - after} rows with null values.")

    df.reset_index(drop=True, inplace=True)
    print(f"✅ Loaded {len(df)} records from {df['Date'].min().date()} "
          f"to {df['Date'].max().date()}")
    return df


def compute_summary(df: pd.DataFrame) -> dict:
    """Return a dict of summary KPIs."""
    total_sales  = df["Sales"].sum()
    total_cost   = df["Cost"].sum()
    total_profit = total_sales - total_cost
    return {
        "total_sales":    total_sales,
        "total_units":    int(df["Units"].sum()),
        "total_cost":     total_cost,
        "total_profit":   total_profit,
        "profit_margin":  round(total_profit / total_sales * 100, 2) if total_sales else 0,
        "avg_order_value": round(total_sales / len(df), 2),
        "best_region":    df.groupby("Region")["Sales"].sum().idxmax(),
        "best_product":   df.groupby("Product")["Sales"].sum().idxmax(),
        "num_records":    len(df),
    }


if __name__ == "__main__":
    df = load_data("data/sales_data.csv")
    summary = compute_summary(df)
    for k, v in summary.items():
        print(f"  {k}: {v}")
