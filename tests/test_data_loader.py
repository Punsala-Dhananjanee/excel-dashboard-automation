"""
tests/test_data_loader.py – Unit tests for data loading and validation.
"""

import pytest
import pandas as pd
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from src.data_loader import validate_and_clean, compute_summary


SAMPLE_DATA = {
    "Date":    ["2024-01-01", "2024-02-01", "2024-03-01"],
    "Region":  ["North", "South", "East"],
    "Product": ["Laptop", "Phone", "Tablet"],
    "Sales":   [15000, 8000, 5000],
    "Units":   [10, 20, 15],
    "Cost":    [9000, 4000, 2500],
}


def make_df():
    return pd.DataFrame(SAMPLE_DATA)


# ── Validation tests ──────────────────────────────────────────────────────────

def test_validate_returns_dataframe():
    df = validate_and_clean(make_df())
    assert isinstance(df, pd.DataFrame)


def test_validate_date_parsed():
    df = validate_and_clean(make_df())
    assert pd.api.types.is_datetime64_any_dtype(df["Date"])


def test_validate_missing_column_raises():
    df = make_df().drop(columns=["Sales"])
    with pytest.raises(ValueError, match="Missing required columns"):
        validate_and_clean(df)


def test_validate_drops_nulls():
    df = make_df()
    df.loc[1, "Sales"] = None
    result = validate_and_clean(df)
    assert len(result) == 2


# ── KPI tests ─────────────────────────────────────────────────────────────────

def test_summary_total_sales():
    df = validate_and_clean(make_df())
    s = compute_summary(df)
    assert s["total_sales"] == 28000


def test_summary_profit_margin():
    df = validate_and_clean(make_df())
    s = compute_summary(df)
    expected_margin = round((28000 - 15500) / 28000 * 100, 2)
    assert s["profit_margin"] == expected_margin


def test_summary_best_region():
    df = validate_and_clean(make_df())
    s = compute_summary(df)
    assert s["best_region"] == "North"


def test_summary_best_product():
    df = validate_and_clean(make_df())
    s = compute_summary(df)
    assert s["best_product"] == "Laptop"


def test_summary_num_records():
    df = validate_and_clean(make_df())
    s = compute_summary(df)
    assert s["num_records"] == 3
