"""
main.py – CLI entry point for Excel Dashboard Automation.

Usage:
    python main.py                          # Generate dashboard once
    python main.py --watch                  # Auto-update on data change
    python main.py --input path/to/file.csv # Custom data file
    python main.py --output path/to/out.xlsx
"""

import argparse
import os
import sys

from src.dashboard_generator import generate_dashboard


def parse_args():
    parser = argparse.ArgumentParser(
        description="Excel Dashboard Automation – Generate sales dashboards from CSV data."
    )
    parser.add_argument(
        "--input", "-i",
        default=os.path.join("data", "sales_data.csv"),
        help="Path to input CSV file (default: data/sales_data.csv)"
    )
    parser.add_argument(
        "--output", "-o",
        default=os.path.join("output", "sales_dashboard.xlsx"),
        help="Path to output Excel file (default: output/sales_dashboard.xlsx)"
    )
    parser.add_argument(
        "--watch", "-w",
        action="store_true",
        help="Watch for file changes and auto-regenerate"
    )
    return parser.parse_args()


def main():
    args = parse_args()

    if not os.path.exists(args.input):
        print(f"❌ Input file not found: {args.input}")
        sys.exit(1)

    if args.watch:
        from src.auto_update import watch_and_update
        watch_and_update()
    else:
        generate_dashboard(args.input, args.output)
        print(f"\n📂 Open the dashboard: {os.path.abspath(args.output)}")


if __name__ == "__main__":
    main()
