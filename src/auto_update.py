"""
auto_update.py – Watch the data folder and regenerate the dashboard
whenever sales_data.csv changes.

Usage:
    python src/auto_update.py
"""

import time
import os
import sys
import hashlib

# Allow imports from project root
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from src.dashboard_generator import generate_dashboard

DATA_FILE   = os.path.join("data", "sales_data.csv")
OUTPUT_FILE = os.path.join("output", "sales_dashboard.xlsx")
POLL_SECONDS = 5          # how often to check for changes


def file_hash(path: str) -> str:
    """MD5 hash of a file's contents."""
    h = hashlib.md5()
    with open(path, "rb") as f:
        h.update(f.read())
    return h.hexdigest()


def watch_and_update():
    print(f"👀 Watching {DATA_FILE} for changes (every {POLL_SECONDS}s)...")
    print("   Press Ctrl+C to stop.\n")

    last_hash = None

    while True:
        try:
            if not os.path.exists(DATA_FILE):
                print(f"⚠️  {DATA_FILE} not found. Waiting...")
                time.sleep(POLL_SECONDS)
                continue

            current_hash = file_hash(DATA_FILE)

            if current_hash != last_hash:
                if last_hash is not None:
                    print(f"\n🔄 Change detected in {DATA_FILE}!")
                print("⚙️  Regenerating dashboard...")
                try:
                    generate_dashboard(DATA_FILE, OUTPUT_FILE)
                    print(f"✅ Dashboard updated → {OUTPUT_FILE}\n")
                except Exception as e:
                    print(f"❌ Error generating dashboard: {e}\n")

                last_hash = current_hash

            time.sleep(POLL_SECONDS)

        except KeyboardInterrupt:
            print("\n\n👋 Watcher stopped.")
            break


if __name__ == "__main__":
    watch_and_update()
