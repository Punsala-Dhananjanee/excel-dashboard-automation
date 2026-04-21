# 📊 Excel Dashboard Automation

Automatically generate a professional, multi-sheet Excel dashboard from CSV sales data — with charts, KPIs, and an auto-update watcher.

---

## 🗂️ Project Structure

```
excel-dashboard-automation/
├── data/
│   └── sales_data.csv          # Input sales data
├── src/
│   ├── dashboard_generator.py  # Core dashboard builder
│   ├── data_loader.py          # Data loading & validation
│   └── auto_update.py          # File watcher for auto-refresh
├── output/
│   └── sales_dashboard.xlsx    # Generated dashboard (auto-created)
├── tests/
│   └── test_data_loader.py     # Unit tests
├── docs/
│   └── sample_output.png       # Screenshot placeholder
├── main.py                     # CLI entry point
├── requirements.txt
└── README.md
```

---

## 🚀 Quick Start

### 1. Clone the repo
```bash
git clone https://github.com/Punsala-Dhananjanee/excel-dashboard-automation.git
cd excel-dashboard-automation
```

### 2. Install dependencies
```bash
pip install -r requirements.txt
```

### 3. Generate the dashboard
```bash
python main.py
```

### 4. Auto-update mode (watch for CSV changes)
```bash
python main.py --watch
```

### 5. Custom input/output paths
```bash
python main.py --input path/to/my_data.csv --output path/to/report.xlsx
```

---

## 📋 Input CSV Format

Your CSV must have these columns:

| Column  | Type   | Example       |
|---------|--------|---------------|
| Date    | date   | 2024-01-15    |
| Region  | text   | North         |
| Product | text   | Laptop        |
| Sales   | number | 15000         |
| Units   | number | 10            |
| Cost    | number | 9000          |

---

## 📊 Dashboard Sheets

| Sheet           | Contents                                  |
|-----------------|-------------------------------------------|
| 📊 Dashboard    | Charts: bar, pie, line, horizontal bar    |
| KPI Summary     | 8 key metrics (revenue, margin, etc.)     |
| Pivot Summary   | Monthly / Regional / Product breakdowns   |
| Sales Data      | Cleaned raw data with auto-filter         |

---

## 🧪 Run Tests

```bash
pytest tests/ -v
```

---

## 🛠️ Tech Stack

- **Python 3.8+**
- **pandas** – data processing & pivoting
- **openpyxl** – Excel file creation, styling, charts

---

## 📄 License

MIT License – free to use and modify.
