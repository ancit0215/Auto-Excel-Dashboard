# Auto Excel Dashboard

[![CI Pipeline](https://img.shields.io/badge/CI-GitHub%20Actions-1D4ED8?style=flat-square)](.github/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-0F172A?style=flat-square)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-059669?style=flat-square)](LICENSE)

Automatically convert any raw `.xlsx`, `.xls`, or `.csv` spreadsheet into a multi-sheet, executive-ready **native Excel Dashboard (`.xlsx`)** with live formulas, editable OOXML charts, formatted tables, freeze panes, and conditional formatting — compatible with Microsoft Excel, LibreOffice Calc, and Google Sheets.

## Key Features

- **Smart Data Profiling (`src/analyzer.py`)**: Cleans headers, handles missing values, classifies every column into `Numeric`, `Categorical`, `Datetime`, or `Identifier`, and calculates 4–6 KPI metrics (Sum, Average, Count, Min/Max, Period Growth %).
- **Automated Chart Inference (`src/inference.py`)**:
  - *Time-Series + Numeric* -> Native Excel **Line Chart** (auto-rolls up >24 dates into monthly buckets).
  - *Low-Cardinality Categorical (2–10 unique values)* -> Native Excel **Column Chart** & **Doughnut Chart**.
  - *High-Cardinality Categorical (>10 unique values)* -> Auto-aggregated **Top 10 + Others** horizontal Bar Chart.
- **Native OOXML Workbook Engine (`src/excel_builder.py`)**:
  - **Sheet 1 (`Executive_Dashboard`)**: Hidden gridlines, Navy/Slate executive banner, formula-driven KPI cards (`SUM`, `AVERAGE`, `COUNTA`, period growth), non-overlapping 2×2 native chart grid, and automated Key Insights box.
  - **Sheet 2 (`Aggregated_Summary`)**: Clean pivot-style summary tables with `SUM` and `% of Total` formulas feeding all Sheet 1 charts.
  - **Sheet 3 (`Cleaned_Data`)**: Native Excel Table (`xl/tables`) with auto-filter, frozen header row, auto-fitted column widths, number formatting (`$#,##0.00`, `0.0%`), and 3-color scale conditional formatting.

## Architecture

```text
Raw File (.xlsx / .xls / .csv)
          │
          ▼
 ┌──────────────────────┐
 │   src/analyzer.py    │  Header cleaning, missing value handling,
 │                      │  column role classification & KPI math
 └──────────┬───────────┘
            ▼
 ┌──────────────────────┐
 │   src/inference.py   │  Chart type inference, Top 10 + Others
 │                      │  aggregation & executive key insights
 └──────────┬───────────┘
            ▼
 ┌──────────────────────┐
 │ src/excel_builder.py │  Multi-sheet native XlsxWriter OOXML engine
 │                      │  (Executive_Dashboard / Aggregated_Summary / Cleaned_Data)
 └──────────┬───────────┘
            ▼
 Native Interactive Dashboard (.xlsx)
```

## Quick Start

```bash
# 1. Clone and enter the repository
git clone https://github.com/your-org/auto-excel-dashboard.git
cd auto-excel-dashboard

# 2. Create a virtual environment and install pinned dependencies
python -m venv .venv
source .venv/bin/activate  # On Windows: .venv\Scripts\activate
pip install -r requirements.txt

# 3. Generate the bundled sample sales workbook
python assets/generate_sample_data.py

# 4. Launch the interactive Streamlit web application
streamlit run app.py
```

## Running Tests

```bash
pytest -v tests/
```

The test suite verifies column classification, Top-10 + Others aggregation, role overrides, hidden gridlines, frozen panes, Excel Tables, conditional formatting, and internal OOXML `xl/charts/chart*.xml` references using `openpyxl` and `zipfile`.

## License

Released under the [MIT License](LICENSE).
