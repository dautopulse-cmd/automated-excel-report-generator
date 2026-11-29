# Automated Excel Financial Report Generator (Pandas & OpenPyXL)

An end-to-end Python automation script that transforms raw sales data into an executive-ready Excel report complete with Pivot Tables, dynamic currency formulas, auto-fitted columns, and visual Bar Charts.

## Features
- **Automated Pivot Tables:** Summarizes profit across customer segments and countries using `Pandas`.
- **Dynamic Excel Formulas:** Automatically injects `=SUM()` totals and applies `Currency` formatting across columns via `OpenPyXL`.
- **Embedded Data Visualization:** Generates and positions a styled Bar Chart (`Profit by Segment & Country`) with visible axes inside the worksheet.
- **Auto-Formatted Layout:** Automatically adjusts column widths for clean, ready-to-present spreadsheets.
- **1-Click Executable Ready:** Can be compiled into a standalone `.exe` tool for business teams.

## Technologies Used
- **Python 3**
- **Pandas** (Data aggregation & Pivot Tables)
- **OpenPyXL** (Excel formatting, formulas & charts)

## How to Run
1. Install required packages:
   ```bash
   pip install pandas openpyxl
   ```
2. Run the script:
   ```bash
   python excel_report_generator.py
   ```
