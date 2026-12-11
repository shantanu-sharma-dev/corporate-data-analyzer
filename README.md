# Corporate Data Analyzer

> A desktop GUI application that lets non-technical users analyze Excel and CSV data, build grouped reports, and create charts, with **no coding required**.

![Python](https://img.shields.io/badge/Python-3.9%2B-blue?logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-Data%20Analysis-150458?logo=pandas&logoColor=white)
![Matplotlib](https://img.shields.io/badge/Matplotlib-Visualization-11557c)
![Tkinter](https://img.shields.io/badge/GUI-Tkinter-informational)
![License](https://img.shields.io/badge/License-MIT-green)

---

## Table of Contents

- [Overview](#overview)
- [Features](#features)
- [Screenshots](#screenshots)
- [Tech Stack](#tech-stack)
- [Getting Started](#getting-started)
- [How to Use](#how-to-use)
- [Build a Standalone Executable](#build-a-standalone-executable)
- [Project Structure](#project-structure)
- [How It Works](#how-it-works)
- [Error Handling](#error-handling)
- [Limitations](#limitations)
- [Future Enhancements](#future-enhancements)
- [License](#license)
- [Author](#author)

---

## Overview

Business users often need quick answers from spreadsheets, such as *total sales by region* or *average salary by department*, without writing formulas or code. **Corporate Data Analyzer** solves this with a simple point-and-click desktop interface.

Load a CSV or Excel file, pick a category column, a numeric column, and an aggregation method, and the app instantly produces a sorted report and a chart. Both can be exported with a single click.

The application can be packaged as a single `.exe`, so end users **do not need Python installed**.

---

## Features

| # | Feature | Description |
|---|---------|-------------|
| 1 | **File import** | Open `.csv`, `.xlsx`, `.xlsm`, or `.xls` files through a file browser |
| 2 | **Dataset summary** | Displays total rows, total columns, and all column headings after loading |
| 3 | **Smart column detection** | Automatically classifies columns as text or numeric, including numeric-looking text such as `1,200`, `$45.50`, or `12%` |
| 4 | **Report builder** | Group by any text column and aggregate any numeric column using `sum`, `mean`, `average`, `max`, `min`, `count`, or `median` |
| 5 | **Report export** | Export results to Excel (`.xlsx`) or CSV (`.csv`) with a timestamped filename |
| 6 | **Chart builder** | Generate Bar, Column, Line, or Pie charts directly inside the application |
| 7 | **Chart export** | Save charts as high-resolution (200 DPI) PNG images |
| 8 | **Friendly validation** | Clear, plain-language messages guide users through every step |

---

## Screenshots

> Add screenshots of the application to a `screenshots/` folder and reference them here.

<!--
![Report Builder](screenshots/report_builder.png)
![Chart Builder](screenshots/chart_builder.png)
-->

---

## Tech Stack

- **Python 3.9+**
- **Tkinter / ttk** for the desktop user interface
- **Pandas** for data loading, cleaning, and aggregation
- **Matplotlib** (TkAgg backend) for embedded charts
- **OpenPyXL** for Excel export
- **PyInstaller** (optional) for building a standalone executable

---

## Getting Started

### Prerequisites

- Python 3.9 or higher
- `pip` package manager
- Tkinter (included with the standard Python installer on Windows and macOS; on some Linux distributions install it with `sudo apt install python3-tk`)

### Installation

1. **Clone the repository**

   ```bash
   git clone https://github.com/<your-username>/corporate-data-analyzer.git
   cd corporate-data-analyzer
   ```

2. **(Recommended) Create a virtual environment**

   ```bash
   python -m venv venv

   # Windows
   venv\Scripts\activate

   # macOS / Linux
   source venv/bin/activate
   ```

3. **Install dependencies**

   ```bash
   pip install pandas openpyxl matplotlib
   ```

   > Reading legacy `.xls` files additionally requires `xlrd`: `pip install xlrd`

4. **Run the application**

   ```bash
   python corporate_data_analyzer.py
   ```

---

## How to Use

1. **Select a file.** Click **Browse...** and choose a CSV or Excel file.
2. **Load the data.** Click **Read**. The dataset summary (rows, columns, headings) appears.
3. **Build a report.** In the **Report Builder** tab, choose:
   - **Group By**: a text column (e.g. `Region`)
   - **Aggregation**: e.g. `sum`
   - **Value**: a numeric column (e.g. `Sales`)

   Then click **Preview Report**. Results are shown sorted from highest to lowest.
4. **Export the report.** Choose **Excel** or **CSV** and click **Export**.
5. **Create a chart.** Open the **Chart Builder** tab, select a chart type, and click **Preview Chart**.
6. **Export the chart.** Click **Export Chart** to save a PNG.

All exported files are saved in the **same folder as the input file** and named with a timestamp, for example:

```
report_Region_sum_Sales_20261211_143015.xlsx
chart_column_Region_sum_Sales_20261211_143102.png
```

---

## Build a Standalone Executable

Package the app into a single Windows executable that runs without Python:

```bash
pip install pyinstaller
pyinstaller --onefile --windowed --name DataAnalyzer corporate_data_analyzer.py
```

The executable will be created in the `dist/` folder.

---

## Project Structure

```
corporate-data-analyzer/
├── corporate_data_analyzer.py   # Main application (logic + GUI)
├── README.md                    # Project documentation
├── requirements.txt             # Python dependencies
├── screenshots/                 # Application screenshots (optional)
└── LICENSE                      # License file
```

**Suggested `requirements.txt`:**

```
pandas
openpyxl
matplotlib
xlrd        # only needed for legacy .xls files
```

---

## How It Works

The code is organized into two clear layers:

**1. Pure logic helpers (no GUI dependency)**

| Function | Purpose |
|----------|---------|
| `load_dataset()` | Reads CSV/Excel files; falls back to `latin-1` encoding for Windows-encoded CSVs |
| `try_convert_numeric()` | Strips symbols such as `, $ € £ ₹ %` and converts text to numbers when at least 90% of values parse successfully |
| `detect_columns()` | Splits columns into text and numeric groups |
| `build_report()` | Groups, aggregates, and sorts the data in descending order |
| `safe_name()` | Produces filesystem-safe filenames for exports |

**2. GUI layer (`DataAnalyzerApp`)**

A Tkinter window with a file-selection panel, a dataset summary panel, and a tabbed area for the Report Builder and Chart Builder, plus a status bar that reports progress.

**Chart limits for readability:** bar, column, and line charts display the top 20 categories; pie charts display the top 10 slices. The chart title notes when results are truncated.

---

## Error Handling

The application validates user actions and shows clear messages for common situations, including:

- No file selected, or file not yet read
- Unsupported file type or empty file
- Missing Group By, Aggregation, Value, chart type, or export format selection
- Exporting before previewing a report or chart
- Files that are open in another program, or folders that are not writable
- Pie charts with negative or all-zero values
- Datasets without at least one text column and one numeric column

---

## Limitations

- Reports support a single grouping column and a single value column.
- Charts reflect the most recent previewed report.
- Only the first sheet of an Excel workbook is read.
- Very large files may take a few moments to load.

---

## Future Enhancements

- Multi-column grouping and pivot-table support
- Sheet selection for multi-sheet Excel workbooks
- Data filtering before report generation
- Date-based grouping (by month, quarter, year)
- Additional chart types (stacked, scatter, histogram)
- Custom export location and light/dark themes

---

## License

This project is licensed under the [MIT License](LICENSE).

---

## Author

**Shantanu Sharma**

- GitHub: [@your-username](https://github.com/your-username)
- LinkedIn: [your-profile](https://www.linkedin.com/in/your-profile)

---

*If you find this project useful, consider giving it a star.*
