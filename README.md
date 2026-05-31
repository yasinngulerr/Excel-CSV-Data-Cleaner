# Excel & CSV Data Cleaner

A professional, command-line data cleaning tool for Excel and CSV files.
Built with Python and pandas — handles large datasets with ease.

![Data Cleaner](screenshots/cleaner-demo.png)

## Features

- 📊 **Multi-format Support** — Excel (.xlsx, .xls) and CSV (.csv, .csv.gz)
- 🧹 **Smart Null Handling** — Auto-detect column types, apply best strategy
- 📅 **Date Standardization** — Auto-detect date columns, convert to ISO format
- 🔍 **Outlier Detection** — IQR and Z-Score methods with multiple actions
- 📝 **Text Cleaning** — Whitespace normalization, special character removal
- 🏷️ **Column Standardization** — snake_case, camelCase, PascalCase
- 📈 **Cleaning Report** — JSON report with operation details
- ⚡ **Method Chaining** — Fluent API for building cleaning pipelines

## Installation

### Requirements
- Python 3.8 or higher
- pip package manager

### Install Dependencies
```bash
pip install -r requirements.txt

Or install manually:
```bash
pip install pandas numpy openpyxl

## Usage

# Command Line Interface

The tool provides a comprehensive CLI for quick data cleaning operations.

Basic Cleaning (Auto Mode)

Automatically detects file type and applies smart cleaning:

```bash
python main.py data.xlsx

Output: data_CLEANED.xlsx + data_REPORT.json

# Remove Duplicates

Eliminate duplicate rows while keeping the first occurrence:

```bash
python main.py customers.csv --remove-duplicates


## License

MIT