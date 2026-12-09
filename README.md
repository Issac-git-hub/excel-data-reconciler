# Excel & CSV Data Reconciliation Checker

A lightweight Python automation tool that compares two Excel (`.xlsx`, `.xls`) or CSV (`.csv`) datasets (such as an internal invoice ledger vs. a bank or vendor statement) and generates a formatted, color-coded Excel audit report.

## Features
- **Flexible Format Support**: Reconciles `.xlsx`, `.xls`, and `.csv` files interchangeably (including mixed formats such as CSV vs. Excel).
- **Automatic Column Detection**: Automatically identifies Key/ID, Amount, and Status columns even when both files use completely different header names and column sequences.
- **Smart Data Normalization**: Strips currency symbols (`HK$`, `$`), thousand separators, and extra whitespace, converts accounting parentheses `(1,200.00)` into negative numbers, and performs case-insensitive status matching.
- **Zero-Config Double-Click Mode**: Automatically picks the two most recently modified files in `sample_data/` when run without command-line arguments.
- **Comprehensive Exception Reporting**: Flags duplicate IDs, missing records (`Missing in Target` / `Missing in Source`), amount variances (with configurable tolerance), and status mismatches.
- **Safe File Saving**: Automatically appends a timestamp to the output filename if the default report is currently open in Excel.

## Project Structure
```text
excel-data-reconciler/
├── reconcile.py              # Main reconciliation script
├── requirements.txt          # Required Python packages (pandas, openpyxl)
├── sample_data/              # Drop your two input files here for quick runs
│   └── generate_sample_data.py
└── sample_output/            # Generated Excel reconciliation reports appear here
