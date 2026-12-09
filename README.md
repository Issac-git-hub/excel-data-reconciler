# Excel & CSV Data Reconciliation Checker

A lightweight Python automation tool that compares two Excel (`.xlsx`) or CSV (`.csv`) datasets, such as an internal invoice ledger vs. a vendor statement, and generates a formatted, color-coded Excel exception report.

## Features
- Supports `.csv` and `.xlsx` input files interchangeably
- Detects duplicate IDs in either file before matching
- Identifies missing records (`Missing in Target` / `Missing in Source`)
- Flags amount mismatches (with configurable tolerance) and status discrepancies
- Exports a multi-sheet Excel report (`Summary`, `Discrepancies`, `Missing_Records`, `Duplicates`, `Matched_Records`)

## How to Use
1. **Install dependencies**: Make sure Python 3.10+ is installed, then open a terminal in this project folder and run:
   ```bash
   pip install -r requirements.txt
   ```
2. **Add your files**: Place the two Excel (`.xlsx`) or CSV (`.csv`) files you want to compare into the `sample_data` folder. *(If there are more than two files in the folder, the script automatically picks the two most recently modified ones.)*
3. **Run the checker**: Double-click `reconcile.py` (or run `python reconcile.py` in your terminal). The script will automatically detect matching ID, amount, and status columns, even if the two files use different header names or column orders.
4. **View the report**: Press Enter to close the window once finished, then open `sample_output/reconciliation_report.xlsx` to check the results.
5. **Custom paths or headers (Optional)**: If your files are stored elsewhere or use non-standard headers, you can specify them in the terminal:
   ```bash
   python reconcile.py --source path/to/file1.xlsx --target path/to/file2.xlsx
   ```

## Quick Start
```bash
pip install -r requirements.txt
python sample_data/generate_sample_data.py
python reconcile.py
```
