import argparse
import csv
import pathlib
import re
import sys
from datetime import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NAVY, SLATE = "1B365D", "2C5282"
THIN = Side(style="thin", color="CBD5E0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HKD_FMT = '"HK$"#,##0.00'
INT_FMT = "#,##0"

KEY_HINTS = (
    "transaction_no", "transaction_id", "txn_id", "ref_id",
    "invoice_no", "invoice_id", "record_id", "order_id",
    "id", "inv", "ref", "doc", "record", "number", "no"
)
KEY_EXCLUDE = (
    "date", "amount", "total", "hkd", "usd", "net", "price",
    "status", "state", "note", "notes", "remark", "remarks",
    "desc", "description", "name", "vendor", "counterparty"
)
AMOUNT_HINTS = ("net_amount_hkd", "amount_paid", "amount", "total", "hkd", "usd", "net", "price", "value", "cost")
STATUS_HINTS = ("payment_status", "status", "state", "approval", "settlement")


def parse_sheet_arg(val):
    if isinstance(val, int):
        return val
    s = str(val).strip()
    return int(s) if s.isdigit() else s


def auto_pick_files(folder: pathlib.Path) -> tuple[pathlib.Path, pathlib.Path]:
    if not folder.exists():
        raise FileNotFoundError(f"Folder not found: {folder}")

    valid_exts = {".xlsx", ".xls", ".csv"}
    files = [
        f for f in folder.iterdir()
        if f.is_file() and f.suffix.lower() in valid_exts and not f.name.startswith("~$")
    ]

    if len(files) < 2:
        raise FileNotFoundError(
            f"Need at least 2 Excel/CSV files in '{folder}', found {len(files)}."
        )

    # Sort by modification time (newest first) so newly dropped files get picked automatically
    files.sort(key=lambda f: f.stat().st_mtime, reverse=True)
    if len(files) > 2:
        print(f"[Notice] Found {len(files)} files in '{folder.name}'. Using the 2 most recently modified:")
    return files[1], files[0]


def _cell_matches_hints(text: str, hints: tuple[str, ...], exclude: tuple[str, ...] = ()) -> int:
    low = text.lower()
    norm = re.sub(r"[^a-z0-9]+", "_", low).strip("_")
    if not norm:
        return 0
    tokens = set(norm.split("_"))
    if any(ex in tokens or ex in low for ex in exclude):
        return 0
    for h in hints:
        if norm == h or h in tokens:
            return 2
    for h in hints:
        if len(h) >= 3 and h in low:
            return 1
    return 0


def detect_header_row(
    preview_rows: list[list],
    explicit_cols: tuple[str, ...] = (),
) -> int:
    explicit_norm = {
        str(c).strip().lower() for c in explicit_cols if c and str(c).strip()
    }
    best_idx = 0
    best_score = -1

    for idx, row in enumerate(preview_rows):
        non_empty = [
            v for v in row
            if not pd.isna(v) and str(v).strip() != ""
        ]
        # A real table header row should have at least 2 non-empty cells
        if len(non_empty) < 2:
            continue

        score = 0
        key_hit = 0
        amt_hit = 0
        st_hit = 0
        numeric_cells = 0

        for val in non_empty:
            if isinstance(val, (int, float)):
                numeric_cells += 1
                continue
            text = str(val).strip()
            if re.fullmatch(r"[\(\-\+\$€£¥HKDUSD\s]*[0-9,]+(?:\.[0-9]+)?[\)\s]*", text, re.IGNORECASE):
                numeric_cells += 1
                continue

            if text.lower() in explicit_norm:
                score += 10

            key_hit = max(key_hit, _cell_matches_hints(text, KEY_HINTS, KEY_EXCLUDE))
            amt_hit = max(amt_hit, _cell_matches_hints(text, AMOUNT_HINTS, ("date",)))
            st_hit = max(st_hit, _cell_matches_hints(text, STATUS_HINTS, ("date",)))

        # Headers are predominantly text, not numbers
        if numeric_cells >= len(non_empty) / 2:
            continue

        score += key_hit * 3 + amt_hit * 3 + st_hit * 2
        if score > best_score:
            best_score = score
            best_idx = idx

    return best_idx if best_score > 0 else 0


def load_table(
    path: pathlib.Path,
    sheet=0,
    max_scan_rows: int = 10,
    explicit_cols: tuple[str, ...] = (),
) -> pd.DataFrame:
    ext = path.suffix.lower()
    if ext == ".csv":
        preview_rows = []
        with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
            reader = csv.reader(f)
            for _ in range(max_scan_rows):
                try:
                    preview_rows.append(next(reader))
                except StopIteration:
                    break
        header_idx = detect_header_row(preview_rows, explicit_cols=explicit_cols)
        df = pd.read_csv(path, skiprows=header_idx)
    elif ext in (".xlsx", ".xls"):
        parsed_sheet = parse_sheet_arg(sheet)
        preview_df = pd.read_excel(path, sheet_name=parsed_sheet, header=None, nrows=max_scan_rows)
        preview_rows = preview_df.values.tolist()
        header_idx = detect_header_row(preview_rows, explicit_cols=explicit_cols)
        df = pd.read_excel(path, sheet_name=parsed_sheet, header=header_idx)
    else:
        raise ValueError(f"Unsupported file type: {path.suffix}. Use .csv or .xlsx.")

    if header_idx > 0:
        print(f"[Notice] Skipped {header_idx} top banner/blank row(s) in '{path.name}' (header found at row {header_idx + 1}).")

    # Drop completely empty rows/columns that often appear in formatted reports
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df.columns = [str(c).strip() for c in df.columns]
    for col in df.select_dtypes(include=["object"]).columns:
        df[col] = df[col].fillna("").astype(str).str.strip()
    return df


def resolve_column(
    df: pd.DataFrame,
    explicit: str | None,
    hints: tuple[str, ...],
    label: str,
    exclude: tuple[str, ...] = ("date",),
    required: bool = True,
) -> str | None:
    if explicit:
        if explicit in df.columns:
            return explicit
        raise KeyError(
            f"Column '{explicit}' not found in {label}. Available columns: {list(df.columns)}"
        )

    col_meta = []
    for col in df.columns:
        low = col.lower()
        norm = re.sub(r"[^a-z0-9]+", "_", low).strip("_")
        tokens = set(norm.split("_"))
        if any(ex in tokens or ex in low for ex in exclude):
            continue
        col_meta.append((col, low, norm, tokens))

    # Pass 1: Exact normalized name or exact token match (ordered by hint priority)
    for h in hints:
        for col, low, norm, tokens in col_meta:
            if norm == h or h in tokens:
                return col

    # Pass 2: Substring fallback
    for h in hints:
        for col, low, norm, tokens in col_meta:
            if h in low:
                return col

    if required:
        raise KeyError(
            f"Could not auto-detect column in {label}. Available columns: {list(df.columns)}"
        )
    return None


def clean_amount(series: pd.Series) -> pd.Series:
    def _parse(val):
        if pd.isna(val):
            return 0.0
        if isinstance(val, (int, float)):
            return float(val)
        text = str(val).strip()
        if not text:
            return 0.0
        is_neg = text.startswith("(") and text.endswith(")")
        cleaned = re.sub(r"[^0-9.\-]", "", text)
        if not cleaned or cleaned in ("-", "."):
            return 0.0
        num = float(cleaned)
        return -abs(num) if is_neg else num

    return series.apply(_parse)


def reconcile(
    src_df: pd.DataFrame,
    tgt_df: pd.DataFrame,
    src_key: str,
    tgt_key: str,
    src_amt: str,
    tgt_amt: str,
    src_status: str | None = None,
    tgt_status: str | None = None,
    tolerance: float = 0.01,
) -> dict:
    check_status = bool(src_status and tgt_status)

    s = pd.DataFrame({
        "Record_ID": src_df[src_key].astype(str).str.strip(),
        "Amount_HKD": clean_amount(src_df[src_amt]),
        "Status": src_df[src_status].astype(str).str.strip() if check_status else "",
    })
    t = pd.DataFrame({
        "Record_ID": tgt_df[tgt_key].astype(str).str.strip(),
        "Amount_HKD": clean_amount(tgt_df[tgt_amt]),
        "Status": tgt_df[tgt_status].astype(str).str.strip() if check_status else "",
    })

    # Drop rows with empty Record_ID (e.g., trailing summary or blank lines)
    s = s[s["Record_ID"] != ""]
    t = t[t["Record_ID"] != ""]

    src_dups = s[s.duplicated(subset=["Record_ID"], keep=False)].assign(File_Origin="Source")
    tgt_dups = t[t.duplicated(subset=["Record_ID"], keep=False)].assign(File_Origin="Target")
    dups = pd.concat([src_dups, tgt_dups], ignore_index=True)

    s_clean = s.drop_duplicates(subset=["Record_ID"], keep="first")
    t_clean = t.drop_duplicates(subset=["Record_ID"], keep="first")

    merged = pd.merge(
        s_clean, t_clean, on="Record_ID", how="outer", suffixes=("_Source", "_Target"), indicator=True
    )

    missing_rows = []
    for _, r in merged[merged["_merge"] == "left_only"].iterrows():
        missing_rows.append({
            "Record_ID": r["Record_ID"],
            "Issue": "Missing in Target",
            "Amount_HKD": r["Amount_HKD_Source"],
            "Status": r["Status_Source"],
        })
    for _, r in merged[merged["_merge"] == "right_only"].iterrows():
        missing_rows.append({
            "Record_ID": r["Record_ID"],
            "Issue": "Missing in Source",
            "Amount_HKD": r["Amount_HKD_Target"],
            "Status": r["Status_Target"],
        })

    disc_rows, match_rows = [], []
    for _, r in merged[merged["_merge"] == "both"].iterrows():
        s_val, t_val = float(r["Amount_HKD_Source"]), float(r["Amount_HKD_Target"])
        var = round(s_val - t_val, 2)
        amt_diff = abs(var) > tolerance
        st_diff = check_status and (str(r["Status_Source"]).strip().lower() != str(r["Status_Target"]).strip().lower())

        if amt_diff or st_diff:
            reasons = [lbl for lbl, flag in [("Amount Mismatch", amt_diff), ("Status Mismatch", st_diff)] if flag]
            disc_rows.append({
                "Record_ID": r["Record_ID"],
                "Discrepancy_Type": " & ".join(reasons),
                "Source_Amount_HKD": s_val,
                "Target_Amount_HKD": t_val,
                "Variance_HKD": var,
                "Source_Status": r["Status_Source"],
                "Target_Status": r["Status_Target"],
            })
        else:
            match_rows.append({
                "Record_ID": r["Record_ID"],
                "Amount_HKD": s_val,
                "Status": r["Status_Source"],
                "Result": "Matched",
            })

    return {
        "discrepancies": pd.DataFrame(disc_rows),
        "missing": pd.DataFrame(missing_rows),
        "duplicates": dups,
        "matched": pd.DataFrame(match_rows),
        "src_amt": float(s_clean["Amount_HKD"].sum()),
        "tgt_amt": float(t_clean["Amount_HKD"].sum()),
    }


def write_sheet(ws, title: str, df: pd.DataFrame, is_summary: bool = False) -> None:
    ws.views.sheetView[0].showGridLines = True
    cols = max(len(df.columns), 2)
    ws.merge_cells(f"A1:{get_column_letter(cols)}1")
    ws["A1"] = title
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", start_color=NAVY, end_color=NAVY)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 26

    if df.empty:
        ws["A3"] = "No records found."
        ws["A3"].font = Font(name="Calibri", size=11, italic=True, color="718096")
        ws.column_dimensions["A"].width = 24
        return

    for idx, col in enumerate(df.columns, 1):
        c = ws.cell(row=3, column=idx, value=col.replace("_", " "))
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color=SLATE, end_color=SLATE)
        c.border = BORDER

    for r_idx, (_, row) in enumerate(df.iterrows(), 4):
        for c_idx, col in enumerate(df.columns, 1):
            c = ws.cell(row=r_idx, column=c_idx, value=row[col])
            c.border = BORDER
            if is_summary and col == "Value":
                metric_name = str(row["Metric"])
                c.number_format = HKD_FMT if "HKD" in metric_name else INT_FMT
                c.alignment = Alignment(horizontal="right")
            elif "HKD" in col:
                c.number_format = HKD_FMT
                c.alignment = Alignment(horizontal="right")

    for idx, col in enumerate(df.columns, 1):
        max_len = max([len(col)] + [len(str(v)) for v in df[col]]) if len(df) else len(col)
        ws.column_dimensions[get_column_letter(idx)].width = min(max(max_len + 5, 16), 36)
    ws.freeze_panes = "A4"


def main() -> None:
    base = pathlib.Path(__file__).resolve().parent
    p = argparse.ArgumentParser(description="Reconcile two Excel/CSV files with auto-detection or custom header mapping.")
    p.add_argument("--source", type=pathlib.Path, default=None)
    p.add_argument("--target", type=pathlib.Path, default=None)
    p.add_argument("--source-sheet", default=0)
    p.add_argument("--target-sheet", default=0)
    p.add_argument("--key", default=None)
    p.add_argument("--amount-col", default=None)
    p.add_argument("--status-col", default=None)
    p.add_argument("--source-key", default=None)
    p.add_argument("--target-key", default=None)
    p.add_argument("--source-amount", default=None)
    p.add_argument("--target-amount", default=None)
    p.add_argument("--source-status", default=None)
    p.add_argument("--target-status", default=None)
    p.add_argument("--tolerance", type=float, default=0.01)
    p.add_argument("--output", type=pathlib.Path, default=base / "sample_output" / "reconciliation_report.xlsx")
    args = p.parse_args()

    if not args.source or not args.target:
        auto_src, auto_tgt = auto_pick_files(base / "sample_data")
        src_path = args.source or auto_src
        tgt_path = args.target or auto_tgt
    else:
        src_path = args.source
        tgt_path = args.target

    print(f"Source file: {src_path.name}")
    print(f"Target file: {tgt_path.name}")

    src_explicit = (args.source_key or args.key, args.source_amount or args.amount_col, args.source_status or args.status_col)
    tgt_explicit = (args.target_key or args.key, args.target_amount or args.amount_col, args.target_status or args.status_col)

    src_df = load_table(src_path, sheet=args.source_sheet, explicit_cols=src_explicit)
    tgt_df = load_table(tgt_path, sheet=args.target_sheet, explicit_cols=tgt_explicit)

    src_key = resolve_column(src_df, args.source_key or args.key, KEY_HINTS, "Source", exclude=KEY_EXCLUDE)
    tgt_key = resolve_column(tgt_df, args.target_key or args.key, KEY_HINTS, "Target", exclude=KEY_EXCLUDE)
    src_amt = resolve_column(src_df, args.source_amount or args.amount_col, AMOUNT_HINTS, "Source")
    tgt_amt = resolve_column(tgt_df, args.target_amount or args.amount_col, AMOUNT_HINTS, "Target")
    src_st = resolve_column(src_df, args.source_status or args.status_col, STATUS_HINTS, "Source", required=False)
    tgt_st = resolve_column(tgt_df, args.target_status or args.status_col, STATUS_HINTS, "Target", required=False)

    print(f"Matched columns -> Key: [{src_key} vs {tgt_key}] | Amount: [{src_amt} vs {tgt_amt}] | Status: [{src_st} vs {tgt_st}]")

    res = reconcile(src_df, tgt_df, src_key, tgt_key, src_amt, tgt_amt, src_st, tgt_st, tolerance=args.tolerance)

    wb = openpyxl.Workbook()
    summary_df = pd.DataFrame([
        ("Exact Matches", len(res["matched"])),
        ("Discrepancies", len(res["discrepancies"])),
        ("Missing Records", len(res["missing"])),
        ("Duplicate Rows", len(res["duplicates"])),
        ("Source Total (HKD)", res["src_amt"]),
        ("Target Total (HKD)", res["tgt_amt"]),
        ("Net Variance (HKD)", round(res["src_amt"] - res["tgt_amt"], 2)),
    ], columns=["Metric", "Value"])

    write_sheet(wb.active, "Reconciliation Summary", summary_df, is_summary=True)
    wb.active.title = "Summary"
    write_sheet(wb.create_sheet("Discrepancies"), "Amount & Status Discrepancies", res["discrepancies"])
    write_sheet(wb.create_sheet("Missing_Records"), "Missing Records", res["missing"])
    write_sheet(wb.create_sheet("Duplicates"), "Duplicate Key IDs", res["duplicates"])
    write_sheet(wb.create_sheet("Matched_Records"), "Matched Records", res["matched"])

    args.output.parent.mkdir(parents=True, exist_ok=True)
    out_path = args.output
    try:
        wb.save(out_path)
    except PermissionError:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = out_path.with_name(f"{out_path.stem}_{ts}{out_path.suffix}")
        wb.save(out_path)
        print(f"[Notice] '{args.output.name}' is currently open in Excel, saved to '{out_path.name}' instead.")

    print(f"\nSummary -> Matched: {len(res['matched'])} | Discrepancies: {len(res['discrepancies'])} | Missing: {len(res['missing'])} | Duplicates: {len(res['duplicates'])}")
    print(f"Saved report to {out_path}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"\n[ERROR] {exc}")
    finally:
        if len(sys.argv) == 1:
            input("\nPress Enter to close...")
