# Append_data.py
# Reads a customer ID column and quantity column from a specified tab of daily
# report files and appends them as date columns in the historical workbook.
#
# As of right now, this is designed to work for specific excel files that are designed a certain way.
# The source file will have a YYYY-MM-DD date somewhere in the file name. That date will be copied to the correct column in the historical file with the corresponding data for each customer.
# If the customer were to not exist, it will be added to the bottom of the list. (shouldn't be any additional customers)
#
# update these for each project:
SOURCE_HEADER_ROW  = 4          # Row 5 in Excel (0-indexed = 4)
COL_CUSTOMER_ID    = 2          # Column C (0-indexed: A=0, B=1, C=2, D=3...)
COL_QUANTITY       = 4          # Column E (0-indexed)
SOURCE_SHEET_NAME  = "Soybeans" # Tab name in the source file
HIST_ID_HEADER     = "Customer" # Header name in row 1 of the historical file

import sys, re, pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from pathlib import Path


def resolve(p):
    return str(Path(p).resolve())


def get_date(filepath):
    name = Path(filepath).stem
    m = re.search(r'(\d{4})-(\d{2})-(\d{2})', name)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    m = re.search(r'(20\d{2})_(\d{1,2})_(\d{1,2})(?:_|$)', name)
    if m:
        return f"{m.group(1)}-{m.group(2).zfill(2)}-{m.group(3).zfill(2)}"
    return None


def read_source(path):
    df = pd.read_excel(path, sheet_name=SOURCE_SHEET_NAME, header=None, dtype=str)
    data = df.iloc[SOURCE_HEADER_ROW:].reset_index(drop=True)
    result = pd.DataFrame({
        "CustomerID": data.iloc[:, COL_CUSTOMER_ID].str.strip(),
        "Quantity":   pd.to_numeric(data.iloc[:, COL_QUANTITY], errors="coerce")
    })
    result = result.dropna(subset=["CustomerID"])
    result = result[result["CustomerID"] != ""]
    return result.set_index("CustomerID")


def get_headers(ws):
    return {str(ws.cell(row=1, column=c).value).strip(): c
            for c in range(1, ws.max_column + 1)
            if ws.cell(row=1, column=c).value is not None}


def get_customers(ws, id_col):
    return {str(ws.cell(row=r, column=id_col).value).strip(): r
            for r in range(2, ws.max_row + 1)
            if ws.cell(row=r, column=id_col).value is not None}


def append_date(wb, ws, date_str, source_df, customers):
    headers = get_headers(ws)
    id_col  = headers[HIST_ID_HEADER]

    if date_str in headers:
        new_col = headers[date_str]
    else:
        date_cols = {h: c for h, c in headers.items() if re.match(r'\d{4}-\d{2}-\d{2}', str(h))}
        if date_cols:
            insert_after = max(date_cols.values())
            for d in sorted(date_cols):
                if d <= date_str:
                    insert_after = date_cols[d]
            new_col = insert_after + 1
            ws.insert_cols(new_col)
        else:
            new_col = ws.max_column + 1
        cell = ws.cell(row=1, column=new_col, value=date_str)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for cid, row in source_df.iterrows():
        if cid in customers:
            ws.cell(row=customers[cid], column=new_col, value=row["Quantity"])
        else:
            new_row = ws.max_row + 1
            ws.cell(row=new_row, column=id_col, value=cid)
            ws.cell(row=new_row, column=new_col, value=row["Quantity"])
            customers[cid] = new_row

    return customers


def run_folder(folder_path, hist_path):
    folder = Path(folder_path)
    if not folder.exists():
        print(f"Folder not found: {folder_path}"); sys.exit(1)

    files = [(get_date(f), f) for f in folder.glob("*.xlsx") if get_date(f)]
    if not files:
        print("No dated .xlsx files found."); sys.exit(1)

    files.sort(key=lambda x: x[0])
    print(f"Found {len(files)} files to process\n")

    hist_resolved = resolve(hist_path)
    wb = load_workbook(hist_resolved)
    ws = wb.active
    headers = get_headers(ws)
    if HIST_ID_HEADER not in headers:
        print(f"Header '{HIST_ID_HEADER}' not found in historical file.")
        print(f"Headers found: {list(headers.keys())}")
        sys.exit(1)

    customers = get_customers(ws, headers[HIST_ID_HEADER])
    print(f"{len(customers)} existing customers loaded\n")

    for i, (date_str, filepath) in enumerate(files, 1):
        print(f"[{i}/{len(files)}] {date_str} — {filepath.name}")
        try:
            customers = append_date(wb, ws, date_str, read_source(filepath), customers)
        except Exception as e:
            print(f"  ERROR: {e} — skipping")

    print("\nSaving...")
    wb.save(hist_resolved)
    print(f"Done! Saved to: {hist_resolved}")


def run_single(source_path, hist_path):
    date_str = get_date(source_path)
    if not date_str:
        print(f"No date found in filename: {Path(source_path).name}"); sys.exit(1)

    print(f"Date: {date_str}")
    hist_resolved = resolve(hist_path)
    wb = load_workbook(hist_resolved)
    ws = wb.active
    headers = get_headers(ws)
    if HIST_ID_HEADER not in headers:
        print(f"Header '{HIST_ID_HEADER}' not found in historical file.")
        print(f"Headers found: {list(headers.keys())}")
        sys.exit(1)

    customers = get_customers(ws, headers[HIST_ID_HEADER])
    append_date(wb, ws, date_str, read_source(source_path), customers)
    wb.save(hist_resolved)
    print(f"Saved to: {hist_resolved}")


def clean(p):
    p = p.strip()
    if len(p) >= 2 and p[0] == p[-1] and p[0] in ('"', "'"):
        p = p[1:-1]
    return p


def main():
    args = sys.argv[1:]
    if len(args) == 3 and args[0] == "--folder":
        run_folder(args[1], args[2])
    elif len(args) == 2:
        run_single(args[0], args[1])
    elif len(args) == 0:
        print("Drag files/folders into the terminal when prompted, then press Enter.\n")
        src  = clean(input("Path to source folder (or single file): "))
        hist = clean(input("Path to historical master file:         "))
        mode = input("single or folder? ").strip().lower()
        if mode == "folder":
            run_folder(src, hist)
        else:
            run_single(src, hist)
    else:
        print("Usage: python append_daily_report.py [--folder] <source> <historical>")
        sys.exit(1)


if __name__ == "__main__":
    main()