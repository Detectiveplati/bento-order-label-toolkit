import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side
import re, sys, os, shutil
from datetime import datetime
import tkinter as tk
from tkinter import filedialog

# ── ANSI colours for terminal output ──────────────────────────────────────────
GRN  = "\033[92m"
YEL  = "\033[93m"
RED  = "\033[91m"
CYN  = "\033[96m"
BLD  = "\033[1m"
RST  = "\033[0m"

BANNER = f"""
{CYN}{BLD}╔══════════════════════════════════════════════════╗
║        Orders Filter & Retention Updater         ║
║         Bento + Set A–G  │  v1.0                 ║
╚══════════════════════════════════════════════════╝{RST}
"""

# ── Helpers ────────────────────────────────────────────────────────────────────

def is_bento_or_set(menu):
    if pd.isna(menu): return False
    m = str(menu)
    if 'bento' in m.lower(): return True
    if re.search(r'\bSet [A-G]\b', m, re.IGNORECASE): return True
    return False


def load_orders(filepath):
    """Load an XLS (HTML-format) or XLSX orders file."""
    ext = os.path.splitext(filepath)[1].lower()
    if ext in ('.xls',):
        dfs = pd.read_html(filepath)
        df = dfs[0]
        df.columns = df.iloc[0]
        df = df.drop(0).reset_index(drop=True)
    else:
        df = pd.read_excel(filepath)
    return df


def filter_orders(df):
    """Return filtered DataFrame with only OID, Function Date, Pax."""
    filtered = df[df['Menu'].apply(is_bento_or_set)].copy()
    filtered = filtered[['OID', 'Function Date', 'Pax']].reset_index(drop=True)
    return filtered


def save_filtered_excel(df, output_path):
    """Save filtered data to Excel matching original plain table style."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Filtered Orders"

    thin   = Side(style='thin', color='000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    headers    = ['OID', 'Function Date', 'Pax']
    col_widths = [14, 30, 8]

    for col, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font      = Font(name='Arial', bold=True, size=10)
        cell.alignment = Alignment(horizontal='left', vertical='center')
        cell.border    = border
        ws.column_dimensions[cell.column_letter].width = w

    for row_idx, (_, row) in enumerate(df.iterrows(), 2):
        for col, val in enumerate([row['OID'], row['Function Date'], row['Pax']], 1):
            cell = ws.cell(row=row_idx, column=col, value=val)
            cell.font      = Font(name='Arial', size=10)
            cell.alignment = Alignment(horizontal='left', vertical='center')
            cell.border    = border

    wb.save(output_path)


def append_to_retention(filtered_df, retention_path, output_path):
    """Append new filtered rows to the retention file, filling all columns."""
    shutil.copy(retention_path, output_path)
    wb = load_workbook(output_path)
    ws = wb.active

    # Find last used No.
    last_no = 0
    for row in ws.iter_rows(min_row=2):
        val = row[0].value
        if val is not None and str(val).strip() not in ('', 'No.'):
            try: last_no = max(last_no, int(float(str(val))))
            except: pass

    # Get existing OIDs to avoid duplicates
    existing_oids = set()
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        v = row[0].value
        if v: existing_oids.add(str(v).strip())

    date_fmt = 'd\\ mmmm\\ yyyy'
    time_fmt = 'h:mmAM/PM'
    pax_fmt  = '0" PAX"'
    date_formula = '=INT(DATEVALUE(_xlfn.TEXTBEFORE(_xlfn.TEXTAFTER(SUBSTITUTE(G{r}, CHAR(160), " "), ", "), ",")))'
    time_formula = '=TEXT(TIMEVALUE(TRIM(MID(G{r}, FIND(",",G{r}, FIND(",",G{r})+1)+1, 99))),"h:mmAM/PM")'

    added = 0
    skipped = 0
    counter = last_no + 1

    for _, row in filtered_df.iterrows():
        oid      = str(row['OID']).strip()
        fulldate = str(row['Function Date']).strip()
        pax      = row['Pax']

        if oid in existing_oids:
            skipped += 1
            continue

        r = ws.max_row + 1
        ws.cell(r, 1).value = counter
        ws.cell(r, 2).value = date_formula.format(r=r)
        ws.cell(r, 2).number_format = date_fmt
        ws.cell(r, 3).value = oid
        ws.cell(r, 4).value = pax
        ws.cell(r, 4).number_format = pax_fmt
        ws.cell(r, 5).value = None   # Vegetarian — left blank
        ws.cell(r, 6).value = time_formula.format(r=r)
        ws.cell(r, 6).number_format = time_fmt
        ws.cell(r, 7).value = fulldate

        existing_oids.add(oid)
        counter += 1
        added += 1

    wb.save(output_path)
    return added, skipped


def pick_files(title, max_count):
    """Open a file-explorer dialog to select up to max_count Excel files."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    paths = filedialog.askopenfilenames(
        parent=root,
        title=title,
        filetypes=[("Excel files", "*.xls *.xlsx"), ("All files", "*.*")],
    )
    root.destroy()
    files = list(paths)[:max_count]
    return files


def pick_file(title):
    """Open a file-explorer dialog to select a single Excel file."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askopenfilename(
        parent=root,
        title=title,
        filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
    )
    root.destroy()
    return path if path else None


def pick_folder(title):
    """Open a folder-explorer dialog to select an output directory."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askdirectory(parent=root, title=title)
    root.destroy()
    return path if path else None


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    print(BANNER)

    # ── Step 1: collect order files ───────────────────────────────────────────
    print(f"\n{BLD}STEP 1 — Select Order Files (.xls / .xlsx){RST}")
    print(f"  A file picker will open — you can select multiple files at once (up to 7).")
    order_files = pick_files("Step 1 — Select Order Files (up to 7)", max_count=7)
    if not order_files:
        print(f"{RED}No files selected. Exiting.{RST}")
        sys.exit(1)
    for f in order_files:
        print(f"  {GRN}✓ {os.path.basename(f)}{RST}")

    # ── Step 2: optional retention file ───────────────────────────────────────
    print(f"\n{BLD}STEP 2 — Select Retention File (optional){RST}")
    print(f"  A file picker will open — close/cancel to skip.")
    retention_file = pick_file("Step 2 — Select Retention File (cancel to skip)")
    if retention_file:
        print(f"  {GRN}✓ {os.path.basename(retention_file)}{RST}")
    else:
        print(f"  {YEL}Skipped — no retention file selected.{RST}")

    # ── Step 3: output folder ─────────────────────────────────────────────────
    print(f"\n{BLD}STEP 3 — Select Output Folder{RST}")
    print(f"  A folder picker will open — cancel to use current directory.")
    out_dir = pick_folder("Step 3 — Select Output Folder")
    if not out_dir:
        out_dir = os.getcwd()
    os.makedirs(out_dir, exist_ok=True)
    print(f"  {GRN}Saving outputs to: {out_dir}{RST}")

    # ── Process each file ─────────────────────────────────────────────────────
    print(f"\n{CYN}{BLD}── Processing ─────────────────────────────────────────{RST}")

    all_filtered = []

    for i, filepath in enumerate(order_files, 1):
        fname = os.path.basename(filepath)
        print(f"\n[{i}/{len(order_files)}] {fname}")

        try:
            df = load_orders(filepath)
            print(f"  Loaded {len(df)} orders")
            filtered = filter_orders(df)
            print(f"  Filtered to {len(filtered)} Bento / Set A–G rows")

            # Save individual filtered file
            stem      = os.path.splitext(fname)[0]
            out_name  = f"Filtered_{stem}.xlsx"
            out_path  = os.path.join(out_dir, out_name)
            save_filtered_excel(filtered, out_path)
            print(f"  {GRN}Saved → {out_name}{RST}")

            all_filtered.append(filtered)

        except Exception as e:
            print(f"  {RED}Error processing {fname}: {e}{RST}")

    # ── Append to retention file ───────────────────────────────────────────────
    if retention_file and all_filtered:
        print(f"\n{CYN}{BLD}── Updating Retention File ────────────────────────────{RST}")
        combined = pd.concat(all_filtered, ignore_index=True).drop_duplicates(subset='OID')
        timestamp   = datetime.now().strftime("%Y%m%d_%H%M%S")
        ret_outname = f"Retention_Updated_{timestamp}.xlsx"
        ret_outpath = os.path.join(out_dir, ret_outname)

        added, skipped = append_to_retention(combined, retention_file, ret_outpath)
        print(f"  {GRN}Added   : {added} new rows{RST}")
        if skipped:
            print(f"  {YEL}Skipped : {skipped} duplicate OIDs{RST}")
        print(f"  {GRN}Saved → {ret_outname}{RST}")

    # ── Summary ───────────────────────────────────────────────────────────────
    print(f"\n{GRN}{BLD}── Done! All files saved to: {out_dir} ──{RST}\n")
    input("Press Enter to exit...")


if __name__ == "__main__":
    main()
