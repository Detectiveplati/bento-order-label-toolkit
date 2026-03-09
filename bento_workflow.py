"""
bento_workflow.py  ·  v2.0
===========================
Full end-to-end GUI automation for Bento label-printing.
"""

import os, sys, re, time, glob, threading
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

ORDERS_URL = "http://54.169.54.60/ChilliPadiAdmin/Admin/Order/"
DOWNLOADS  = os.path.join(os.path.expanduser("~"), "Downloads")

# (text, exact_match)
DEFAULT_FILTERS = [
    ("bento",          False),
    ("set a",          True),
    ("set b",          True),
    ("set c",          True),
    ("set d",          True),
    ("set e",          True),
    ("set f",          True),
    ("set g",          True),
    ("pa packed meal", False),
]


# ── Menu filter ────────────────────────────────────────────────────────────────

def is_target_menu(menu, filters):
    """filters: list of (text, exact_match) tuples."""
    if pd.isna(menu):
        return False
    ml = str(menu).strip().lower()
    for text, exact in filters:
        text = text.strip().lower()
        if not text:
            continue
        if exact:
            if ml == text:
                return True
        else:
            if text in ml:
                return True
    return False


# ── Browser + Downloads watcher ───────────────────────────────────────────────

def open_and_watch(log_cb=print):
    """Open orders URL in browser and watch Downloads for a new CSV/XLS/XLSX."""
    import webbrowser
    before = set(
        glob.glob(os.path.join(DOWNLOADS, "*.csv")) +
        glob.glob(os.path.join(DOWNLOADS, "*.xls")) +
        glob.glob(os.path.join(DOWNLOADS, "*.xlsx"))
    )
    log_cb(f"Opening browser → {ORDERS_URL}")
    webbrowser.open(ORDERS_URL)
    log_cb("Watching Downloads for the exported file…  (up to 3 minutes)")
    log_cb("  → Log in, select your date range, then click Export Orders.")

    deadline  = time.time() + 180
    last_ping = time.time()
    while time.time() < deadline:
        after = set(
            glob.glob(os.path.join(DOWNLOADS, "*.csv")) +
            glob.glob(os.path.join(DOWNLOADS, "*.xls")) +
            glob.glob(os.path.join(DOWNLOADS, "*.xlsx"))
        )
        new = {f for f in (after - before) if not f.endswith(".crdownload")}
        if new:
            new_file = max(new, key=os.path.getmtime)
            time.sleep(1.5)
            log_cb(f"✓ Detected: {os.path.basename(new_file)}")
            return new_file
        if time.time() - last_ping >= 20:
            remaining = int(deadline - time.time())
            log_cb(f"  Still watching… ({remaining}s left)")
            last_ping = time.time()
        time.sleep(1)

    log_cb("No new file detected within 3 minutes.")
    return None


# ── Load CSV / XLS / XLSX ──────────────────────────────────────────────────────

def load_file(filepath):
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "utf-8", "latin-1"):
            try:
                return pd.read_csv(filepath, encoding=enc)
            except UnicodeDecodeError:
                continue
        return pd.read_csv(filepath, encoding="latin-1", errors="replace")
    elif ext == ".xls":
        dfs = pd.read_html(filepath)
        df  = dfs[0]
        df.columns = df.iloc[0]
        return df.drop(0).reset_index(drop=True)
    else:
        return pd.read_excel(filepath)


# ── Filter ─────────────────────────────────────────────────────────────────────

def filter_orders(df, filters):
    df.columns = [str(c).strip() for c in df.columns]

    menu_col = next((c for c in df.columns if c.lower() == "menu"), None)
    if menu_col is None:
        raise KeyError(f"No 'Menu' column found. Columns: {list(df.columns)}")

    filtered = df[df[menu_col].apply(lambda x: is_target_menu(x, filters))].copy()

    col_map = {}
    for c in df.columns:
        cl = c.lower().strip()
        if cl == "oid":
            col_map["OID"] = c
        elif "function" in cl and "date" in cl:
            col_map["Function Date"] = c
        elif cl == "pax":
            col_map["Pax"] = c

    missing = [k for k in ("OID", "Function Date", "Pax") if k not in col_map]
    if missing:
        raise KeyError(f"Missing columns: {missing}. Available: {list(df.columns)}")

    result = filtered[[col_map["OID"], col_map["Function Date"], col_map["Pax"], menu_col]].copy()
    result.columns = ["OID", "Function Date", "Pax", "Menu"]
    return result.reset_index(drop=True)


# ── Date parser ────────────────────────────────────────────────────────────────

def parse_function_date(s):
    """Parse a sortable datetime from 'Sat, 14 Mar 2026, 7:00 PM'."""
    if not s:
        return datetime.max
    s = str(s).strip()
    m = re.search(r'(\d{1,2})\s+([A-Za-z]+)\s+(\d{4}),\s*(\d{1,2}:\d{2}\s*[APap][Mm])', s)
    if m:
        for fmt in ("%d %b %Y %I:%M%p", "%d %B %Y %I:%M%p"):
            try:
                return datetime.strptime(
                    f"{m.group(1)} {m.group(2)} {m.group(3)} {m.group(4).replace(' ', '').upper()}",
                    fmt
                )
            except ValueError:
                pass
    m = re.search(r'(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})', s)
    if m:
        for fmt in ("%d %b %Y", "%d %B %Y"):
            try:
                return datetime.strptime(f"{m.group(1)} {m.group(2)} {m.group(3)}", fmt)
            except ValueError:
                pass
    return datetime.max


# ── Append to Excel ────────────────────────────────────────────────────────────

def append_to_template(filtered_df, output_path):
    """Append new rows (sorted by date asc) directly into output_path."""
    df = filtered_df.copy()
    df['_sort_key'] = df['Function Date'].apply(parse_function_date)
    df = df.sort_values('_sort_key').drop(columns=['_sort_key']).reset_index(drop=True)

    wb = load_workbook(output_path)
    ws = wb.active

    last_no = 0
    for row in ws.iter_rows(min_row=2):
        val = row[0].value
        if val is not None and str(val).strip() not in ("", "No."):
            try:
                last_no = max(last_no, int(float(str(val))))
            except ValueError:
                pass

    existing_oids = set()
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        v = row[0].value
        if v:
            existing_oids.add(str(v).strip())

    added = skipped = 0
    counter = last_no + 1

    for _, row in df.iterrows():
        oid      = str(row["OID"]).strip()
        fulldate = str(row["Function Date"]).strip()
        pax      = row["Pax"]

        if oid in existing_oids:
            skipped += 1
            continue

        dt = parse_function_date(fulldate)
        # Store as plain text so external software reads the formatted value directly
        if dt != datetime.max:
            date_str = dt.strftime("%d %B %Y").lstrip("0")  # "9 March 2026"
            time_str = dt.strftime("%I:%M%p")                # "09:30AM"
        else:
            date_str = fulldate
            time_str = ""

        r = ws.max_row + 1
        ws.cell(r, 1).value = counter
        ws.cell(r, 2).value = date_str
        ws.cell(r, 3).value = oid
        ws.cell(r, 4).value = f"{int(pax)} PAX"
        ws.cell(r, 5).value = None
        ws.cell(r, 6).value = time_str
        # Column G no longer written

        existing_oids.add(oid)
        counter += 1
        added   += 1

    wb.save(output_path)
    return added, skipped


# ── GUI Application ────────────────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Bento Label Printing  ·  Workflow Automation")
        self.resizable(True, True)
        self.minsize(640, 580)
        self._running  = False
        self._watching = False
        self._orders_path = tk.StringVar()
        self._output_path = tk.StringVar()
        self._build_ui()
        for text, exact in DEFAULT_FILTERS:
            self._filter_tv.insert("", tk.END, values=("exact" if exact else "contains", text))

    # ──────────────────────────────────────────────────────────────────────────
    def _build_ui(self):
        self.columnconfigure(0, weight=1)

        # Title
        tk.Label(
            self,
            text="Bento Label Printing  ·  Workflow Automation",
            font=("Segoe UI", 13, "bold"), fg="#2255aa", pady=8,
        ).grid(row=0, column=0, sticky="ew", padx=12)

        # ── Menu Filters ──────────────────────────────────────────────────────
        frm_f = ttk.LabelFrame(self, text=" Menu Filters ")
        frm_f.grid(row=1, column=0, sticky="ew", padx=10, pady=4)
        frm_f.columnconfigure(0, weight=1)

        tv_row = tk.Frame(frm_f)
        tv_row.grid(row=0, column=0, sticky="ew", padx=6, pady=(6, 2))
        tv_row.columnconfigure(0, weight=1)

        self._filter_tv = ttk.Treeview(
            tv_row, columns=("match", "filter"), show="headings",
            height=5, selectmode="extended",
        )
        self._filter_tv.heading("match",  text="Match",  anchor="w")
        self._filter_tv.heading("filter", text="Filter", anchor="w")
        self._filter_tv.column("match",  width=80,  stretch=False)
        self._filter_tv.column("filter", width=220, stretch=True)
        sb_f = ttk.Scrollbar(tv_row, orient=tk.VERTICAL, command=self._filter_tv.yview)
        self._filter_tv.config(yscrollcommand=sb_f.set)
        self._filter_tv.grid(row=0, column=0, sticky="ew")
        sb_f.grid(row=0, column=1, sticky="ns")

        add_row = tk.Frame(frm_f)
        add_row.grid(row=1, column=0, sticky="ew", padx=6, pady=(2, 6))
        add_row.columnconfigure(0, weight=1)

        self._filter_entry = ttk.Entry(add_row, font=("Segoe UI", 9))
        self._filter_entry.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self._filter_entry.bind("<Return>", lambda e: self._add_filter())

        ttk.Button(add_row, text="Add",    width=7,  command=self._add_filter   ).grid(row=0, column=1, padx=2)
        ttk.Button(add_row, text="Remove", width=8,  command=self._remove_filter).grid(row=0, column=2, padx=2)
        ttk.Button(add_row, text="Toggle exact/contains", command=self._toggle_match).grid(row=0, column=3, padx=(6, 2))

        # ── Orders file ───────────────────────────────────────────────────────
        frm_o = ttk.LabelFrame(self, text=" Step 1 — Orders Export File ")
        frm_o.grid(row=2, column=0, sticky="ew", padx=10, pady=4)
        frm_o.columnconfigure(0, weight=1)

        o_row = tk.Frame(frm_o)
        o_row.grid(row=0, column=0, sticky="ew", padx=6, pady=6)
        o_row.columnconfigure(0, weight=1)

        ttk.Entry(o_row, textvariable=self._orders_path, state="readonly",
                  font=("Segoe UI", 9)).grid(row=0, column=0, sticky="ew", padx=(0, 4))
        ttk.Button(o_row, text="Browse…",              command=self._browse_orders).grid(row=0, column=1, padx=2)
        self._watch_btn = ttk.Button(o_row, text="Open Browser & Watch", command=self._open_browser)
        self._watch_btn.grid(row=0, column=2, padx=2)

        # ── Output Excel ──────────────────────────────────────────────────────
        frm_x = ttk.LabelFrame(self, text=" Step 2 — Output Excel File  (rows will be appended) ")
        frm_x.grid(row=3, column=0, sticky="ew", padx=10, pady=4)
        frm_x.columnconfigure(0, weight=1)

        x_row = tk.Frame(frm_x)
        x_row.grid(row=0, column=0, sticky="ew", padx=6, pady=6)
        x_row.columnconfigure(0, weight=1)

        ttk.Entry(x_row, textvariable=self._output_path, state="readonly",
                  font=("Segoe UI", 9)).grid(row=0, column=0, sticky="ew", padx=(0, 4))
        ttk.Button(x_row, text="Browse…", command=self._browse_output).grid(row=0, column=1)

        # ── Run button ────────────────────────────────────────────────────────
        self._run_btn = ttk.Button(self, text="▶   Run Workflow", command=self._run)
        self._run_btn.grid(row=4, column=0, pady=8, ipadx=24, ipady=5)

        # ── Log ───────────────────────────────────────────────────────────────
        frm_l = ttk.LabelFrame(self, text=" Log ")
        frm_l.grid(row=5, column=0, sticky="nsew", padx=10, pady=(0, 10))
        frm_l.columnconfigure(0, weight=1)
        frm_l.rowconfigure(0, weight=1)
        self.rowconfigure(5, weight=1)

        self._log_txt = tk.Text(
            frm_l, height=10, state="disabled",
            font=("Consolas", 9), bg="#1e1e1e", fg="#d4d4d4",
            insertbackground="#d4d4d4", wrap="word",
        )
        log_sb = ttk.Scrollbar(frm_l, orient=tk.VERTICAL, command=self._log_txt.yview)
        self._log_txt.config(yscrollcommand=log_sb.set)
        self._log_txt.grid(row=0, column=0, sticky="nsew", padx=(6, 0), pady=6)
        log_sb.grid(row=0, column=1, sticky="ns", pady=6, padx=(0, 6))

        self._log_txt.tag_config("ok",   foreground="#4ec94e")
        self._log_txt.tag_config("warn", foreground="#f0c040")
        self._log_txt.tag_config("err",  foreground="#f04040")
        self._log_txt.tag_config("info", foreground="#9cdcfe")

    # ── filter helpers ────────────────────────────────────────────────────────
    def _add_filter(self):
        val = self._filter_entry.get().strip()
        if val:
            self._filter_tv.insert("", tk.END, values=("contains", val))
            self._filter_entry.delete(0, tk.END)

    def _remove_filter(self):
        for iid in self._filter_tv.selection():
            self._filter_tv.delete(iid)

    def _toggle_match(self):
        for iid in self._filter_tv.selection():
            cur = self._filter_tv.item(iid, "values")
            new_match = "exact" if cur[0] == "contains" else "contains"
            self._filter_tv.item(iid, values=(new_match, cur[1]))

    # ── file pickers ──────────────────────────────────────────────────────────
    def _browse_orders(self):
        path = filedialog.askopenfilename(
            title="Select exported orders file",
            initialdir=DOWNLOADS,
            filetypes=[("CSV / Excel", "*.csv *.xls *.xlsx"), ("All files", "*.*")],
        )
        if path:
            self._orders_path.set(path)

    def _browse_output(self):
        path = filedialog.askopenfilename(
            title="Select the Excel file to append orders into",
            filetypes=[("Excel workbook", "*.xlsx"), ("All files", "*.*")],
        )
        if path:
            self._output_path.set(path)

    # ── browser watcher ───────────────────────────────────────────────────────
    def _open_browser(self):
        if self._watching:
            return
        self._watching = True
        self._watch_btn.config(state="disabled", text="Watching…")
        threading.Thread(target=self._watch_thread, daemon=True).start()

    def _watch_thread(self):
        def cb(msg):
            self.after(0, lambda m=msg: self._log(m, "info"))
        path = open_and_watch(log_cb=cb)
        if path:
            self.after(0, lambda p=path: self._orders_path.set(p))
            self.after(0, lambda p=path: self._log(f"Orders file ready: {os.path.basename(p)}", "ok"))
        self._watching = False
        self.after(0, lambda: self._watch_btn.config(state="normal", text="Open Browser & Watch"))

    # ── run workflow ──────────────────────────────────────────────────────────
    def _run(self):
        if self._running:
            return
        orders  = self._orders_path.get().strip()
        output  = self._output_path.get().strip()
        filters = [
            (self._filter_tv.item(iid, "values")[1],
             self._filter_tv.item(iid, "values")[0] == "exact")
            for iid in self._filter_tv.get_children()
        ]
        if not orders:
            messagebox.showwarning("Missing file", "Please select or download an orders file first.", parent=self)
            return
        if not output:
            messagebox.showwarning("Missing file", "Please select the output Excel file.", parent=self)
            return
        if not filters:
            messagebox.showwarning("No filters", "Add at least one menu filter.", parent=self)
            return
        self._set_running(True)
        threading.Thread(
            target=self._workflow_thread,
            args=(orders, output, filters),
            daemon=True,
        ).start()

    def _workflow_thread(self, orders, output, filters):
        def log(msg, tag="info"):
            self.after(0, lambda m=msg, t=tag: self._log(m, t))
        try:
            log("── Loading orders file…")
            df = load_file(orders)
            log(f"   Loaded {len(df)} total rows")

            log("── Active filters:")
            for t, e in filters:
                mode = "exact (full match only)" if e else "contains (substring)"
                log(f"   {'[exact]    ' if e else '[contains] '} {t}  —  {mode}", "info")
            filtered = filter_orders(df, filters)
            n = len(filtered)
            log(f"   {n} matching row(s)", "ok" if n else "warn")
            if n > 0:
                log("   OID          │ Function Date                    │ Menu", "info")
                log("   " + "─" * 72, "info")
                for _, r in filtered.iterrows():
                    oid  = str(r["OID"]).strip()
                    date = str(r["Function Date"]).strip()
                    menu = str(r["Menu"]).strip()
                    log(f"   {oid:<12} │ {date:<32} │ {menu}", "ok")

            if n == 0:
                log("   No matching rows found — check the Menu column values.", "warn")
                self.after(0, lambda: self._set_running(False))
                return

            log(f"── Appending to {os.path.basename(output)}…")
            added, skipped = append_to_template(filtered, output)
            log(f"   Added   : {added} new row(s), sorted ascending by date", "ok")
            if skipped:
                log(f"   Skipped : {skipped} duplicate OID(s)", "warn")
            log(f"   Saved → {output}", "ok")
            log("── All done!", "ok")
        except Exception as exc:
            log(f"ERROR: {exc}", "err")
        finally:
            self.after(0, lambda: self._set_running(False))

    # ── internal helpers ──────────────────────────────────────────────────────
    def _log(self, msg, tag="info"):
        self._log_txt.config(state="normal")
        self._log_txt.insert(tk.END, msg + "\n", tag)
        self._log_txt.see(tk.END)
        self._log_txt.config(state="disabled")

    def _set_running(self, running):
        self._running = running
        self._run_btn.config(state="disabled" if running else "normal")


# ── Entry point ────────────────────────────────────────────────────────────────

def main():
    App().mainloop()


if __name__ == "__main__":
    main()
