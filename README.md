# Bento Order Label Printing Toolkit

Automation tools for exporting, filtering, and writing Bento/Set orders into an Excel label-printing template.

## Tools

### `bento_workflow.exe` (main tool)
Full end-to-end GUI workflow:
1. Opens the orders site in your browser and auto-detects the downloaded export
2. Filters orders by configurable menu keywords (Bento, Set A–G, PA Packed Meal, etc.) with per-filter exact or contains matching
3. Appends filtered rows into a chosen Excel file — existing data is untouched, duplicates skipped, rows sorted ascending by function date

**Output columns:** No. · Date · OID · Pax · Vegetarian · Time

### `filter_orders.py` / `filter_orders.exe`
Standalone script that filters a raw orders Excel/CSV file by Bento or Set A–G entries, saves the result as a styled `.xlsx`, and optionally appends to a retention file.

## Usage

No installation required. Download `bento_workflow.exe` from `dist/` and run it directly.

See [instructions.html](instructions.html) for a full step-by-step guide (open in any browser).

## Requirements (for running from source)

```
pip install pandas openpyxl
```

Python 3.10+ on Windows.

## Repo Structure

```
├── bento_workflow.py     # Main GUI workflow script
├── filter_orders.py      # Standalone orders filter script
├── instructions.html     # User guide (open in browser)
└── dist/
    ├── bento_workflow.exe
    └── filter_orders.exe
```
