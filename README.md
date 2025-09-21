Henbrook Invoice Analyzer (Streamlit)

Analyze Pelican Pi invoice ZIPs locally in your browser and export a single CSV: henbrook_invoice_analysis.csv.

What it does

Accepts a ZIP of Excel invoices (.xlsx), one invoice per file

Reads fixed cell coordinates (no headers!)

Parses:

Dates (standard formats or Excel serial)

Currency (handles £, commas, -123, and (123.45) negatives)

Filters to these suppliers (case-insensitive “contains”):

Bidfood

NCB Foodservice - Meat

NCB Foodservice - Fresh Produce

Majestic Wine Warehouses

Direct Seafoods

Ritter Courivaud

Vegetarian Express Ltd

Sorts globally by Date (then Supplier, then Invoice Number)

Lets you preview results, see supplier totals & skipped files

Exports a single CSV: henbrook_invoice_analysis.csv

Project structure
.
├─ analyze_invoices.py # your CLI script (optional to keep)
├─ streamlit_app.py # Streamlit web app (upload → analyze → download)
├─ requirements.txt # Python deps for the app
└─ README.md # this file

Requirements

Python 3.10+

Recommended: virtual environment (venv or conda)

Create requirements.txt:

streamlit>=1.34
pandas>=2.1
openpyxl>=3.1

Setup & run (local)

# 1) Activate a venv (optional but recommended)

python -m venv .venv

# Windows

.venv\\Scripts\\activate

# macOS/Linux

source .venv/bin/activate

# 2) Install deps

pip install -r requirements.txt

# 3) Run the app

streamlit run streamlit_app.py

Open the local URL Streamlit prints (usually http://localhost:8501
).

How to use

Click Upload and choose your Pelican Pi ZIP of invoices.

Press Analyze ZIP.

Review the preview table, supplier totals, and skipped files.

Click ⬇️ Download henbrook_invoice_analysis.csv to save the result.

Notes & design choices

Resilient parsing: if a file is malformed, it’s skipped and logged in the “Skipped files” table.

Whitelist-only output: only the seven suppliers listed above are kept.

No name normalization: suppliers are filtered by a case-insensitive substring match; the names are kept as they appear in each invoice.

Sorting: by Date → Supplier → Invoice Number, so everything stays in chronological order.

Learning-focused code

The app is intentionally:

Well commented at each step (parsing, extraction, filtering, sorting).

Structured in small functions — easy to read and test.

No hidden magic — just pandas, openpyxl, zipfile, Streamlit.
