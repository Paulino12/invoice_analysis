# streamlit_app.py
"""
Henbrook House — Streamlit app to analyze Pelican Pi invoice ZIPs

Features
- Upload a ZIP of .xlsx invoices.
- Robust parsing (dates, currency incl. parentheses negatives).
- Filters to approved suppliers only (case-insensitive contains).
- Global sort by Date (then Supplier, then Invoice Number).
- Preview results, supplier totals, credits, and skipped files.
- One-click download of henbrook_invoice_analysis.csv.

Run locally
    pip install -r requirements.txt  # see README
    streamlit run streamlit_app.py
"""
from __future__ import annotations

import io
import logging
import re
import tempfile
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any, List, Optional, Tuple

import pandas as pd
import streamlit as st
import zipfile

# ---------------- UI CONFIG ----------------
st.set_page_config(page_title="Henbrook Invoice Analyzer", page_icon="📦", layout="wide")
st.title("📦 Henbrook Invoice Analyzer")
st.caption("Upload a Pelican Pi ZIP of .xlsx invoices and generate **henbrook_invoice_analysis.csv**.")

# ---------------- CONSTANTS ----------------
APPROVED_SUPPLIERS = [
    "bidfood",
    "ncb foodservice - meat",
    "ncb foodservice - fresh produce",
    "majestic wine warehouses",
    "direct seafoods",
    "ritter courivaud",
    "vegetarian express ltd",
]

COLUMNS = [
    "Supplier", "Date", "Invoice Number", "PO Number", "Total", "Account Number", "Type of Invoice"
]

# Cell coordinates in each invoice (0-based)
ROW_DATE = 0; COL_DATE = 1
ROW_INVNO = 1; COL_INVNO = 1
ROW_SUPPLIER = 2; COL_SUPPLIER = 1
ROW_TYPE = 5; COL_TYPE = 0
ROW_PO = 9; COL_PO = 1
ROW_TOTAL = 12; COL_TOTAL = 1
ROW_ACCOUNT = 13; COL_ACCOUNT = 1

CURRENCY_PATTERN = re.compile(r"[£,\s]")
logger = logging.getLogger("henbrook.streamlit")

# ---------------- PARSERS ----------------

def parse_currency(val: Any) -> Optional[float]:
    """Parse currency strings like "£1,234.56", "(123.45)", "-£123" to float.
    Returns None if unparsable or empty.
    """
    if pd.isna(val):
        return None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        try:
            return float(val)
        except Exception:
            return None
    s = str(val).strip()
    if not s:
        return None
    is_paren_negative = s.startswith("(") and s.endswith(")")
    if is_paren_negative:
        s = s[1:-1]
    s = CURRENCY_PATTERN.sub("", s)
    try:
        num = float(s)
    except Exception:
        return None
    return -num if is_paren_negative else num


def parse_date_cell(val: Any) -> Optional[date]:
    """Parse a cell into a date object; fallback to Excel serial days."""
    if pd.isna(val):
        return None
    dt = pd.to_datetime(val, errors="coerce", dayfirst=True)
    if pd.notna(dt):
        return dt.date()
    try:
        num = float(val)
        dt2 = pd.to_datetime(num, unit="D", origin="1899-12-30", errors="coerce")
        if pd.notna(dt2):
            return dt2.date()
    except Exception:
        pass
    return None

# ---------------- DATA MODEL ----------------

@dataclass
class InvoiceRow:
    Supplier: Optional[str]
    Date: Optional[date]
    Invoice_Number: Optional[str]
    PO_Number: Optional[str]
    Total: Optional[float]
    Account_Number: Optional[str]
    Type_of_Invoice: Optional[str]
    Source_File: str

    def to_record(self) -> dict:
        return {
            "Supplier": self.Supplier,
            "Date": self.Date.isoformat() if isinstance(self.Date, date) else "",
            "Invoice Number": self.Invoice_Number or "",
            "PO Number": self.PO_Number or "",
            "Total": self.Total,
            "Account Number": self.Account_Number or "",
            "Type of Invoice": self.Type_of_Invoice or "",
        }

# ---------------- CORE EXTRACTORS ----------------

def extract_from_sheet(df: pd.DataFrame, source_name: str) -> InvoiceRow:
    """Pull required fields based on fixed coordinates (no headers)."""
    def get_cell(r: int, c: int) -> Any:
        try:
            return df.iat[r, c]
        except Exception as e:
            raise ValueError(f"Missing cell r{r} c{c}: {e}")

    supplier = get_cell(ROW_SUPPLIER, COL_SUPPLIER)
    inv_date = parse_date_cell(get_cell(ROW_DATE, COL_DATE))
    inv_no = get_cell(ROW_INVNO, COL_INVNO)
    po_no = get_cell(ROW_PO, COL_PO)
    total = parse_currency(get_cell(ROW_TOTAL, COL_TOTAL))
    account = get_cell(ROW_ACCOUNT, COL_ACCOUNT)
    inv_type_raw = get_cell(ROW_TYPE, COL_TYPE)
    inv_type = str(inv_type_raw).strip() if not pd.isna(inv_type_raw) else ""

    return InvoiceRow(
        Supplier=str(supplier).strip() if not pd.isna(supplier) else "",
        Date=inv_date,
        Invoice_Number=str(inv_no).strip() if not pd.isna(inv_no) else "",
        PO_Number=str(po_no).strip() if not pd.isna(po_no) else "",
        Total=total,
        Account_Number=str(account).strip() if not pd.isna(account) else "",
        Type_of_Invoice=inv_type,
        Source_File=source_name,
    )


def process_zip_bytes(zip_bytes: bytes) -> Tuple[List[InvoiceRow], List[Tuple[str, str]]]:
    """Read a ZIP (bytes), iterate .xlsx files, parse to InvoiceRow list.
    Returns (rows, skipped) where skipped items include (filename, error_msg).
    """
    rows: List[InvoiceRow] = []
    skipped: List[Tuple[str, str]] = []

    with zipfile.ZipFile(io.BytesIO(zip_bytes), 'r') as zf:
        # Work inside a temp dir so pandas/openpyxl can read extracted files
        with tempfile.TemporaryDirectory(prefix="henbrook_web_") as tmpdir:
            tmp = Path(tmpdir)
            zf.extractall(tmp)
            xlsx_files = sorted(tmp.rglob("*.xlsx"))
            for f in xlsx_files:
                try:
                    df = pd.read_excel(f, header=None, engine="openpyxl")
                    rows.append(extract_from_sheet(df, f.name))
                except Exception as e:
                    skipped.append((f.name, f"{type(e).__name__}: {e}"))
    return rows, skipped


def build_dataframe(rows: List[InvoiceRow]) -> pd.DataFrame:
    """Create the analysis DataFrame with exact columns, whitelist filter, and date sort."""
    df = pd.DataFrame((r.to_record() for r in rows), columns=COLUMNS)

    # Filter to approved suppliers (contains, case-insensitive)
    pattern = "|".join(map(re.escape, APPROVED_SUPPLIERS))
    mask = df["Supplier"].str.contains(pattern, case=False, na=False)
    df = df.loc[mask].reset_index(drop=True)

    # Global sort by Date, then Supplier, then Invoice Number (tiebreakers)
    _date_sort = pd.to_datetime(df["Date"], errors="coerce")
    df = (
        df.assign(_date_sort=_date_sort)
          .sort_values(["_date_sort", "Supplier", "Invoice Number"], kind="stable")
          .drop(columns=["_date_sort"])
    )
    return df


# ---------------- STREAMLIT UI ----------------
with st.sidebar:
    st.header("Upload")
    uploaded = st.file_uploader("Invoice ZIP (.zip)", type=["zip"], accept_multiple_files=False)
    run_btn = st.button("Analyze ZIP", type="primary", use_container_width=True, disabled=uploaded is None)

if run_btn and uploaded is not None:
    try:
        rows, skipped = process_zip_bytes(uploaded.getvalue())
        df = build_dataframe(rows)

        # Preview metrics
        total_loaded = len(df)
        credits_count = int((df["Type of Invoice"].str.upper() == "CREDIT TO").sum())
        col1, col2, col3 = st.columns(3)
        col1.metric("Invoices (whitelist)", f"{total_loaded}")
        col2.metric("Credits", f"{credits_count}")
        col3.metric("Skipped files", f"{len(skipped)}")

        st.subheader("Preview — henbrook_invoice_analysis.csv")
        st.dataframe(df.head(500), use_container_width=True)

        # --- Supplier totals (signed) — custom display + order + credits + difference ---
        st.subheader("Top suppliers by amount (signed) — by Supplier & Account Number")

        DISPLAY_NAME_MAP = {
            "direct seafoods": "Direct Seafood",
            "ritter courivaud": "Ritter",
            "vegetarian express ltd": "Vegetarian express",
            "ncb foodservice - meat": "NCB Meat",
            "ncb foodservice - fresh produce": "NCBFresh",
            "bidfood": "Bidfood",
            "majestic wine warehouses": "Majestic Wine House",
        }

        def display_supplier_name(raw: str) -> str:
            s = str(raw or "").strip()
            low = s.casefold()
            for key, label in DISPLAY_NAME_MAP.items():
                if key in low:
                    return label
            return s

        # Tag special accounts (Bidfood Bistro = 19900935)
        def account_tag(supplier_disp: str, account_no: str) -> str:
            if supplier_disp == "Bidfood" and account_no == "19900935":
                return f"{supplier_disp} (BISTRO)"
            return supplier_disp

        # Clean Account Number to string (so groupby is stable)
        acc = df["Account Number"].astype(str).str.strip().replace({"nan": ""})

        tmp = df.assign(
            Supplier_Display=df["Supplier"].map(display_supplier_name),
            Account_Number_Clean=acc.replace("", "—"),
            Type_Upper=df["Type of Invoice"].str.upper(),
        )

        # Apply (BISTRO) tag
        tmp["Supplier_Display"] = [
            account_tag(supp, acct if acct != "" else "—")
            for supp, acct in zip(tmp["Supplier_Display"], tmp["Account_Number_Clean"])
        ]

        keys = ["Supplier_Display", "Account_Number_Clean"]

        # A) TOTAL (signed sum, unchanged behavior)
        totals_signed = (
            tmp.groupby(keys, dropna=False)["Total"]
            .sum(min_count=1)
        )

        # B) CREDITS (absolute sum of credit rows)
        credits_abs = (
            tmp.loc[tmp["Type_Upper"] == "CREDIT TO"]
            .assign(Cabs=lambda x: x["Total"].abs())
            .groupby(keys, dropna=False)["Cabs"]
            .sum(min_count=1)
        )

        # Combine; keep Total as-is, add Credits; compute Difference = Total - Credits
        totals_by_sup_acc = (
            pd.DataFrame({"Total": totals_signed})
            .join(pd.DataFrame({"Credits": credits_abs}), how="left")
            .reset_index()
        )

        # Blank cell when no credits
        totals_by_sup_acc["Credits"] = totals_by_sup_acc["Credits"].where(
            totals_by_sup_acc["Credits"].notna() & (totals_by_sup_acc["Credits"] != 0), pd.NA
        )

        # Difference = Total - (Credits or 0)
        totals_by_sup_acc["Difference"] = totals_by_sup_acc["Total"] - totals_by_sup_acc["Credits"].fillna(0)

        # Custom order exactly like your list
        CUSTOM_ORDER = [
            "Direct Seafood",
            "Ritter",
            "Vegetarian express",
            "NCB Meat",
            "NCBFresh",
            "Bidfood",
            "Bidfood (BISTRO)",
            "Majestic Wine House (BISTRO)",  # add a tag rule in account_tag() if/when needed
        ]
        cat = pd.api.types.CategoricalDtype(categories=CUSTOM_ORDER, ordered=True)
        totals_by_sup_acc["Supplier_Order"] = totals_by_sup_acc["Supplier_Display"].astype(cat)

        totals_by_sup_acc = (
            totals_by_sup_acc
            .sort_values(["Supplier_Order", "Total"], ascending=[True, False], kind="stable")
            .drop(columns=["Supplier_Order"])
            .rename(columns={
                "Supplier_Display": "Supplier",
                "Account_Number_Clean": "Account Number",
            })
        )[["Supplier", "Account Number", "Total", "Credits", "Difference"]]

        st.dataframe(totals_by_sup_acc, use_container_width=True, height=360)


        # Skipped files
        if skipped:
            st.markdown("**Skipped files**")
            st.dataframe(pd.DataFrame(skipped, columns=["File", "Error"]), use_container_width=True)

        # Download
        csv_bytes = df.to_csv(index=False).encode("utf-8")
        st.download_button(
            label="⬇️ Download henbrook_invoice_analysis.csv",
            data=csv_bytes,
            file_name="henbrook_invoice_analysis.csv",
            mime="text/csv",
            use_container_width=True,
        )
    except zipfile.BadZipFile:
        st.error("The uploaded file is not a valid ZIP. Please upload a .zip exported from Pelican Pi.")
    except Exception as e:
        st.error(f"Unexpected error: {type(e).__name__}: {e}")
        st.exception(e)

# Helpful info
st.divider()
st.markdown(
    """
**How this works**
1. Extracts every `.xlsx` inside your ZIP to a temporary folder.
2. Reads required cells by fixed coordinates.
3. Parses dates and currency (handles £, commas, negatives, and `(123.45)` style).
4. Filters to approved suppliers only.
5. Sorts globally by date (then supplier, invoice no.) and outputs a single CSV.
"""
)
