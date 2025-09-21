#!/usr/bin/env python3
"""
Henbrook House — Local Invoice Analysis Tool (whitelist + single CSV output)

Usage:
    python analyze_invoices.py --zip path/to/invoices.zip --out .

Outputs (written to --out):
  1) henbrook_invoice_analysis.csv         # filtered to approved suppliers only (exact columns)

Console preview includes:
  - total invoices loaded (after filter), files skipped
  - top suppliers by amount (signed)
  - credits count
"""
from __future__ import annotations

import argparse
import logging
import re
import sys
import tempfile
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any, List, Optional, Tuple

import pandas as pd
import zipfile

# ---------- Logging ----------
logger = logging.getLogger("henbrook.invoices")

# ---------- Constants ----------
COLUMNS = [
    "Supplier", "Date", "Invoice Number", "PO Number",
    "Total", "Account Number", "Type of Invoice",
]

# Supplier whitelist (case-insensitive CONTAINS match)
SUPPLIER_WHITELIST = [
    "bidfood",
    "ncb foodservice - meat",
    "ncb foodservice - fresh produce",
    "majestic wine warehouses",
    "direct seafoods",
    "ritter courivaud",
    "vegetarian express ltd",
]

# Canonical names for consistency in output
SUPPLIER_CANONICAL = {
    "bidfood": "Bidfood",
    "ncb foodservice - meat": "NCB Foodservice - Meat",
    "ncb foodservice - fresh produce": "NCB Foodservice - Fresh Produce",
    "majestic wine warehouses": "Majestic Wine Warehouses",
    "direct seafoods": "Direct Seafoods",
    "ritter courivaud": "Ritter Courivaud",
    "vegetarian express ltd": "Vegetarian Express Ltd",
}

CURRENCY_PATTERN = re.compile(r"[£,\s]")

# Coordinates per spec (0-based)
ROW_DATE = 0; COL_DATE = 1
ROW_INVNO = 1; COL_INVNO = 1
ROW_SUPPLIER = 2; COL_SUPPLIER = 1
ROW_TYPE = 5; COL_TYPE = 0
ROW_PO = 9; COL_PO = 1
ROW_TOTAL = 12; COL_TOTAL = 1
ROW_ACCOUNT = 13; COL_ACCOUNT = 1


# ---------- Parsing helpers ----------
def parse_currency(val: Any) -> Optional[float]:
    """Parse currency like '£1,234.56', '(123.45)', '-£123' to float."""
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
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    s = CURRENCY_PATTERN.sub("", s)
    try:
        num = float(s)
    except Exception:
        return None
    return -num if neg else num


def parse_date_cell(val: Any) -> Optional[date]:
    """Parse a cell into a date object; fall back to Excel serial days."""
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


# ---------- Data model ----------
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


# ---------- Extraction ----------
def extract_from_sheet(df: pd.DataFrame, source_name: str) -> InvoiceRow:
    """Extract required fields from a raw DataFrame read with header=None."""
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


def process_zip(zip_path: Path) -> Tuple[List[InvoiceRow], List[Tuple[str, str]]]:
    """Extract the ZIP, iterate .xlsx files, parse rows. Returns (rows, skipped)."""
    rows: List[InvoiceRow] = []
    skipped: List[Tuple[str, str]] = []

    with tempfile.TemporaryDirectory(prefix="henbrook_invoices_") as tmpdir:
        tmpdir_path = Path(tmpdir)
        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(tmpdir_path)
        xlsx_files = sorted(tmpdir_path.rglob("*.xlsx"))
        if not xlsx_files:
            logger.warning("No .xlsx files found in the ZIP.")
        for f in xlsx_files:
            try:
                df = pd.read_excel(f, header=None, engine="openpyxl")
                rows.append(extract_from_sheet(df, f.name))
            except Exception as e:
                msg = f"{type(e).__name__}: {e}"
                logger.warning("Skipping %s — %s", f.name, msg)
                skipped.append((f.name, msg))
    return rows, skipped


# ---------- Output ----------
def _canonicalize_supplier(name: Any) -> str:
    s = str(name or "").strip()
    low = s.casefold()
    for key, canon in SUPPLIER_CANONICAL.items():
        if key in low:
            return canon
    return s


def _sort_by_date(df: pd.DataFrame) -> pd.DataFrame:
    _date_sort = pd.to_datetime(df["Date"], errors="coerce")
    return (
        df.assign(_date_sort=_date_sort)
          .sort_values(["_date_sort", "Supplier", "Invoice Number"], kind="stable")
          .drop(columns=["_date_sort"])
    )


def write_csv(out_dir: Path, rows: List[InvoiceRow], skipped: List[Tuple[str, str]]):
    # Build DataFrame with exact columns
    df = pd.DataFrame((r.to_record() for r in rows), columns=COLUMNS)

    # Canonicalise + filter to approved suppliers
    df["Supplier"] = df["Supplier"].map(_canonicalize_supplier)
    allowed = set(SUPPLIER_CANONICAL.values())
    df = df[df["Supplier"].isin(allowed)].reset_index(drop=True)

    # Global sort by date, then Supplier, then Invoice Number
    df = _sort_by_date(df)

    # Save CSV
    analysis_path = out_dir / "henbrook_invoice_analysis.csv"
    df.to_csv(analysis_path, index=False)

    skipped_df = (
        pd.DataFrame(skipped, columns=["File", "Error"])
        if skipped else pd.DataFrame(columns=["File", "Error"])
    )
    return analysis_path, df, skipped_df


def console_preview(summary_df: pd.DataFrame, skipped_df: pd.DataFrame) -> None:
    total_loaded = len(summary_df)
    skipped_count = len(skipped_df)
    credits_count = int((summary_df["Type of Invoice"].str.upper() == "CREDIT TO").sum())

    print("\n=== Henbrook Invoice Analysis — Console Summary ===")
    print(f"Invoices loaded (whitelist only): {total_loaded}")
    print(f"Files skipped:                    {skipped_count}")
    print(f"Credits count:                    {credits_count}")

    print("\n-- Top suppliers by amount (signed) --")
    supplier_totals = (
        summary_df.groupby("Supplier", dropna=False)["Total"]
        .sum(min_count=1)
        .sort_values(ascending=False)
        .reset_index()
    )
    print(supplier_totals.head(10).to_string(index=False))

    print("\n-- Sample of henbrook_invoice_analysis.csv --")
    print(summary_df.head(10).to_string(index=False))

    if skipped_count:
        print("\n-- Skipped files --")
        print(skipped_df.to_string(index=False))


# ---------- CLI ----------
def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Henbrook House — Analyze invoice ZIP of .xlsx files (whitelist + single CSV output)"
    )
    parser.add_argument("--zip", required=True, type=Path, help="Path to Pelican Pi invoices ZIP")
    parser.add_argument(
        "--out", default=Path("."), type=Path,
        help="Output directory for henbrook_invoice_analysis.csv (default: .)",
    )
    args = parser.parse_args(argv)

    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")

    zip_path: Path = args.__dict__["zip"]
    out_dir: Path = args.out

    if not zip_path.exists():
        logger.error("ZIP not found: %s", zip_path)
        return 2

    out_dir.mkdir(parents=True, exist_ok=True)

    logger.info("Processing ZIP: %s", zip_path)
    rows, skipped = process_zip(zip_path)

    analysis_path, summary_df, skipped_df = write_csv(out_dir, rows, skipped)

    print("\nCSV output:")
    print(f"  - {analysis_path}")

    console_preview(summary_df, skipped_df)
    return 0


if __name__ == "__main__":
    sys.exit(main())
