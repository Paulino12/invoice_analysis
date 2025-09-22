# main.py
"""
FastAPI backend for Henbrook Invoice Analyzer.
- POST /analyze : multipart/form-data with field 'file' (the invoices ZIP)
  returns JSON with summary, totals, and the CSV content.
- GET  /healthz  : health check
"""

from __future__ import annotations
from fastapi import FastAPI, File, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from typing import Any, List, Tuple
from dataclasses import dataclass
from datetime import date
import pandas as pd
import zipfile, io, re
# add at top
import numpy as np
from fastapi.encoders import jsonable_encoder


app = FastAPI(title="Henbrook Invoice Analyzer")

# allow your Next.js domain in production; during dev you can use "*"
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # tighten later to your domain(s)
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ---------- constants ----------
COLUMNS = [
    "Supplier", "Date", "Invoice Number", "PO Number",
    "Total", "Account Number", "Type of Invoice",
]

APPROVED = [
    "bidfood",
    "ncb foodservice - meat",
    "ncb foodservice - fresh produce",
    "majestic wine warehouses",
    "direct seafoods",
    "ritter courivaud",
    "vegetarian express ltd",
]

DISPLAY_NAME_MAP = {  # for the totals table only
    "direct seafoods": "Direct Seafood",
    "ritter courivaud": "Ritter",
    "vegetarian express ltd": "Vegetarian express",
    "ncb foodservice - meat": "NCB Meat",
    "ncb foodservice - fresh produce": "NCBFresh",
    "bidfood": "Bidfood",
    "majestic wine warehouses": "Majestic Wine House",
}
BIDFOOD_BISTRO_ACC = "19900935"  # special label

CURRENCY_PATTERN = re.compile(r"[£,\s]")

# fixed cell coordinates (0-based)
R_DATE, C_DATE = 0, 1
R_INV,  C_INV  = 1, 1
R_SUP,  C_SUP  = 2, 1
R_TYP,  C_TYP  = 5, 0
R_PO,   C_PO   = 9, 1
R_TOT,  C_TOT  = 12, 1
R_ACC,  C_ACC  = 13, 1

# ---------- parsing ----------
def parse_currency(val: Any) -> float | None:
    if pd.isna(val): return None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    s = str(val).strip()
    if not s: return None
    neg = s.startswith("(") and s.endswith(")")
    if neg: s = s[1:-1]
    s = CURRENCY_PATTERN.sub("", s)
    try:
        x = float(s)
        return -x if neg else x
    except Exception:
        return None

def parse_date_cell(val: Any) -> str:
    if pd.isna(val): return ""
    dt = pd.to_datetime(val, errors="coerce", dayfirst=True)
    if pd.notna(dt): return dt.date().isoformat()
    # Excel serial fallback
    try:
        num = float(val)
        dt2 = pd.to_datetime(num, unit="D", origin="1899-12-30", errors="coerce")
        if pd.notna(dt2): return dt2.date().isoformat()
    except Exception:
        pass
    return ""

@dataclass
class Row:
    supplier: str
    date: str
    inv_no: str
    po_no: str
    total: float | None
    account: str
    inv_type: str
    source: str

    def to_record(self) -> dict:
        return {
            "Supplier": self.supplier,
            "Date": self.date,
            "Invoice Number": self.inv_no,
            "PO Number": self.po_no,
            "Total": self.total,
            "Account Number": self.account,
            "Type of Invoice": self.inv_type,
        }

def read_xlsx(fbytes: bytes, fname: str) -> Row:
    df = pd.read_excel(io.BytesIO(fbytes), header=None, engine="openpyxl")
    def get(r: int, c: int) -> Any:
        return df.iat[r, c]
    supplier = str(get(R_SUP, C_SUP)).strip() if not pd.isna(get(R_SUP, C_SUP)) else ""
    date_iso = parse_date_cell(get(R_DATE, C_DATE))
    inv_no = str(get(R_INV, C_INV)).strip() if not pd.isna(get(R_INV, C_INV)) else ""
    po_no = str(get(R_PO, C_PO)).strip() if not pd.isna(get(R_PO, C_PO)) else ""
    total = parse_currency(get(R_TOT, C_TOT))
    account = str(get(R_ACC, C_ACC)).strip() if not pd.isna(get(R_ACC, C_ACC)) else ""
    inv_type_raw = get(R_TYP, C_TYP)
    inv_type = str(inv_type_raw).strip() if not pd.isna(inv_type_raw) else ""
    return Row(supplier, date_iso, inv_no, po_no, total, account, inv_type, fname)

def process_zip(file: UploadFile) -> tuple[pd.DataFrame, list[tuple[str, str]]]:
    rows: list[Row] = []
    skipped: list[tuple[str, str]] = []
    z = zipfile.ZipFile(io.BytesIO(file.file.read()))
    for name in z.namelist():
        if not name.lower().endswith(".xlsx"):
            continue
        try:
            rows.append(read_xlsx(z.read(name), name.split("/")[-1]))
        except Exception as e:
            skipped.append((name, f"{type(e).__name__}: {e}"))
    df = pd.DataFrame((r.to_record() for r in rows), columns=COLUMNS)
    # filter approved suppliers (contains, case-insensitive)
    pattern = "|".join(map(re.escape, APPROVED))
    mask = df["Supplier"].str.contains(pattern, case=False, na=False)
    df = df.loc[mask].reset_index(drop=True)
    # global sort by date -> supplier -> invoice number
    _ds = pd.to_datetime(df["Date"], errors="coerce")
    df = df.assign(_date_sort=_ds).sort_values(["_date_sort", "Supplier", "Invoice Number"], kind="stable").drop(columns=["_date_sort"])
    return df, skipped

def display_name(supplier_raw: str) -> str:
    low = str(supplier_raw or "").casefold()
    for key, label in DISPLAY_NAME_MAP.items():
        if key in low:
            return label
    return supplier_raw

def tag_account(supplier_disp: str, account: str) -> str:
    if supplier_disp == "Bidfood" and account == BIDFOOD_BISTRO_ACC:
        return f"{supplier_disp} (BISTRO)"
    return supplier_disp

def build_totals(df: pd.DataFrame) -> pd.DataFrame:
    acc = df["Account Number"].astype(str).str.strip().replace({"nan": ""}).replace("", "—")
    tmp = df.assign(
        Supplier_Display=df["Supplier"].map(display_name),
        Account_Number_Clean=acc,
        Type_Upper=df["Type of Invoice"].str.upper(),
    )
    tmp["Supplier_Display"] = [
        tag_account(supp, acct) for supp, acct in zip(tmp["Supplier_Display"], tmp["Account_Number_Clean"])
    ]
    keys = ["Supplier_Display", "Account_Number_Clean"]

    # TOTAL signed sum (unchanged)
    totals_signed = tmp.groupby(keys, dropna=False)["Total"].sum(min_count=1)

    # CREDITS absolute sum of credits
    credits_abs = (
        tmp.loc[tmp["Type_Upper"] == "CREDIT TO"]
           .assign(Cabs=lambda x: x["Total"].abs())
           .groupby(keys, dropna=False)["Cabs"]
           .sum(min_count=1)
    )

    out = (
        pd.DataFrame({"Total": totals_signed})
          .join(pd.DataFrame({"Credits": credits_abs}), how="left")
          .reset_index()
          .rename(columns={"Supplier_Display":"Supplier","Account_Number_Clean":"Account Number"})
    )
    # Difference = Total - Credits (Credits may be NaN)
    out["Difference"] = out["Total"] - out["Credits"].fillna(0)

    # make blanks for 0 / NaN credits in UI
    out["Credits"] = out["Credits"].where(out["Credits"].notna() & (out["Credits"] != 0), pd.NA)
    # ...
    return out[["Supplier","Account Number","Total","Credits","Difference"]]
# ---------- routes ----------
@app.get("/healthz")
def healthz():
    return {"ok": True}

@app.post("/analyze")
async def analyze(file: UploadFile = File(...)):
    try:
        df, skipped = process_zip(file)
        csv_text = df.to_csv(index=False)

        totals_df = build_totals(df)

        # Convert NaN / pd.NA to None so JSON is valid
        totals_records = totals_df.replace({np.nan: None}).to_dict(orient="records")

        summary = {
            "invoices_loaded": int(len(df)),
            "credits_count": int((df["Type of Invoice"].str.upper() == "CREDIT TO").sum()),
            "skipped": skipped,
        }

        # Use jsonable_encoder to be extra safe
        payload = jsonable_encoder({
            "summary": summary,
            "totals": totals_records,
            "csv": csv_text,
        })
        return JSONResponse(payload)

    except zipfile.BadZipFile:
        return JSONResponse({"error": "Invalid ZIP."}, status_code=400)
    except Exception as e:
        return JSONResponse({"error": f"{type(e).__name__}: {e}"}, status_code=500)
