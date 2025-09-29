import io
import zipfile
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side


# =========================
# UI / config
# =========================
st.set_page_config(page_title="Safety Stock report", layout="wide")

LOGO_PATH = Path("assets/logo.png")  # logo facultatif
col_logo, col_title = st.columns([1, 6])
with col_logo:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH), use_container_width=True)
with col_title:
    st.markdown("<h1 style='margin:0'>Safety Stock report</h1>", unsafe_allow_html=True)


with st.expander("Settings", expanded=True):
    c1, c2, c3 = st.columns(3)
    with c1:
        sheet_name = st.text_input("Sheet name (Safety Stock)", value="Raw Data")
    with c2:
        cutoff_months = st.number_input("Cut-off (months before today)", 1, 60, 18)
    with c3:
        as_threshold = st.number_input("Delete rows where AS >", 0.0, 24.0, 3.0, step=0.5)

st.caption(
    "Required headers in Safety Stock file: "
    "`Item No`, `Description`, `UOM`, `SS Qty`, `OH Qty`, `Planner`, "
    "`AMU`, `Supplier`, `PO No.`, `Ship`, `Qty Due`, `Promised Date`"
)

# Uploaders
ss_file = st.file_uploader("Safety Stock (.xlsx only)", type=["xlsx"])
planning_file = st.file_uploader("Planning Report (.xlsx, optional)", type=["xlsx"])


# =========================
# Constants / helpers
# =========================
REQUIRED_COLS = [
    "Item No", "Description", "UOM", "SS Qty", "OH Qty", "Planner",
    "AMU", "Supplier", "PO No.", "Ship", "Qty Due", "Promised Date"
]
NUMERIC_COLS = ["SS Qty", "OH Qty", "AMU", "Qty Due", "Ship"]
DATE_COLS = ["Promised Date"]

HEADER_BG = "4EA72E"  # vert
HEADER_FG = "E8E8E8"  # gris clair


# -------- mapping des colonnes ----------
COLUMN_MAP = {
    "item": "Item No", "item no": "Item No", "item no.": "Item No",
    "ss qty": "SS Qty", "ss qty.": "SS Qty", "ssqty": "SS Qty",
    "oh qty": "OH Qty", "oh.qty": "OH Qty", "oh qty.": "OH Qty",
    "amu": "AMU", "avg monthly usage": "AMU",
    "descr": "Description", "description": "Description",
    "uom": "UOM", "unit": "UOM",
    "planner": "Planner", "planner name": "Planner",
    "supplier": "Supplier", "vendor": "Supplier",
    "po no": "PO No.", "po no.": "PO No.", "po number": "PO No.",
    "ship": "Ship", "shipment": "Ship",
    "qty due": "Qty Due", "due qty": "Qty Due",
    "promised date": "Promised Date", "promised dt": "Promised Date",
    "promise date": "Promised Date",
}

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    new_cols = []
    for c in df.columns:
        key = str(c).strip()
        low = key.lower().replace("_", " ").replace("-", " ").strip()
        std = COLUMN_MAP.get(low, key)
        new_cols.append(std)
    df.columns = new_cols
    return df


def read_excel_upload(upload, sheet_name="Raw Data") -> pd.DataFrame:
    if upload is None:
        return None
    if not upload.name.lower().endswith(".xlsx"):
        raise ValueError("Please upload an Excel Workbook (.xlsx).")

    try:
        return pd.read_excel(upload, sheet_name=sheet_name, dtype=str, engine="openpyxl")
    except Exception:
        upload.seek(0)
        return pd.read_excel(upload, sheet_name=0, dtype=str, engine="openpyxl")


def check_and_cast(df: pd.DataFrame) -> pd.DataFrame:
    df = normalize_columns(df)
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        raise ValueError("Missing columns: " + ", ".join([f"`{m}`" for m in missing]))
    df = df[REQUIRED_COLS].copy()

    for c in NUMERIC_COLS:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for c in DATE_COLS:
        df[c] = pd.to_datetime(df[c], errors="coerce", dayfirst=True)

    df["Supplier"] = df["Supplier"].astype(str).str.strip()
    df["PO No."] = df["PO No."].astype(str).str.strip().replace({"nan": ""})
    df["Item No"] = df["Item No"].astype(str).str.strip()
    return df


def df_to_xlsx_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name="Sheet1")
    buf.seek(0)
    return buf.getvalue()


# =========================
# Main processing
# =========================
if st.button("Generate", type="primary", disabled=ss_file is None):
    try:
        raw_df = read_excel_upload(ss_file, sheet_name=sheet_name)
        base = check_and_cast(raw_df)

        # SS Report (tri, AS, filtres…)
        ss_report = base.copy()
        ss_report["AS"] = ss_report["SS Qty"] / ss_report["AMU"]
        ss_report["AS T"] = (ss_report["SS Qty"] + ss_report["Qty Due"]) / ss_report["AMU"]
        ss_report["PO Covered"] = ss_report["Qty Due"] / ss_report["AMU"]
        ss_report = ss_report[ss_report["AS"] <= as_threshold]

        # ROYSPEC
        royspec_mask = ss_report["Supplier"].str.contains("royspec", case=False, na=False)
        royspec = ss_report[royspec_mask].copy()
        ss_report = ss_report[~royspec_mask].copy()

        # WITHOUT PO
        without_po_mask = (base["PO No."].isna()) | (base["PO No."] == "")
        without_po = base[without_po_mask].copy()
        ss_report = ss_report[~((ss_report["PO No."].isna()) | (ss_report["PO No."] == ""))].copy()

        # WITHOUT SPR (simple: PO vide + pas de planning relié)
        without_spr = without_po.copy()

        # ========= UI previews =========
        st.success("Files generated ✅")

        tabs = st.tabs(["RAW", "SS Report", "ROYSPEC", "Without PO", "Without SPR"])
        with tabs[0]:
            st.dataframe(base.head(200), use_container_width=True)
        with tabs[1]:
            st.dataframe(ss_report.head(200), use_container_width=True)
        with tabs[2]:
            st.dataframe(royspec.head(200), use_container_width=True)
        with tabs[3]:
            st.dataframe(without_po.head(200), use_container_width=True)
        with tabs[4]:
            st.dataframe(without_spr.head(200), use_container_width=True)

        # ========= Downloads =========
        c1, c2, c3, c4, c5 = st.columns(5)
        with c1:
            st.download_button("⬇️ RAW.xlsx", df_to_xlsx_bytes(base), "RAW.xlsx")
        with c2:
            st.download_button("⬇️ SS Report.xlsx", df_to_xlsx_bytes(ss_report), "SS Report.xlsx")
        with c3:
            st.download_button("⬇️ ROYSPEC.xlsx", df_to_xlsx_bytes(royspec), "ROYSPEC.xlsx")
        with c4:
            st.download_button("⬇️ Without PO.xlsx", df_to_xlsx_bytes(without_po), "Without PO.xlsx")
        with c5:
            st.download_button("⬇️ Without SPR.xlsx", df_to_xlsx_bytes(without_spr), "Without SPR.xlsx")

        # ZIP all
        named = {
            "RAW": base, "SS_Report": ss_report,
            "ROYSPEC": royspec, "Without_PO": without_po, "Without_SPR": without_spr
        }
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for fname, df in named.items():
                if df is None or df.empty:
                    continue
                zf.writestr(f"{fname}.xlsx", df_to_xlsx_bytes(df))
        buf.seek(0)
        st.download_button("⬇️ Download ALL (ZIP)", buf.getvalue(), "SafetyStock_Outputs.zip", mime="application/zip")

    except Exception as e:
        st.error(str(e))
