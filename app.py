# app.py — VBA-equivalent (GenerateReportsFast) in Python/Streamlit

import streamlit as st
import pandas as pd
import numpy as np
import re, io
from datetime import datetime
from zipfile import ZipFile
from pathlib import Path

st.set_page_config(page_title="Safety Stock — VBA Logic", layout="wide")
st.title("Safety Stock — VBA Logic (Without PO / ROYSPEC / SS Report)")

st.markdown("1) Upload **Safety Stock** Excel (feuille source = `Sheet1`) → 2) Click **Generate**")

# ===================== Excel reading (robuste) =====================
def read_excel_upload(uploaded_file, sheet_name="Sheet1", header=0):
    """Lit un UploadedFile Streamlit (.xlsx/.xls/.xlsb) en mémoire et retourne un DataFrame."""
    raw = uploaded_file.read()
    bio = io.BytesIO(raw)
    name = (getattr(uploaded_file, "name", "") or "").lower()
    ext = Path(name).suffix
    # moteur par extension (préférer .xlsx)
    if ext == ".xlsx":
        engine = "openpyxl"
    elif ext == ".xls":
        engine = "xlrd"   # nécessite xlrd installé si tu veux rester en .xls ; sinon enregistre en .xlsx
    elif ext == ".xlsb":
        engine = "pyxlsb"
    else:
        engine = "openpyxl"
    # lire
    try:
        xl = pd.ExcelFile(bio, engine=engine)
    except Exception as e:
        raise ValueError(f"Impossible d'ouvrir le fichier ({ext}) : {e}")
    if not xl.sheet_names:
        raise ValueError("Aucune feuille détectée. Réenregistre en 'Classeur Excel (.xlsx)'.")
    target_sheet = sheet_name if sheet_name in xl.sheet_names else xl.sheet_names[0]
    bio.seek(0)
    return pd.read_excel(bio, sheet_name=target_sheet, header=header, engine=engine)

# ===================== VBA column mapping helpers =====================
def _pick(df, names, fallback=None):
    """
    Retourne le nom de colonne présent dans df parmi 'names' (synonymes), sinon
    tente 'fallback' (index 0-based ou lettre Excel 'A','B',...).
    """
    for n in names:
        if n in df.columns: return n
    low = {c.lower(): c for c in df.columns}
    for n in names:
        if n.lower() in low: return low[n.lower()]
    if fallback is not None:
        # int -> index
        if isinstance(fallback, int) and 0 <= fallback < len(df.columns):
            return df.columns[fallback]
        # lettre(s) Excel -> index
        if isinstance(fallback, str):
            abc = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
            idx = 0
            for ch in fallback.upper():
                if ch not in abc: continue
                idx = idx*26 + (abc.index(ch)+1)
            idx -= 1
            if 0 <= idx < len(df.columns):
                return df.columns[idx]
    return None

def _is_royspec(val):
    if pd.isna(val): return False
    s = re.sub(r"[^A-Z0-9]", "", str(val).upper())
    return ("ROYSPEC" in s) or bool(re.search(r"RO\S*SPEC", s))  # tolère variantes RO*SPEC

# ===================== Core VBA-equivalent logic =====================
def _compute_metrics(df, col_ss, col_oh, col_amu):
    """
    Ajoute:
      - AS = SS/AMU    (colonne M dans VBA)
      - AS2 = (SS+OH)/AMU (colonne N)
      - Months_Covered = OH/AMU (colonne O)
    """
    ss  = pd.to_numeric(df[col_ss], errors="coerce")
    oh  = pd.to_numeric(df[col_oh], errors="coerce")
    amu = pd.to_numeric(df[col_amu], errors="coerce").replace(0, np.nan)

    df["AS"] = (ss / amu).round(1)                  # = E/G
    df["AS2"] = ((ss + oh) / amu).round(1)          # = (E+K)/G
    df["Months_Covered"] = (oh / amu).round(1)      # = K/G
    return df

def _process_sheet_like_vba(
    df, *, col_item, col_promised, col_ss, col_oh, col_amu,
    cutoff_date=None, check_date=False, add_cumulative=False
):
    """
    Reproduit ProcessSheet(ws, checkDate, cutoffDate, addCumulative):
      - filtre dates (si check_date) : PromisedDate >= cutoff (et isdate)
      - calcule AS/AS2/Months_Covered
      - supprime lignes où AS > 3
      - trie par Item puis Promised Date asc
      - ajoute Cumulative (cumul de AS2 par Item) si demandé
    """
    out = df.copy()

    # 1) Filtre dates
    if check_date:
        prom = pd.to_datetime(out[col_promised], errors="coerce")
        if cutoff_date is None:
            cutoff_date = pd.Timestamp.today() - pd.DateOffset(months=18)
        out = out[ prom.notna() & (prom >= cutoff_date) ].copy()

    if len(out) == 0:
        return out

    # 2) Métriques
    out = _compute_metrics(out, col_ss, col_oh, col_amu)

    # 3) Supprimer AS > 3
    out = out[ out["AS"].isna() | (out["AS"] <= 3) ].copy()
    if len(out) == 0:
        return out

    # 4) Tri
    out[col_promised] = pd.to_datetime(out[col_promised], errors="coerce")
    out = out.sort_values([col_item, col_promised], ascending=[True, True], kind="mergesort")

    # 5) Cumul par Item de AS2
    if add_cumulative:
        out["Cumulative"] = out.groupby(out[col_item])["AS2"].cumsum().round(1)

    return out

def generate_reports_like_vba(df_source):
    """
    Reproduit GenerateReportsFast :
      - split en 3 groupes: Without PO, ROYSPEC, SS Report (reste)
      - post-process (dates/metrics/filter/sort/cumulative)
    """
    # ====== Colonnes (selon ton VBA: A=Item, H=Supplier, I=PO, L=Promised, E=SS, G=AMU, K=OH) ======
    col_item     = _pick(df_source, ["Item No","Item","Item Number"], fallback="A")
    col_supplier = _pick(df_source, ["Supplier","Supplier Name","Vendor"], fallback="H")
    col_po       = _pick(df_source, ["PO Number","PO No.","PO","Purchase Order"], fallback="I")
    col_promised = _pick(df_source, ["Promised Date","Promised date"], fallback="L")
    col_ss       = _pick(df_source, ["SS","SS qty","SS Qty","Safety Stock","Safety stock"], fallback="E")
    col_amu      = _pick(df_source, ["AMU","Avg Monthly Usage","Average Monthly Usage"], fallback="G")
    col_oh       = _pick(df_source, ["OH","OH qty","OH Qty","On-Hand","On hand qty","On hand"], fallback="K")

    missing = [name for name, col in {
        "Item": col_item, "Supplier": col_supplier, "PO": col_po,
        "Promised Date": col_promised, "SS": col_ss, "AMU": col_amu, "OH": col_oh
    }.items() if col is None]
    if missing:
        raise ValueError(f"Colonnes introuvables (ajuste le mapping) : {missing}")

    # ====== Split initial (comme la boucle VBA) ======
    has_po = df_source[col_po].astype(str).str.strip().ne("") & df_source[col_po].notna()
    is_roy = df_source[col_supplier].apply(_is_royspec)

    df_without_po = df_source[ ~has_po ].copy()
    df_royspec    = df_source[ has_po & is_roy ].copy()
    df_ss_report  = df_source[ has_po & (~is_roy) ].copy()

    # ====== Post-traitement (ProcessSheet) ======
    cutoff = pd.Timestamp.today() - pd.DateOffset(months=18)
    out_without_po = _process_sheet_like_vba(
        df_without_po, col_item=col_item, col_promised=col_promised,
        col_ss=col_ss, col_oh=col_oh, col_amu=col_amu,
        cutoff_date=cutoff, check_date=False, add_cumulative=False
    )
    out_royspec = _process_sheet_like_vba(
        df_royspec, col_item=col_item, col_promised=col_promised,
        col_ss=col_ss, col_oh=col_oh, col_amu=col_amu,
        cutoff_date=cutoff, check_date=True, add_cumulative=False
    )
    out_ss_report = _process_sheet_like_vba(
        df_ss_report, col_item=col_item, col_promised=col_promised,
        col_ss=col_ss, col_oh=col_oh, col_amu=col_amu,
        cutoff_date=cutoff, check_date=True, add_cumulative=True
    )

    return {
        "Without PO": out_without_po,
        "ROYSPEC": out_royspec,
        "SS Report": out_ss_report
    }

# ===================== UI: upload + run + downloads =====================
ss_file = st.file_uploader("Safety Stock (.xlsx/.xls/.xlsb)", type=["xlsx","xls","xlsb"])

if st.button("Generate"):
    if not ss_file:
        st.error("Please upload the Safety Stock file.")
        st.stop()

    # Lis la feuille source (comme VBA: 'Sheet1', header en 1re ligne)
    try:
        df_source = read_excel_upload(ss_file, sheet_name="Sheet1", header=0)
    except Exception as e:
        st.error(str(e))
        st.stop()

    # Aperçu en-têtes & 10 lignes
    with st.expander("🔎 Preview (Sheet1)"):
        st.write(list(df_source.columns))
        st.dataframe(df_source.head(10))

    # Appliquer la logique VBA
    try:
        reports = generate_reports_like_vba(df_source)
    except ValueError as e:
        st.error(str(e))
        st.stop()

    # Aperçu 5 lignes/rapport
    with st.expander("👀 Samples"):
        for name, d in reports.items():
            st.write(f"**{name}** — {len(d)} rows")
            if len(d): st.dataframe(d.head(5))

    # Exports
    def to_excel_bytes(df, sheet_name="Sheet1"):
        bio = io.BytesIO()
        with pd.ExcelWriter(bio, engine="openpyxl") as w:
            df.to_excel(w, index=False, sheet_name=sheet_name)
        return bio.getvalue()

    out_files = {}
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    for name, d in reports.items():
        data = to_excel_bytes(d, sheet_name=name[:31])
        out_files[f"{name}_{ts}.xlsx"] = data

    # ZIP + boutons
    zipbio = io.BytesIO()
    with ZipFile(zipbio, "w") as z:
        for fname, data in out_files.items():
            z.writestr(fname, data)

    st.success("Reports generated ✅")
    st.download_button("⬇️ Download ALL (.zip)", data=zipbio.getvalue(),
                       file_name=f"VBA_Reports_{ts}.zip")
    for fname, data in out_files.items():
        st.download_button(f"Download {fname}", data=data, file_name=fname)
