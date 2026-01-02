
import pandas as pd
import re


# ---------------- NORMALIZE ----------------
def normalize(text):
    if pd.isna(text):
        return ""
    text = str(text).lower()
    text = re.sub(r"[^\w\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


# ---------------- MAIN FUNCTION ----------------
def get_masterbatch_grinding_stock(stock_file):
    xls = pd.ExcelFile(stock_file)

    target_sheet = None
    for sheet in xls.sheet_names:
        name = sheet.lower()
        if "masterbatch" in name or "grinding" in name:
            target_sheet = sheet
            break

    if target_sheet is None:
        raise Exception("Masterbatch & Grinding sheet not found")

    SKIP_ITEMS = {
        normalize("Green Old remafin PL62420154-ZN"),
        normalize("Termoform-Wh1437   BT WHITE"),
    }

    stock_data = {}

    # ---------- MASTER BATCH (row 49) ----------
    df_mb = pd.read_excel(stock_file, sheet_name=target_sheet, header=49)
    df_mb.columns = [str(c).strip().lower() for c in df_mb.columns]

    if "grade" in df_mb.columns and "total stock" in df_mb.columns:
        df_mb = df_mb[["grade", "total stock"]].dropna()

        df_mb["total stock"] = pd.to_numeric(
            df_mb["total stock"], errors="coerce"
        )
        df_mb = df_mb.dropna(subset=["total stock"])

        df_mb["_key"] = df_mb["grade"].apply(normalize)
        df_mb = df_mb[~df_mb["_key"].isin(SKIP_ITEMS)]

        stock_data.update(
            df_mb.groupby("_key")["total stock"].sum().to_dict()
        )

    # ---------- GRINDING (row 90) ----------
    df_gr = pd.read_excel(stock_file, sheet_name=target_sheet, header=90)
    df_gr.columns = [str(c).strip().lower() for c in df_gr.columns]

    if "items" in df_gr.columns and "total kgs" in df_gr.columns:
        df_gr = df_gr[["items", "total kgs"]].dropna()

        df_gr["total kgs"] = pd.to_numeric(
            df_gr["total kgs"], errors="coerce"
        )
        df_gr = df_gr.dropna(subset=["total kgs"])

        df_gr["_key"] = df_gr["items"].apply(normalize)
        df_gr = df_gr[~df_gr["_key"].isin(SKIP_ITEMS)]

        stock_data.update(
            df_gr.groupby("_key")["total kgs"].sum().to_dict()
        )

    return stock_data