import pandas as pd
import re


# ---------------- NORMALIZATION ----------------
def normalize(text):
    if pd.isna(text):
        return ""
    text = str(text).lower()
    text = re.sub(r"[^\w\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


# ---------------- SKIP FG ITEMS ----------------
SKIP_FG_ITEMS = {
    normalize("Cold Box (CB-12)"),
    normalize("Cold Box (CB-12) Cap Only"),
    normalize("Cold Box (CB-17)"),
    normalize("Cold Box (CB-20)"),
    normalize("Cold Box (CB-20) Cap Only"),
    normalize("Cold Box (CB-20) Body Only"),
    normalize("Ice Pack bottle 0.30 Ltr"),
    normalize("Ice Pack bottle 0.40 Ltr (Purchase)"),
    normalize("Wastage Scrap Of Plastic"),
}


# ---------------- READ FG STOCK ----------------
def read_plastipack_fg_stock(stock_file):

    xls = pd.ExcelFile(stock_file)

    for sheet in xls.sheet_names:

        # Header starts from row 6
        df = pd.read_excel(stock_file, sheet_name=sheet, header=5)

        if df.empty:
            continue

        # Normalize headers
        norm_cols = {col: normalize(col) for col in df.columns}

        fg_col = None
        qty_col = None

        for original, norm in norm_cols.items():
            if "finish" in norm and "good" in norm:
                fg_col = original
            if "at factory" in norm:
                qty_col = original

        if not fg_col or not qty_col:
            continue

        data = df[[fg_col, qty_col]].dropna(how="all")

        # Normalize FG names
        data["key"] = data[fg_col].apply(normalize)

        # 🔴 SKIP unwanted FG items
        data = data[~data["key"].isin(SKIP_FG_ITEMS)]

        return dict(zip(data["key"], data[qty_col]))

    raise Exception(
        "Plastipack Finished Goods sheet not found "
        "(Expected columns containing 'Finish Good' and 'At Factory')"
    )



