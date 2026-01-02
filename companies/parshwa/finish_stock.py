import pandas as pd
import re
from rapidfuzz import process, fuzz

# ---------------- NORMALIZATION ----------------
def normalize(text):
    if pd.isna(text):
        return ""
    text = str(text).lower()

    # spelling normalization
    replacements = {
        "galvanise": "galvanize",
        "colour": "color",
        "fibre": "fiber",
        "aluminium": "aluminum"
    }
    for k, v in replacements.items():
        text = text.replace(k, v)

    # remove only problematic symbols, keep numbers and letters separated
    text = re.sub(r'[^\w\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text


# ---------------- FINISHED GOODS CLOSING ----------------
def get_finished_goods_closing(stock_file):
    xls = pd.ExcelFile(stock_file)

    for sheet in xls.sheet_names:
        raw_df = pd.read_excel(stock_file, sheet_name=sheet, header=None)

        header_row = None
        for i in range(0, 20):
            row_text = " ".join(raw_df.iloc[i].astype(str).str.lower())
            if "finished good" in row_text:
                header_row = i
                break

        if header_row is None:
            continue

        header_1 = raw_df.iloc[header_row]
        header_2 = raw_df.iloc[header_row + 1]

        merged_headers = []
        for h1, h2 in zip(header_1, header_2):
            h1 = "" if pd.isna(h1) else str(h1)
            h2 = "" if pd.isna(h2) else str(h2)
            merged_headers.append(f"{h1} {h2}".strip())

        data_df = raw_df.iloc[header_row + 2:].copy()
        data_df.columns = merged_headers

        # identify required columns
        item_col = next(c for c in data_df.columns if "finished good" in c.lower())
        closing_col = next(c for c in data_df.columns if "closing stock" in c.lower())

        data_df = data_df[[item_col, closing_col]].dropna(how="all")

        data_df["key"] = data_df[item_col].apply(normalize)

        return dict(zip(data_df["key"], data_df[closing_col]))

    raise Exception("Finished Goods sheet not found")
