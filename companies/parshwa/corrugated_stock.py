import pandas as pd
import re


def normalize(text):
    if pd.isna(text):
        return ""
    text = str(text).lower()
    text = re.sub(r'[^\w\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text


def get_corrugated_box_stock(stock_file):
    xls = pd.ExcelFile(stock_file)

    # 🔍 Find corrugated sheet
    corrugated_sheet = None
    for sheet in xls.sheet_names:
        if "corrugated" in sheet.lower():
            corrugated_sheet = sheet
            break

    if corrugated_sheet is None:
        raise Exception("No sheet containing 'corrugated' found")

    # 🔍 Read raw (no headers)
    raw_df = pd.read_excel(stock_file, sheet_name=corrugated_sheet, header=None)

    header_row = None
    for i in range(0, 10):  # scan first 10 rows
        row_values = raw_df.iloc[i].astype(str).str.lower()
        if row_values.str.contains("item").any() and row_values.str.contains("name").any():
            header_row = i
            break

    if header_row is None:
        raise Exception("Header row with ITEM NAME not found")

    # ✅ Re-read with correct header row
    df = pd.read_excel(
        stock_file,
        sheet_name=corrugated_sheet,
        header=header_row
    )

    # 🔍 Detect required columns
    item_col = None
    physical_col = None

    for col in df.columns:
        col_l = str(col).lower()
        if "item" in col_l and "name" in col_l:
            item_col = col
        if "physical" in col_l and "stock" in col_l:
            physical_col = col

    if item_col is None:
        raise Exception("Item Name column not found after header detection")

    if physical_col is None:
        raise Exception("Physical Stock column not found")

    # Normalize + aggregate
    df["_key"] = df[item_col].apply(normalize)

    corrugated_data = (
        df.groupby("_key")[physical_col]
        .sum()
        .to_dict()
    )

    return corrugated_data
