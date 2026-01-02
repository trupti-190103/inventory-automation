import pandas as pd
import re


def normalize(text):
    if pd.isna(text):
        return ""
    text = str(text).lower()
    text = re.sub(r"[^\w\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def get_pp_hdpe_stock(stock_file):
    xls = pd.ExcelFile(stock_file)

    # 🔍 Find PP & HDPE sheet
    target_sheet = None
    for sheet in xls.sheet_names:
        name = sheet.lower()
        if "pp" in name and "hdpe" in name:
            target_sheet = sheet
            break

    if target_sheet is None:
        raise Exception("PP & HDPE sheet not found")

    df = pd.read_excel(
        stock_file,
        sheet_name=target_sheet,
        header=6
    )

    df.columns = [str(c).strip().lower() for c in df.columns]

    if "item name" not in df.columns:
        raise Exception("ITEM NAME column not found in PP/HDPE sheet")

    if "physical" not in df.columns:
        raise Exception("PHYSICAL column not found in PP/HDPE sheet")

    item_col = "item name"
    physical_col = "physical"

    df = df[[item_col, physical_col]].dropna()

    # ❌ SKIP UNWANTED STOCK ITEMS (SAFE FILTER)
    skip_items = {
        "grinding material hdpe wip", 
        "grinding material pp wip",
        "grinding material pp inj moulding"

    }

    df = df[
        ~df[item_col].str.lower().str.replace(r"[^\w\s]", " ", regex=True)
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
        .isin(skip_items)
    ]

    # Normalize
    df["_key"] = df[item_col].apply(normalize)

    stock_data = (
        df.groupby("_key")[physical_col]
        .sum()
        .to_dict()
    )

    return stock_data


