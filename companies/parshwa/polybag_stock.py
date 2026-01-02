import pandas as pd
import re

# ---------- NORMALIZATION (SAME AS OTHERS) ----------
def normalize(text):
    if pd.isna(text):
        return ""
    text = str(text).lower()

    replacements = {
        "galvanise": "galvanize",
        "colour": "color",
        "fibre": "fiber",
        "aluminium": "aluminum"
    }
    for k, v in replacements.items():
        text = text.replace(k, v)

    text = re.sub(r'[^\w\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text


# ---------- POLYBAG CLOSING STOCK ----------
def get_polybag_closing(stock_file):
    xls = pd.ExcelFile(stock_file)

    # 🔑 Identify sheet using keyword "polybag"
    polybag_sheet = None
    for sheet in xls.sheet_names:
        if "polybag" in sheet.lower():
            polybag_sheet = sheet
            break

    if not polybag_sheet:
        raise Exception("Polybag sheet not found")

    df = pd.read_excel(stock_file, sheet_name=polybag_sheet, header=None)

    # Find header row containing "ITEM NAME"
    header_row = None
    for i in range(0, 20):
        row_text = " ".join(df.iloc[i].astype(str).str.lower())
        if "item name" in row_text:
            header_row = i
            break

    if header_row is None:
        raise Exception("Polybag header row not found")

    # Read actual table
    data_df = pd.read_excel(
        stock_file,
        sheet_name=polybag_sheet,
        header=header_row
    )

    # Identify columns
    item_col = next(c for c in data_df.columns if "item" in c.lower())
    closing_col = next(c for c in data_df.columns if "closing" in c.lower())

    data_df = data_df[[item_col, closing_col]]

    # Remove TOTAL & empty rows
    data_df = data_df[
        data_df[item_col].notna() &
        (~data_df[item_col].astype(str).str.upper().str.contains("TOTAL"))
    ]

    data_df["key"] = data_df[item_col].apply(normalize)

    return dict(zip(data_df["key"], data_df[closing_col]))
