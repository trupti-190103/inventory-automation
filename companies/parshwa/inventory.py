import pandas as pd
import re
import tempfile
import os
from openpyxl import load_workbook
from rapidfuzz import process, fuzz
from .polybag_stock import get_polybag_closing
from .corrugated_stock import get_corrugated_box_stock
from .rawmaterial_pp_hdpe_stock import get_pp_hdpe_stock
from .masterbatch_grinding_stock import get_masterbatch_grinding_stock


# ---------------- NORMALIZATION ----------------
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

    text = re.sub(r"[^\w\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


# ---------------- SAFE MATCHING ----------------
def find_best_match(inv_key, data_dict):
    if not inv_key or not data_dict:
        return ""

    result = process.extractOne(
        inv_key,
        list(data_dict.keys()),
        scorer=fuzz.token_sort_ratio
    )

    if result is None:
        return ""

    best_match, score, _ = result

    if score >= 70:
        return data_dict.get(best_match, "")

    return ""



# ---------------- INVENTORY UPDATE ----------------
def update_inventory(inventory_file, stock_file, fg_data):


    wb_original = load_workbook(inventory_file)
    ws_original = wb_original.active
    top_rows = []
    for row in ws_original.iter_rows(min_row=1, max_row=4):
        top_rows.append([cell.value for cell in row])


    df = pd.read_excel(inventory_file, header=4)

    if "Actual" not in df.columns:
        df["Actual"] = ""

    # 🔹 Load all stock sources
    polybag_data = get_polybag_closing(stock_file)
    corrugated_data = get_corrugated_box_stock(stock_file)
    pp_hdpe_data = get_pp_hdpe_stock(stock_file)
    mb_grinding_data = get_masterbatch_grinding_stock(stock_file)

    df["_key"] = df["ItemName"].apply(normalize)

    def fill_actual(row):
        key = row["_key"]
        location = str(row.get("Location", "")).lower()

        # Do not override existing value
        if row["Actual"] not in ("", None):
            return row["Actual"]

        if not key:
            return ""

        # 1️⃣ Finished Goods
        fg_val = find_best_match(key, fg_data)
        if fg_val != "":
            return fg_val

        # 2️⃣ Packing Material Store
        if "packing material store" in location:
            val = find_best_match(key, polybag_data)
            if val != "":
                return val

            val = find_best_match(key, corrugated_data)
            if val != "":
                return val

        # 3️⃣ Raw Material Store (PP / HDPE)
        if "raw material store" in location:
            val = find_best_match(key, pp_hdpe_data)
            if val != "":
                return val
            

            # Masterbatch & Grinding  
            val = find_best_match(key, mb_grinding_data)
            if val != "":
                return val

        return ""

    df["Actual"] = df.apply(fill_actual, axis=1)
    df.drop(columns=["_key"], inplace=True)

    # ---------------- EXCEL OPERATIONS (UNCHANGED) ----------------
    temp_dir = tempfile.gettempdir()
    temp_path = os.path.join(temp_dir, "_temp_inventory.xlsx")
    df.to_excel(temp_path, index=False)

    wb = load_workbook(temp_path)
    ws = wb.active
    ws.insert_rows(1, amount=4)

    for r_idx, row_data in enumerate(top_rows, start=1):
        for c_idx, value in enumerate(row_data, start=1):
            ws.cell(row=r_idx, column=c_idx).value = value

    HEADER_ROW = 5
    DATA_START_ROW = HEADER_ROW + 1   # starts from row 6

    headers = [cell.value for cell in ws[HEADER_ROW]]
    headers = [
    str(h).strip() if h is not None else ""
    for h in headers
]



    itemname_col = headers.index("ItemName") + 1
    itemcode_col = headers.index("ItemCode") + 1
    actual_col = headers.index("Actual") + 1
    last_row = ws.max_row

    # ItemType
    ws.insert_cols(itemname_col + 1)
    ws.cell(row=HEADER_ROW, column=itemname_col + 1).value = "ItemType"

    for row in range(DATA_START_ROW, last_row + 1):
        ws.cell(row=row, column=itemname_col + 1).value = (
            f'=IF({ws.cell(row=HEADER_ROW, column=itemcode_col+1).column_letter}{row}="",'
            f'{ws.cell(row=HEADER_ROW, column=itemname_col).column_letter}{row},'
            f'{ws.cell(row=HEADER_ROW, column=itemname_col+1).column_letter}{row-1})'
        )

    itemcode_col += 1
    actual_col += 1

    # SumIF
    ws.insert_cols(actual_col)
    ws.cell(row=HEADER_ROW, column=actual_col).value = "SumIF"

    headers_after = [cell.value for cell in ws[HEADER_ROW]]
    headers_after = [
        str(h).strip() if h is not None else ""
        for h in headers_after
        
        
        ]
    itemname_letter = ws.cell(
        row=1,
        column=headers_after.index("ItemName") + 1
    ).column_letter

    closing_stock_col = next(
        idx for idx, h in enumerate(headers_after, start=1)
        if h and "closing" in str(h).lower()
    )

    closing_letter = ws.cell(row=HEADER_ROW, column=closing_stock_col).column_letter

    for row in range(DATA_START_ROW, last_row + 1):

        ws.cell(row=row, column=actual_col).value = (
            f'=SUMIF(${itemname_letter}${DATA_START_ROW}:${itemname_letter}${last_row},'
            f'{itemname_letter}{row},'
            f'${closing_letter}${DATA_START_ROW}:${closing_letter}${last_row})'

        )

    # Diff
    ws.insert_cols(actual_col + 2)
    ws.cell(row=HEADER_ROW, column=actual_col + 2).value = "Diff"

    sumif_letter = ws.cell(row=HEADER_ROW, column=actual_col).column_letter
    actual_letter = ws.cell(row=HEADER_ROW, column=actual_col + 1).column_letter

    for row in range(DATA_START_ROW, last_row + 1):
        ws.cell(row=row, column=actual_col + 2).value = (
            f'={actual_letter}{row}-{sumif_letter}{row}'
        )


        # ---------- Remarks ----------
    ws.insert_cols(actual_col + 3)
    ws.cell(row=HEADER_ROW, column=actual_col + 3).value = "Remarks"

    diff_letter = ws.cell(row=HEADER_ROW, column=actual_col + 2).column_letter

    for row in range(DATA_START_ROW, last_row + 1):
        ws.cell(row=row, column=actual_col + 3).value = (
            f'=IF({actual_letter}{row}="", "", '
            f'IF({diff_letter}{row}>0, "san plus", '
            f'IF({diff_letter}{row}<0, "san minus", "")))'
        )


    # create temp file
    temp_dir = tempfile.gettempdir()
    final_path = os.path.join(temp_dir, "Inventory_with_Actual.xlsx")
    wb.save(final_path)
    return final_path







