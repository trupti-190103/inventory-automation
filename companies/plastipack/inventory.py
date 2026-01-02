import pandas as pd
import re
import tempfile
import os
from openpyxl import load_workbook
from rapidfuzz import process, fuzz

# 🔹 Plastipack stock sources
from .finish_stock import read_plastipack_fg_stock
from .rawmaterial_stock import get_rawmaterial_stock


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
def find_best_match(inv_key, data_dict, min_score=70):
    if not inv_key or not data_dict:
        return ""

    result = process.extractOne(
        inv_key,
        list(data_dict.keys()),
        scorer=fuzz.token_sort_ratio
    )

    if not result:
        return ""

    best_match, score, _ = result
    if score >= min_score:
        return data_dict.get(best_match, "")

    return ""


# ---------------- INVENTORY UPDATE ----------------
def update_inventory(inventory_file, stock_file):

    # ---------- Preserve top 4 rows ----------
    wb_original = load_workbook(inventory_file)
    ws_original = wb_original.active
    top_rows = [
        [cell.value for cell in row]
        for row in ws_original.iter_rows(min_row=1, max_row=4)
    ]

    # ---------- Read inventory ----------
    df = pd.read_excel(inventory_file, header=4)

    if "Actual" not in df.columns:
        df["Actual"] = ""

    # ---------- Load Plastipack stock ----------
    fg_data = read_plastipack_fg_stock(stock_file)
    rm_data = get_rawmaterial_stock(stock_file)

    df["_key"] = df["ItemName"].apply(normalize)

    def fill_actual(row):
        if row["Actual"] not in ("", None):
            return row["Actual"]

        key = row["_key"]

        location = str(row.get("Location", "")).lower()
        if not key:
            return ""

        # 1️⃣ Finished Goods
        val = find_best_match(key, fg_data, min_score=80)
        if val != "":
            return val

        # 2️⃣ Raw Material
        if "raw material" in location:
            val = find_best_match(key, rm_data, min_score=65)
        if val != "":
            return val
        
        # 3️⃣ Packing Material Store (future-safe)
        if "packing material" in location:
            val = find_best_match(key, rm_data, min_score=65)
        if val != "":
            return val

        return ""

    df["Actual"] = df.apply(fill_actual, axis=1)
    df.drop(columns=["_key"], inplace=True)

    # ---------- Write temp Excel (IMPORTANT) ----------
    temp_dir = tempfile.gettempdir()
    temp_path = os.path.join(temp_dir, "_temp_inventory.xlsx")
    df.to_excel(temp_path, index=False)

    wb = load_workbook(temp_path)
    ws = wb.active

    ws.insert_rows(1, amount=4)
    for r, row_data in enumerate(top_rows, start=1):
        for c, value in enumerate(row_data, start=1):
            ws.cell(row=r, column=c).value = value

    HEADER_ROW = 5
    DATA_START_ROW = 6
    last_row = ws.max_row

    headers = [
        str(cell.value).strip() if cell.value else ""
        for cell in ws[HEADER_ROW]
    ]

    itemname_col = headers.index("ItemName") + 1
    itemcode_col = headers.index("ItemCode") + 1
    actual_col = headers.index("Actual") + 1

    # ---------- ItemType ----------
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

    # ---------- SumIF ----------
    ws.insert_cols(actual_col)
    ws.cell(row=HEADER_ROW, column=actual_col).value = "SumIF"

    headers_after = [
        str(cell.value).strip() if cell.value else ""
        for cell in ws[HEADER_ROW]
    ]

    itemname_letter = ws.cell(
        row=HEADER_ROW,
        column=headers_after.index("ItemName") + 1
    ).column_letter

    closing_col = next(
        idx for idx, h in enumerate(headers_after, start=1)
        if h and ("closing" in h.lower() or "physical" in h.lower())
    )

    closing_letter = ws.cell(row=HEADER_ROW, column=closing_col).column_letter

    for row in range(DATA_START_ROW, last_row + 1):
        ws.cell(row=row, column=actual_col).value = (
            f'=SUMIF(${itemname_letter}${DATA_START_ROW}:${itemname_letter}${last_row},'
            f'{itemname_letter}{row},'
            f'${closing_letter}${DATA_START_ROW}:${closing_letter}${last_row})'
        )

    # ---------- Diff ----------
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

    # ---------- FINAL SAVE (CRITICAL) ----------
    final_path = os.path.join(temp_dir, "Plastipack_Inventory_with_Actual.xlsx")
    wb.save(final_path)

    return final_path
