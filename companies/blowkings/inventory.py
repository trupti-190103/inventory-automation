import pandas as pd
import tempfile
import os
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def get_col_map(ws, header_row):
    headers = [str(c.value).strip() if c.value else "" for c in ws[header_row]]
    return {h: i + 1 for i, h in enumerate(headers)}


def update_inventory(inventory_file, stock_file):

    # ---------------- READ STOCK ----------------
    stock_df = pd.read_excel(stock_file, header=4)

    stock_df["ItemCode"] = stock_df["ItemCode"].astype(str).str.strip()
    stock_map = (
        stock_df
        .dropna(subset=["ItemCode"])
        .groupby("ItemCode", as_index=True)["Physical Balance"]
        .sum(min_count=1)   # keeps NaN only if all rows are NaN
        .to_dict()
    )

    # ---------------- READ INVENTORY ----------------
    wb_original = load_workbook(inventory_file)
    ws_original = wb_original.active

    top_rows = [[c.value for c in row] for row in ws_original.iter_rows(min_row=1, max_row=4)]

    df = pd.read_excel(inventory_file, header=4)

    temp_path = os.path.join(tempfile.gettempdir(), "_blowkings_temp.xlsx")
    df.to_excel(temp_path, index=False)

    wb = load_workbook(temp_path)
    ws = wb.active

    ws.insert_rows(1, amount=4)
    for r, row in enumerate(top_rows, start=1):
        for c, val in enumerate(row, start=1):
            ws.cell(row=r, column=c).value = val

    HEADER_ROW = 5
    DATA_START_ROW = 6
    last_row = ws.max_row

    # ================= ITEM TYPE =================
    col = get_col_map(ws, HEADER_ROW)

    ws.insert_cols(col["ItemName"] + 1)
    ws.cell(row=HEADER_ROW, column=col["ItemName"] + 1).value = "ItemType"

    col = get_col_map(ws, HEADER_ROW)

    for r in range(DATA_START_ROW, last_row + 1):
        ws.cell(row=r, column=col["ItemType"]).value = (
            f'=IF({get_column_letter(col["ItemCode"])}{r}="",'
            f'{get_column_letter(col["ItemName"])}{r},'
            f'{get_column_letter(col["ItemType"])}{r-1})'
        )

    # ================= SUMIF =================
    ws.insert_cols(col["Description1"] + 1)
    ws.cell(row=HEADER_ROW, column=col["Description1"] + 1).value = "SumIF"

    col = get_col_map(ws, HEADER_ROW)

    for r in range(DATA_START_ROW, last_row + 1):
        ws.cell(row=r, column=col["SumIF"]).value = (
            f'=SUMIF(${get_column_letter(col["ItemName"])}${DATA_START_ROW}:'
            f'${get_column_letter(col["ItemName"])}${last_row},'
            f'{get_column_letter(col["ItemName"])}{r},'
            f'${get_column_letter(col["ClosingStock"])}${DATA_START_ROW}:'
            f'${get_column_letter(col["ClosingStock"])}${last_row})'
        )

    # ================= PHYSICAL (FIXED) =================
    ws.insert_cols(col["SumIF"] + 1)
    ws.cell(row=HEADER_ROW, column=col["SumIF"] + 1).value = "Physical"

    col = get_col_map(ws, HEADER_ROW)

    filled_codes = set()   # <-- KEY LINE

    for r in range(DATA_START_ROW, last_row + 1):
        code = ws.cell(row=r, column=col["ItemCode"]).value
        code = str(code).strip() if code else ""

        if not code:
            ws.cell(row=r, column=col["Physical"]).value = ""
            continue

        if code in filled_codes:
            ws.cell(row=r, column=col["Physical"]).value = ""
        else:
            ws.cell(row=r, column=col["Physical"]).value = stock_map.get(code, "")
            filled_codes.add(code)

    # ================= DIFF =================
    ws.insert_cols(col["Physical"] + 1)
    ws.cell(row=HEADER_ROW, column=col["Physical"] + 1).value = "Diff"

    col = get_col_map(ws, HEADER_ROW)

    for r in range(DATA_START_ROW, last_row + 1):
        ws.cell(row=r, column=col["Diff"]).value = (
            f'={get_column_letter(col["Physical"])}{r}-'
            f'{get_column_letter(col["SumIF"])}{r}'
        )

    # ================= REMARKS =================
    ws.insert_cols(col["Diff"] + 1)
    ws.cell(row=HEADER_ROW, column=col["Diff"] + 1).value = "Remarks"

    col = get_col_map(ws, HEADER_ROW)

    for r in range(DATA_START_ROW, last_row + 1):
        ws.cell(row=r, column=col["Remarks"]).value = (
            f'=IF({get_column_letter(col["Physical"])}{r}="", "", '
            f'IF({get_column_letter(col["Diff"])}{r}>0,"san plus",'
            f'IF({get_column_letter(col["Diff"])}{r}<0,"san minus","")))'
        )

    # ---------------- SAVE ----------------
    final_path = os.path.join(tempfile.gettempdir(), "Blowkings_Inventory_Output.xlsx")
    wb.save(final_path)

    return final_path
