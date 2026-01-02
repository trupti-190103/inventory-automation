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
def get_rawmaterial_stock(stock_file):
    xls = pd.ExcelFile(stock_file)

    # Find Raw Material sheet
    target_sheet = None
    for sheet in xls.sheet_names:
        if "raw material" in sheet.lower():
            target_sheet = sheet
            break

    if target_sheet is None:
        raise Exception("Raw Material sheet not found")

    HEADER_ROWS = [4]
    PHYSICAL_ROW = 102

     


    stock_data = {}

    # ---------- CLOSING STOCK SECTIONS ----------
    for header_row in HEADER_ROWS:
        df = pd.read_excel(
            stock_file,
            sheet_name=target_sheet,
            header=header_row - 1
        )

        df.columns = [str(c).strip().lower() for c in df.columns]

        if "item name" not in df.columns or "closing stock" not in df.columns:
            continue

        df = df[["item name", "closing stock"]].dropna()

        df["closing stock"] = pd.to_numeric(
            df["closing stock"], errors="coerce"
        )
        df = df.dropna(subset=["closing stock"])

        df["_key"] = df["item name"].apply(normalize)

        # skip TOTAL
        df = df[df["_key"] != "total"]

        stock_data.update(
            df.groupby("_key")["closing stock"].sum().to_dict()
        )

    # ---------- PHYSICAL STOCK (row 102) ----------
    df_phy = pd.read_excel(
        stock_file,
        sheet_name=target_sheet,
        header=PHYSICAL_ROW - 1
    )

    df_phy.columns = [str(c).strip().lower() for c in df_phy.columns]

    if "item name" in df_phy.columns and "physical stock" in df_phy.columns:
        df_phy = df_phy[["item name", "physical stock"]].dropna()

        df_phy["physical stock"] = pd.to_numeric(
            df_phy["physical stock"], errors="coerce"
        )
        df_phy = df_phy.dropna(subset=["physical stock"])

        df_phy["_key"] = df_phy["item name"].apply(normalize)
        df_phy = df_phy[df_phy["_key"] != "total"]

        stock_data.update(
            df_phy.groupby("_key")["physical stock"].sum().to_dict()
        )

    return stock_data
