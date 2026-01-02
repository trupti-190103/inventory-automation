import streamlit as st
import tempfile
import os

st.set_page_config(
    page_title="Inventory Automation",
    layout="centered"
)

st.title("📦 Inventory Automation System")

# ---------------- Company Selection ----------------
company = st.selectbox(
    "Select Company",
    [
        "Plastipack",
        "Parshwa",
        "Blowkings"
    ]
)

inventory_file = st.file_uploader(
    "Upload Inventory File",
    type=["xlsx"]
)

stock_file = st.file_uploader(
    "Upload Stock File",
    type=["xlsx"]
)

if st.button("Run Automation"):
    if not inventory_file or not stock_file:
        st.error("Please upload both files")
    else:
        with st.spinner("Processing..."):

            temp_dir = tempfile.gettempdir()

            inventory_path = os.path.join(temp_dir, inventory_file.name)
            stock_path = os.path.join(temp_dir, stock_file.name)

            with open(inventory_path, "wb") as f:
                f.write(inventory_file.getbuffer())

            with open(stock_path, "wb") as f:
                f.write(stock_file.getbuffer())

            # -------- ROUTE TO COMPANY LOGIC --------
            if company == "Plastipack":
                from companies.plastipack.inventory import update_inventory

                output_path = update_inventory(
                    inventory_path,
                    stock_path
                )

            elif company == "Parshwa":
                from companies.parshwa.inventory import update_inventory
                from companies.parshwa.finish_stock import get_finished_goods_closing

                # ✅ CREATE fg_data (THIS WAS MISSING)
                fg_data = get_finished_goods_closing(stock_path)

                output_path = update_inventory(
                    inventory_path,
                    stock_path,
                    fg_data
                )

            elif company == "Blowkings":
                from companies.blowkings.inventory import update_inventory

                output_path = update_inventory(
                    inventory_path,
                    stock_path
                )

            # -------- DOWNLOAD --------
            with open(output_path, "rb") as f:
                st.download_button(
                    label="⬇️ Download Output File",
                    data=f,
                    file_name=os.path.basename(output_path),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            st.success("Automation completed successfully ✅")
