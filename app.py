from flask import (
    Flask, render_template, request,
    send_file, redirect, url_for,
    flash, after_this_request
)
import os

from companies.parshwa.inventory import update_inventory as parshwa_inventory
from companies.parshwa.finish_stock import get_finished_goods_closing

from companies.blowkings.inventory import update_inventory as blowkings_inventory
from companies.plastipack.inventory import update_inventory as plastipack_inventory

app = Flask(__name__)
app.secret_key = "inventory-secret-key"

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        company = request.form.get("company")

        stock_file = request.files.get("stock_file")
        inventory_file = request.files.get("inventory_file")

        if not stock_file or not inventory_file:
            flash("Please upload both files")
            return redirect(url_for("index"))

        stock_path = os.path.join(UPLOAD_FOLDER, stock_file.filename)
        inventory_path = os.path.join(UPLOAD_FOLDER, inventory_file.filename)

        stock_file.save(stock_path)
        inventory_file.save(inventory_path)

        try:
            if company == "parshwa":
                fg_data = get_finished_goods_closing(stock_path)
                output_path = parshwa_inventory(
                    inventory_path,
                    stock_path,
                    fg_data
                )
                download_name = "Parshwa_Inventory_Output.xlsx"

            elif company == "blowkings":
                output_path = blowkings_inventory(
                    inventory_path,
                    stock_path
                )
                download_name = "Blowkings_Inventory_Output.xlsx"

            elif company == "plastipack":
                output_path = plastipack_inventory(
                    inventory_path,
                    stock_path
                )
                download_name = "Plastipack_Inventory_Output.xlsx"

            else:
                flash("Company not supported yet")
                return redirect(url_for("index"))

            @after_this_request
            def cleanup(response):
                for path in (stock_path, inventory_path, output_path):
                    try:
                        if os.path.exists(path):
                            os.remove(path)
                    except Exception:
                        pass
                return response

            return send_file(
                output_path,
                as_attachment=True,
                download_name=download_name
            )

        except Exception as e:
            flash(str(e))
            return redirect(url_for("index"))

    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True)


