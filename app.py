import os
import re
from flask import Flask, render_template, request, send_file
from werkzeug.utils import secure_filename
from PIL import Image
import pytesseract
import openpyxl
from pdf2image import convert_from_path

UPLOAD_FOLDER = "uploads"
ALLOWED_EXTENSIONS = {"png", "jpg", "jpeg", "pdf"}
OUTPUT_FILE = "output.xlsx"

app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS

def extract_fields(text):
    data = {
        "Make & Model": "",
        "IMEI": "",
        "Cell Number": "",
        "Dealsheet": "",
        "Date": "",
        "Cashier": ""
    }

    make_model = re.search(r"(Samsung|Apple|Huawei|Nokia|Xiaomi|Oppo|Vivo|Tecno)\s?[A-Za-z0-9\s\-]+", text, re.IGNORECASE)
    imei = re.search(r"IMEI[:\s]*([0-9]{14,17})", text)
    cell = re.search(r"(\+27|0)[0-9]{9}", text)
    dealsheet = re.search(r"Dealsheet[:\s]*([A-Za-z0-9\-]+)", text)
    date = re.search(r"(\d{2}[/\-]\d{2}[/\-]\d{4})", text)
    cashier = re.search(r"Cashier[:\s]*([A-Za-z\s]+)", text)

    if make_model:
        data["Make & Model"] = make_model.group(0).strip()
    if imei:
        data["IMEI"] = imei.group(1)
    if cell:
        data["Cell Number"] = cell.group(0)
    if dealsheet:
        data["Dealsheet"] = dealsheet.group(1)
    if date:
        data["Date"] = date.group(1)
    if cashier:
        data["Cashier"] = cashier.group(1).strip()

    return data

def save_to_excel(data, path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extracted Data"
    ws.append(list(data.keys()))
    ws.append(list(data.values()))
    wb.save(path)

@app.route("/", methods=["GET", "POST"])
def upload_file():
    if request.method == "POST":
        if "file" not in request.files:
            return "No file uploaded", 400
        file = request.files["file"]
        if file.filename == "" or not allowed_file(file.filename):
            return "Invalid file type", 400

        os.makedirs(UPLOAD_FOLDER, exist_ok=True)
        filepath = os.path.join(app.config["UPLOAD_FOLDER"], secure_filename(file.filename))
        file.save(filepath)

        if filepath.lower().endswith(".pdf"):
            pages = convert_from_path(filepath)
            img = pages[0]
        else:
            img = Image.open(filepath)

        text = pytesseract.image_to_string(img)
        data = extract_fields(text)

        excel_path = os.path.join(app.config["UPLOAD_FOLDER"], OUTPUT_FILE)
        save_to_excel(data, excel_path)

        return send_file(excel_path, as_attachment=True)

    return render_template("index.html")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=False, host="0.0.0.0", port=port)
