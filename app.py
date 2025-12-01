from flask import Flask, render_template, request, send_file
from pdf2docx import Converter
import pdfplumber
import pandas as pd
import tempfile
import os

app = Flask(__name__)

# ---------------- PDF TO WORD ROUTE ----------------
@app.route("/pdf-to-word", methods=["POST"])
def pdf_to_word():
    pdf = request.files["pdf"]

    input_path = "input.pdf"
    output_path = "output.docx"

    pdf.save(input_path)

    cv = Converter(input_path)
    cv.convert(output_path)
    cv.close()

    return send_file(output_path, as_attachment=True)


# ---------------- PDF TO EXCEL ROUTE ----------------
@app.route("/pdf-to-excel", methods=["POST"])
def pdf_to_excel():
    pdf = request.files["pdf"]

    input_path = "input.pdf"
    output_path = "output.xlsx"

    pdf.save(input_path)

    with pdfplumber.open(input_path) as pdf_file:
        tables = []
        for page in pdf_file.pages:
            tables.extend(page.extract_tables())

    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        for i, table in enumerate(tables):
            if table:
                df = pd.DataFrame(table[1:], columns=table[0])
                df.to_excel(writer, sheet_name=f'Table_{i+1}', index=False)

    return send_file(output_path, as_attachment=True)


# ---------------- HOME ROUTE ----------------
@app.route("/")
def index():
    return render_template("index.html")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
