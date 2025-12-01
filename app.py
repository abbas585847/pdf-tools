from flask import Flask, render_template, request, send_file
from pdf2docx import Converter
import pdfplumber
import pandas as pd
import os
import fitz  # PyMuPDF
from pptx import Presentation
from pptx.util import Inches, Pt
from PIL import Image
import io

app = Flask(__name__)

# ---------------- PDF → WORD ----------------
@app.route("/pdf-to-word", methods=["POST"])
def pdf_to_word():
    pdf = request.files.get("pdf")
    if not pdf:
        return "No file uploaded", 400

    input_path = "input.pdf"
    output_path = "output.docx"
    pdf.save(input_path)

    try:
        cv = Converter(input_path)
        cv.convert(output_path)
        cv.close()
    except Exception as e:
        return f"Error during PDF → Word conversion: {e}", 500

    return send_file(output_path, as_attachment=True)


# ---------------- PDF → EXCEL ----------------
@app.route("/pdf-to-excel", methods=["POST"])
def pdf_to_excel():
    pdf = request.files.get("pdf")
    if not pdf:
        return "No file uploaded", 400

    input_path = "input.pdf"
    output_path = "output.xlsx"
    pdf.save(input_path)

    try:
        with pdfplumber.open(input_path) as pdf_file:
            tables = []
            for page in pdf_file.pages:
                tables.extend(page.extract_tables())
        if not tables:
            print("⚠️ No tables found in PDF!")

        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for i, table in enumerate(tables):
                if table:
                    df = pd.DataFrame(table[1:], columns=table[0])
                    df.to_excel(writer, sheet_name=f'Table_{i+1}', index=False)
    except Exception as e:
        return f"Error during PDF → Excel conversion: {e}", 500

    return send_file(output_path, as_attachment=True)


# ---------------- PDF → PPTX ----------------
@app.route("/pdf-to-pptx", methods=["POST"])
def pdf_to_pptx_route():
    pdf = request.files.get("pdf")
    if not pdf:
        return "No file uploaded", 400

    input_path = "input.pdf"
    output_path = "output.pptx"
    pdf.save(input_path)

    try:
        doc = fitz.open(input_path)
        prs = Presentation()
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(7.5)
        blank = prs.slide_layouts[6]  # empty slide

        for page in doc:
            slide = prs.slides.add_slide(blank)
            pw, ph = page.rect.width, page.rect.height
            blocks = page.get_text("dict")["blocks"]

            for block in blocks:
                # TEXT BLOCK
                if "lines" in block:
                    x0, y0, x1, y1 = block["bbox"]
                    textbox = slide.shapes.add_textbox(
                        Inches(x0 / pw * 10),
                        Inches(y0 / ph * 7.5),
                        Inches((x1 - x0) / pw * 10),
                        Inches((y1 - y0) / ph * 7.5),
                    )
                    tf = textbox.text_frame
                    tf.word_wrap = True
                    p = tf.add_paragraph()
                    text = ""
                    for line in block["lines"]:
                        for span in line["spans"]:
                            text += span["text"] + " "
                    p.text = text.strip()
                    p.font.size = Pt(12)

                # IMAGE BLOCK
                if "image" in block:
                    x0, y0, x1, y1 = block["bbox"]
                    img = block["image"]
                    image_bytes = io.BytesIO(img)
                    pil_img = Image.open(image_bytes)
                    temp_img_path = "temp_img.png"
                    pil_img.save(temp_img_path)
                    slide.shapes.add_picture(
                        temp_img_path,
                        Inches(x0 / pw * 10),
                        Inches(y0 / ph * 7.5),
                        Inches((x1 - x0) / pw * 10),
                        Inches((y1 - y0) / ph * 7.5),
                    )

        prs.save(output_path)

    except Exception as e:
        return f"Error during PDF → PPTX conversion: {e}", 500

    return send_file(output_path, as_attachment=True)


# ---------------- HOME PAGE ----------------
@app.route("/")
def index():
    return render_template("index.html")


# ---------------- RUN APP ----------------
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
