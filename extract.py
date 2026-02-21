from flask import Flask, render_template, request, send_file, flash
import os
import pdfplumber
import re
import pandas as pd
from io import BytesIO
from dotenv import load_dotenv

dotenv_path = os.path.join(os.path.dirname(__file__), '.env')
load_dotenv(dotenv_path)

app = Flask(__name__)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload():

    uploaded_files = request.files.getlist("pdfs")
    rows = []
    duplicate_found = False
    seen_po_numbers = set()

    for file in uploaded_files:
        if file.filename.endswith(".pdf"):
            with pdfplumber.open(file) as pdf:
                text = "\n".join([page.extract_text() or "" for page in pdf.pages])
                result = extract_po_fields_from_text(text)

                if result["PO Number"] in seen_po_numbers:
                    flash(f"⚠️ Duplicate PO Detected: {result['PO Number']}", "warning")
                    duplicate_found = True
                    continue
                else:
                    seen_po_numbers.add(result["PO Number"])

                rows.append({
                    "PO Number": result["PO Number"],
                    "PO Date": result["PO Date"],
                    "Grand Total (AED)": result["Grand Total (AED)"],
                    "Project": result["Project"],
                    "Quotation No": result["Quotation No"] if result["Quotation No"] else "AMC",
                    "Company Name": result["Company Name"],
                    "Project Name": result["Project Name"]
                })

    if not rows and duplicate_found:
        return render_template("index.html")

    df = pd.DataFrame(rows)
    output = BytesIO()

    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name="Purchase Orders")

    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="purchase_orders.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

def extract_po_fields_from_text(text):
    po_number = ""
    po_date = ""
    grand_total = ""
    project = ""
    quotation_no = ""
    company_name = ""
    project_name = ""

    lines = text.splitlines()
    lines = [line.strip() for line in lines if line.strip()]

    for line in lines:
        match = re.search(r"PO\s*(Number|No)[\s:]*\s*(PUR-ORD-\d{4}-\d+)", line, re.IGNORECASE)
        if match:
            po_number = match.group(2)
            break

    for line in lines:
        match = re.search(r"PO\s*Date\s*[:\-]?\s*(\d{2,4}[-/]\d{2}[-/]\d{2,4})", line, re.IGNORECASE)
        if match:
            po_date = match.group(1)
            break

    for line in lines:
        match = re.search(r"Grand\s+Total\s+\(AED\)\s+([\d,]+\.\d{2})", line)
        if match:
            grand_total = float(match.group(1).replace(",", ""))
            break
        match_alt = re.search(r"Total\s*(AED)?\s*[:\-]?\s*([\d,]+\.\d{2})", line)
        if match_alt:
            grand_total = float(match_alt.group(2).replace(",", ""))
            break

    for line in lines:
        match = re.search(r"Project\s*[:\-]?\s*(PROJ-\d{4})\s+([A-Za-z0-9 ]+)", line, re.IGNORECASE)
        if match:
            project = match.group(1).strip()
            project_name = match.group(2).strip().split("/")[0].strip()
            break

    for line in lines:
        match = re.search(r"Quotation\s*No\.?\s*[:\-]?\s*([A-Za-z0-9-]+)", line, re.IGNORECASE)
        if match:
            quotation_no = match.group(1)
            break

    for line in lines:
        match = re.search(r"(?i)^([A-Z][A-Z ]+)(\s+LLC|L\.L\.C\.|LIMITED)?$", line)
        if match:
            company_name = match.group(1).strip()
            break

    return {
        "PO Number": po_number,
        "PO Date": po_date,
        "Grand Total (AED)": grand_total,
        "Project": project,
        "Quotation No": quotation_no,
        "Company Name": company_name,
        "Project Name": project_name
    }


if __name__ == '__main__':
    app.run(debug=True)