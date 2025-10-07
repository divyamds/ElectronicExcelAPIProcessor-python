from flask import Flask, request, send_file
import pandas as pd
import requests
import os
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from flask_cors import CORS
from werkzeug.utils import secure_filename

app = Flask(__name__)
CORS(app)

UPLOAD_FOLDER = "uploads"
PROCESSED_FOLDER = "processed"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(PROCESSED_FOLDER, exist_ok=True)

@app.route("/process", methods=["POST"])
def process_excel():
    file = request.files["excelFile"]
    api_url = request.form["apiUrl"]

    if not file.filename.endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
        return "Invalid file format", 400

    filename = secure_filename(file.filename)
    filepath = os.path.join(UPLOAD_FOLDER, filename)
    file.save(filepath)

    df = pd.read_excel(filepath)

    if "PartNumber" not in df.columns:
        return "Missing 'PartNumber' column", 400

    # Add missing columns
    for col in ["Manufacturer", "Description", "Lifecycle", "Price", "Stock", "RepresentativeParts"]:
        if col not in df.columns:
            df[col] = ""

    for idx, row in df.iterrows():
        part = row["PartNumber"]
        try:
            url = f"{api_url.rstrip('/')}/{part}"
            response = requests.get(url, timeout=10)

            if response.status_code == 200:
                try:
                    # Check if response is JSON
                    if "application/json" in response.headers.get("Content-Type", ""):
                        data = response.json()
                    else:
                        raise ValueError("Response is not JSON")

                    # Find matching result
                    result = next(
                        (r for r in data.get("results", []) if r.get("partNumber") == part),
                        None
                    )

                    if result:
                        df.at[idx, "Manufacturer"] = result.get("manufacturer", "")
                        df.at[idx, "Description"] = result.get("description", "")
                        df.at[idx, "Lifecycle"] = result.get("lifecycle", "")
                        df.at[idx, "Price"] = result.get("price", {}).get("USD", "")
                        df.at[idx, "Stock"] = result.get("stock", "")
                        reps = result.get("representativeParts", [])
                        df.at[idx, "RepresentativeParts"] = ", ".join(
                            [r.get("partNumber", "") for r in reps if r.get("partNumber")]
                        )
                    else:
                        df.at[idx, "Description"] = "Part not found"

                except ValueError:
                    # Not JSON → show raw response (first 200 chars)
                    raw_text = response.text.strip().replace("\n", " ")[:200]
                    df.at[idx, "Description"] = f"Invalid JSON: {raw_text}"
                except Exception as e:
                    print(f"Error parsing {part}: {e}")
                    df.at[idx, "Description"] = f"Parse error: {str(e)}"
            else:
                print(f"API error {response.status_code} for {part}")
                df.at[idx, "Description"] = f"API error {response.status_code}"

        except Exception as e:
            print(f"Request failed for {part}: {e}")
            df.at[idx, "Description"] = "Request failed"

    processed_path = os.path.join(PROCESSED_FOLDER, "processed_" + filename)
    df.to_excel(processed_path, index=False)

    # Apply formatting
    wb = load_workbook(processed_path)
    ws = wb.active

    header_fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
    pink_fill = PatternFill(start_color="FFC0CB", end_color="FFC0CB", fill_type="solid")
    bold_font = Font(bold=True)
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )

    # Style headers
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = bold_font
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Highlight error cells in pink
    error_markers = ["Part not found", "API error", "Request failed", "Invalid JSON", "Parse error"]
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if any(marker in str(cell.value) for marker in error_markers):
                cell.fill = pink_fill

    # ✅ Auto-fit column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = max_length + 3
        ws.column_dimensions[column_letter].width = adjusted_width

    wb.save(processed_path)

    return send_file(processed_path, as_attachment=True)

if __name__ == "__main__":
    app.run(debug=True)
