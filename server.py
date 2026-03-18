import os
import requests
from flask import Flask, request, send_file
from flask_cors import CORS
from datetime import datetime
import openpyxl

app = Flask(__name__)
CORS(app)

API_URL = "https://presence.birdeye.com/listing/support/apple/businessDetails"

headers = {
    "accept": "*/*",
    "Content-Type": "application/json"
}

# Mapping API mismatch keys → Apple dropdown values
problem_map = {
    "FULL_ADDRESS": "Address",
    "ADDRESS": "Address",

    "BUSINESS_HOURS": "Hours",
    "HOURS": "Hours",

    "PRIMARY_CATEGORY": "Category",
    "CATEGORY": "Category",

    "BUSINESS_NAME": "Business Name",
    "NAME": "Business Name",

    "PHONE": "Phone Number",

    "WEBSITE": "Website",
    "WEBSITE_LINK": "Website",

    "POSTAL_CODE": "Postal Code",
    "CITY": "City",
    "STATE": "State"
}

# Safe template path
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
template_path = os.path.join(BASE_DIR, "Location_issue_template.xlsx")


@app.route("/")
def home():
    return open("index.html").read()


@app.route("/generate", methods=["POST"])
def generate():

    data = request.get_json()

    short_ids = data["shortids"]
    short_ids = [int(x.strip()) for x in short_ids.split(",")]

    # Create unique filename
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = f"Apple_Issue_Output_{timestamp}.xlsx"
    output_path = os.path.join(BASE_DIR, output_file)

    # Load template
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    row = ws.max_row + 1

    # API call with timeout
    response = requests.post(
        API_URL,
        headers=headers,
        json=short_ids,
        timeout=60
    )

    api_data = response.json()
    details = api_data.get("appleBusinessMismatchDetails", {})

    for sid in short_ids:

        sid = str(sid)

        if sid not in details:
            continue

        record = details[sid]

        company_id = record.get("appleCompanyId")
        apple_location_id = record.get("appleLocationId")
        partner_location_id = record.get("partnerLocationId")
        brand_id = record.get("appleBusinessId")

        mismatches = record.get("verifierMismatchDetails", {})

        for key, value in mismatches.items():

            incorrect = value.get("actualValue")
            correct = value.get("expectedValue")

            normalized_key = key.upper()

            problem = problem_map.get(normalized_key)

            if not problem:
                continue

            ws.cell(row=row, column=1).value = str(company_id)
            ws.cell(row=row, column=2).value = str(brand_id)
            ws.cell(row=row, column=3).value = str(partner_location_id)
            ws.cell(row=row, column=4).value = str(apple_location_id)
            ws.cell(row=row, column=5).value = problem
            ws.cell(row=row, column=6).value = incorrect
            ws.cell(row=row, column=7).value = correct

            row += 1

    wb.save(output_path)

    return send_file(
        output_path,
        as_attachment=True,
        download_name=output_file,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


if __name__ == "__main__":
    app.run()
