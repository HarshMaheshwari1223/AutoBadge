import os
import io
import random
import string
import pandas as pd
from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
from PIL import Image, ImageDraw, ImageFont
from email.message import EmailMessage
import smtplib
from werkzeug.utils import secure_filename
from pathlib import Path
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
from google.oauth2 import service_account

# Flask App Setup
app = Flask(__name__)
CORS(app)

# Folder Setup
UPLOAD_FOLDER = "uploads"
GENERATED_CERTIFICATES_FOLDER = "generated_certificates"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(GENERATED_CERTIFICATES_FOLDER, exist_ok=True)

# Globals
excel_path = ""
template_path = ""
font_path = "C:\\Users\\Harsh\\Downloads\\Caveat\\static\\Caveat-Bold.ttf"


# Email Setup
EMAIL_SENDER = ""
EMAIL_PASSWORD = ""
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587

# Google Drive Setup
SERVICE_ACCOUNT_FILE = "service_account.json"
SCOPES = [""]
credentials = service_account.Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=SCOPES)
drive_service = build("drive", "v3", credentials=credentials)
ROOT_FOLDER_ID = ""  

# ----------- ROUTES ------------ #

@app.route('/get-headers', methods=['POST'])
def get_headers():
    try:
        excel_file = request.files['excel']
        df = pd.read_excel(excel_file)

        headers = list(df.columns)
        lower_headers = [h.lower().strip() for h in headers]

        valid_email_fields = {"email", "email_address"}
        is_email_present = any(field in lower_headers for field in valid_email_fields)

        if not is_email_present:
            return jsonify({
                "headers": headers,
                "valid": False,
                "message": "Email field missing"
            }),200
        return jsonify({
            "headers": headers,
            "valid": is_email_present,
            "message": "Email field found" if is_email_present else "Email field missing"
        })
    except Exception as e:
        return jsonify({"error": str(e), "valid": False}), 500




@app.route("/connect-email", methods=["POST"])
def connect_email():
    global EMAIL_SENDER, EMAIL_PASSWORD
    data = request.json
    EMAIL_SENDER = data.get("email_sender")
    EMAIL_PASSWORD = data.get("email_password")

    if not EMAIL_SENDER or not EMAIL_PASSWORD:
        return jsonify({"error": "Email sender and password required"}), 400

    try:
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(EMAIL_SENDER, EMAIL_PASSWORD)
        return jsonify({"message": "Connected successfully"}), 200
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/upload", methods=["POST"])
def upload_files():
    global excel_path, template_path
    excel_file = request.files["excel"]
    template_file = request.files["template"]

    excel_path = os.path.join(UPLOAD_FOLDER, secure_filename(excel_file.filename))
    template_path = os.path.join(UPLOAD_FOLDER, secure_filename(template_file.filename))

    excel_file.save(excel_path)
    template_file.save(template_path)

    return jsonify({"message": "Files uploaded successfully"}), 200

@app.route("/process", methods=["POST"])
def process_certificates():
    global excel_path, template_path
    print("Process started")

    if not excel_path or not template_path:
        print("Error: Missing uploaded files")
        return jsonify({"error": "Files not uploaded"}), 400

    data = request.json
    field_positions = data.get("field_positions", {})
    folder_name = data.get("folder_name", "generated_certificates")
    custom_subject = data.get("email_subject", "")
    custom_message = data.get("email_message", "")

    print(f"Received field_positions: {field_positions}")

    try:
        downloads_folder = str(Path.home() / "Downloads")
        output_excel_path = os.path.join(downloads_folder, f"{folder_name}.xlsx")

        folder_id = get_or_create_drive_folder(folder_name, parent_folder_id=ROOT_FOLDER_ID)
        if not folder_id:
            print("Error: Google Drive folder creation failed")
            return jsonify({"error": "Google Drive folder creation failed"}), 500

        df = pd.read_excel(excel_path, dtype=str).fillna("")
        print(f"Read {len(df)} rows from Excel")

        # Detect email column
        email_column = None
        for col in df.columns:
            if col.strip().lower() in ["email", "email_address"]:
                email_column = col
                break

        if not email_column:
            print("Error: Email column not found")
            return jsonify({"error": "Email column not found"}), 400

        cert_width, cert_height = Image.open(template_path).size
        preview_width = 645
        preview_height = 420

        scaled_positions = {
            key: (
                int(pos["x"] * cert_width / preview_width),
                int(pos["y"] * cert_height / preview_height)
            ) for key, pos in field_positions.items()
        }

        failed_emails = []

        for index, row in df.iterrows():
            field_values = {field: str(row.get(field, "")).strip() for field in field_positions.keys()}
            field_values["Email"] = row.get(email_column, "").strip()
            print(f"\nProcessing row {index + 1}: {field_values}")

            if not field_values.get("Email") or not field_values.get("Name"):
                print("Skipping row: Missing Email or Name")
                continue

            serial_number = generate_random_serial()
            cert_path = generate_certificate(field_values, scaled_positions, serial_number)

            if cert_path and os.path.exists(cert_path):
                print(f"Generated certificate: {cert_path}")
                drive_link = upload_to_drive(cert_path, folder_id)
                print(f"Drive link: {drive_link}")

                if drive_link:
                    df.at[index, "Certificate Link"] = drive_link
                    success = send_email(field_values["Email"], drive_link, custom_subject, custom_message)
                    if success:
                        print(f"Email sent to {field_values['Email']}")
                    else:
                        print(f"Failed to send email to {field_values['Email']}")
                        failed_emails.append(field_values["Email"])
                else:
                    print("Upload to drive failed")
            else:
                print("Certificate generation failed")

        df.to_excel(output_excel_path, index=False)
        upload_to_drive(output_excel_path, folder_id)

        print("Process complete")
        return jsonify({"message": "Certificates processed", "failed_emails": failed_emails})

    except Exception as e:
        print(f"Unexpected error in process: {e}")
        return jsonify({"error": str(e)}), 500


@app.route('/preview-certificate', methods=['POST'])
def preview_certificate():
    try:
        data = request.json
        field_positions = data.get("field_positions", {})

        cert_width, cert_height = Image.open(template_path).size
        preview_width = 645
        preview_height = 420

        reference_height = 3508  # A4 height in pixels at 300 DPI (standard)
        base_font_size = 130
        base_serial_font_size = 50

        scaled_positions = {
            key: (
                int(pos["x"] * cert_width / preview_width),
                int(pos["y"] * cert_height / preview_height)
            ) for key, pos in field_positions.items()
        }
        scaled_font_size = int(cert_height * base_font_size / reference_height)

        image = Image.open(template_path).convert("RGB")
        draw = ImageDraw.Draw(image)
        font = ImageFont.truetype(font_path, scaled_font_size)

        for key, pos in scaled_positions.items():
            draw.text(pos, f"Sample {key}", fill="black", font=font)

        img_io = io.BytesIO()
        image.save(img_io, format="PNG")
        img_io.seek(0)
        return send_file(img_io, mimetype='image/png')
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ----------- UTILS ------------ #

def generate_certificate(fields, positions, serial_number):
    try:
        image = Image.open(template_path).convert("RGB")
        draw = ImageDraw.Draw(image)
        
        # Get actual size of the template
        cert_width, cert_height = image.size
        
        # Reference size (used when original font size was decided)
        reference_height = 3508  # A4 height in pixels at 300 DPI (standard)
        base_font_size = 130
        base_serial_font_size = 70

        # Scale fonts proportionally
        scaled_font_size = int(cert_height * base_font_size / reference_height)
        scaled_serial_font_size = int(cert_height * base_serial_font_size / reference_height)

        # Load fonts
        font = ImageFont.truetype(font_path, scaled_font_size)
        serial_font = ImageFont.truetype(font_path, scaled_serial_font_size)

        for field, value in fields.items():
            if field == "S. No.":
                continue  # Skip serial here
            pos = positions.get(field)
            if pos and value:
                draw.text(pos, value, fill="black", font=font)

        # Fixed serial position (or make dynamic as needed)
        serial_pos = (3180, 550)
        draw.text(serial_pos, serial_number, fill="black", font=serial_font)

        file_name = f"{fields.get('Name', 'User')}.pdf"
        path = os.path.join(GENERATED_CERTIFICATES_FOLDER, file_name)
        image.save(path, "PDF")
        return path

    except Exception as e:
        print(f"Error generating certificate: {e}")
        return None



def send_email(to, link, subject, message):
    try:
        msg = EmailMessage()
        msg["Subject"] = subject or "Your Certificate"
        msg["From"] = EMAIL_SENDER
        msg["To"] = to

        if message:
            if "{drive_link}" in message:
                body = message.format(drive_link=link)
            else:
                body = f"{message}\n\nCertificate: {link}"
        else:
            body = f"Here is your certificate: {link}"

        msg.set_content(body)

        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls()
            server.login(EMAIL_SENDER, EMAIL_PASSWORD)
            server.send_message(msg)

        return True
    except Exception as e:
        print(f"Email error: {e}")
        return False


def generate_random_serial():
    return ''


def upload_to_drive(path, folder_id):
    try:
        file_name = os.path.basename(path)
        media = MediaFileUpload(path, mimetype="application/pdf")
        file_metadata = {"name": file_name, "parents": [folder_id]}
        uploaded = drive_service.files().create(body=file_metadata, media_body=media, fields="id").execute()
        drive_service.permissions().create(fileId=uploaded["id"], body={"role": "reader", "type": "anyone"}).execute()
        return f"https://drive.google.com/uc?id={uploaded['id']}"
    except Exception as e:
        print(f"Drive upload error: {e}")
        return None


def get_or_create_drive_folder(name, parent_folder_id=None):
    try:
        query = f"name='{name}' and mimeType='application/vnd.google-apps.folder'"
        if parent_folder_id:
            query += f" and '{parent_folder_id}' in parents"
        results = drive_service.files().list(q=query, spaces='drive', fields='files(id, name)').execute()
        folders = results.get('files', [])
        if folders:
            return folders[0]['id']
        folder_metadata = {
            "name": name,
            "mimeType": "application/vnd.google-apps.folder",
            "parents": [parent_folder_id] if parent_folder_id else []
        }
        folder = drive_service.files().create(body=folder_metadata, fields="id").execute()
        return folder["id"]
    except Exception as e:
        print(f"Drive folder error: {e}")
        return None


if __name__ == "__main__":
    app.run(debug=True)
