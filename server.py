from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
import openpyxl
from datetime import datetime
import os
import pandas as pd

app = Flask(__name__)
CORS(app)

SIGNUP_FILE = 'signup.xlsx'
COMPLAINT_FILE = 'complaint.xlsx'
CHAT_FILE = 'chat_messages.xlsx'
UPLOAD_FOLDER = 'photo'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# -------------------- HELPER FUNCTIONS --------------------
def create_file_if_missing(filename, headers, sheet_name):
    if not os.path.exists(filename):
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = sheet_name
        sheet.append(headers)
        wb.save(filename)

def clean_df(df, expected_cols, default_dict=None):
    df.columns = [c.strip() for c in df.columns]
    if default_dict is None:
        default_dict = {col: "" for col in expected_cols}
        default_dict["Name"] = "Unknown"
    for col in expected_cols:
        if col not in df.columns:
            df[col] = default_dict[col]
    return df

# -------------------- CREATE FILES --------------------
create_file_if_missing(SIGNUP_FILE,
                       ["Role", "Gmail", "Name", "Pincode", "Address", "Phone", "Timestamp"],
                       "Registrations")

create_file_if_missing(COMPLAINT_FILE,
                       ["Child Name", "Age", "Photo Filename", "Last Seen Location",
                        "DateTime Last Seen", "Description", "Filled By", "Contact", "Timestamp"],
                       "Complaints")

create_file_if_missing(CHAT_FILE,
                       ["Gmail", "Name", "Message", "Timestamp"],
                       "Chat")

# -------------------- SIGNUP --------------------
@app.route('/submit-register', methods=['POST'])
def submit_register():
    data = request.get_json()
    gmail = data.get('Gmail', '').strip()
    name = data.get('name', '').strip()
    if not gmail or not name:
        return jsonify({"status": "error", "message": "Gmail and Name required"}), 400

    df = pd.read_excel(SIGNUP_FILE)
    df = clean_df(df, ["Role", "Gmail", "Name", "Pincode", "Address", "Phone", "Timestamp"])

    if gmail in df['Gmail'].astype(str).values:
        return jsonify({"status": "fail", "message": "Gmail already registered"}), 400

    wb = openpyxl.load_workbook(SIGNUP_FILE)
    sheet = wb.active
    sheet.append([
        data.get('role', ''),
        gmail,
        name,
        data.get('pincode', ''),
        data.get('address', ''),
        data.get('phone', ''),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ])
    wb.save(SIGNUP_FILE)
    return jsonify({"status": "success", "message": "Signup successful", "name": name})

# -------------------- SIGNIN --------------------
@app.route('/signin', methods=['POST'])
def signin():
    data = request.get_json()
    gmail = data.get('gmail', '').strip()
    if not os.path.exists(SIGNUP_FILE):
        return jsonify({"status": "error", "message": "No signup data"}), 404
    df = pd.read_excel(SIGNUP_FILE)
    df = clean_df(df, ["Gmail", "Name"])
    match = df.loc[df['Gmail'].astype(str) == gmail]
    if not match.empty:
        name = str(match.iloc[0]['Name']).strip() or "User"
        return jsonify({"status": "success", "message": "Welcome!", "name": name})
    return jsonify({"status": "fail", "message": "Gmail not registered"}), 400

# -------------------- COMPLAINTS --------------------
@app.route('/submit-complaint', methods=['POST'])
def submit_complaint():
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)

    if request.content_type and request.content_type.startswith('multipart/form-data'):
        child_name = request.form.get('childName', '').strip()
        if not child_name:
            return jsonify({"status": "error", "message": "Child Name required"}), 400

        photo = request.files.get('photo')
        photo_filename = ""
        if photo:
            _, ext = os.path.splitext(photo.filename)
            safe_name = "_".join(child_name.split()) + ext
            photo_path = os.path.join(UPLOAD_FOLDER, safe_name)
            photo.save(photo_path)
            photo_filename = safe_name

        age = request.form.get('age', '')
        last_seen = request.form.get('lastSeen', '')
        datetime_seen = request.form.get('datetime', '')
        description = request.form.get('description', '')
        filled_by = request.form.get('filledBy', '')
        contact = request.form.get('contact', '')

    else:
        data = request.get_json()
        child_name = data.get('childName', '').strip()
        photo_filename = data.get('photoFilename', '')
        age = data.get('age', '')
        last_seen = data.get('lastSeen', '')
        datetime_seen = data.get('datetimeLastSeen', '')
        description = data.get('description', '')
        filled_by = data.get('filledBy', '')
        contact = data.get('contact', '')

    wb = openpyxl.load_workbook(COMPLAINT_FILE)
    sheet = wb.active
    sheet.append([
        child_name,
        age,
        photo_filename,
        last_seen,
        datetime_seen,
        description,
        filled_by,
        contact,
        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ])
    wb.save(COMPLAINT_FILE)
    return jsonify({"status": "success", "message": "Complaint submitted and photo saved!"})

@app.route('/get-complaints', methods=['GET'])
def get_complaints():
    if not os.path.exists(COMPLAINT_FILE):
        return jsonify([])
    df = pd.read_excel(COMPLAINT_FILE)
    expected_cols = ["Child Name", "Age", "Photo Filename", "Last Seen Location",
                     "DateTime Last Seen", "Description", "Filled By", "Contact", "Timestamp"]
    df = clean_df(df, expected_cols)
    return jsonify(df.to_dict(orient='records'))

# -------------------- PHOTO SERVING --------------------
@app.route('/photo/<filename>')
def serve_photo(filename):
    return send_from_directory(UPLOAD_FOLDER, filename)

# -------------------- CHAT --------------------
@app.route('/send-message', methods=['POST'])
def send_message():
    data = request.get_json()
    gmail = data.get('gmail', '').strip()
    message = data.get('message', '').strip()
    if not gmail or not message:
        return jsonify({"status": "error", "message": "Gmail and message required"}), 400

    user_name = "Unknown"
    if os.path.exists(SIGNUP_FILE):
        df_signup = pd.read_excel(SIGNUP_FILE)
        df_signup = clean_df(df_signup, ["Gmail", "Name"])
        match = df_signup.loc[df_signup['Gmail'].astype(str) == gmail]
        if not match.empty:
            user_name = str(match.iloc[0]['Name']).strip() or "Unknown"

    wb = openpyxl.load_workbook(CHAT_FILE)
    sheet = wb.active
    sheet.append([gmail, user_name, message, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    wb.save(CHAT_FILE)
    return jsonify({"status": "success", "message": "Message saved"})

@app.route('/get-messages', methods=['GET'])
def get_messages():
    if not os.path.exists(CHAT_FILE):
        return jsonify([])
    df = pd.read_excel(CHAT_FILE)
    expected_cols = ["Gmail", "Name", "Message", "Timestamp"]
    df = clean_df(df, expected_cols)
    return jsonify(df.to_dict(orient='records'))

# -------------------- MAIN --------------------
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
