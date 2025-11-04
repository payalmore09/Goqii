from flask import Flask, request, send_file, render_template_string, jsonify, render_template
import pandas as pd
import os, io, requests
from werkzeug.utils import secure_filename
import psycopg2
from flask import render_template

app = Flask(__name__)

# ✅ Neon PostgreSQL Connection URL
DB_URL = "postgresql://neondb_owner:npg_x3g0WeaTJiHM@ep-calm-dawn-ahatl5ap-pooler.c-3.us-east-1.aws.neon.tech/neondb?sslmode=require"

# ---------- GLOBALS ----------
conn = None
cur = None


def get_db_connection():
    """Reconnect automatically if connection is closed."""
    global conn, cur
    if conn is None or conn.closed != 0:
        conn = psycopg2.connect(DB_URL)
        cur = conn.cursor()
    return conn, cur

# ---------- FOLDERS ----------
UPLOAD_FOLDER = "uploads"
MERGED_FILE = "merged_files/OneSheet.xlsx"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs("merged_files", exist_ok=True)

# ---------- TARGET STRUCTURE ----------
TARGET_COLUMNS = [
    "Date",
    "Candidate Name",
    "SourceClient",
    "Skill",
    "Current Company",
    "Email",
    "Contact No",
    "Notice Period",
    "Update from Goqii",
    "Final Status by Goqii",
    "Duplicate Status (True/False)"
]

SOURCE_CLIENT_VARIATIONS = ["sourceclient", "source client", "client", "source"]

# ---------- CREATE TABLE ----------
def init_db():
    conn, cur = get_db_connection()
    cur.execute("""
    CREATE TABLE IF NOT EXISTS candidates (
        id SERIAL PRIMARY KEY,
        date VARCHAR(100),
        name VARCHAR(255),
        sourceclient VARCHAR(255),
        skill VARCHAR(255),
        contact VARCHAR(100),
        email VARCHAR(255),
        current_company VARCHAR(255),
        notice_period VARCHAR(100),
        update_from_goqii VARCHAR(255),
        final_status_by_goqii VARCHAR(255),
        source_file VARCHAR(255),
        is_duplicate BOOLEAN DEFAULT FALSE
    );
    """)
    conn.commit()

init_db()

# ---------- ROUTES ----------
@app.route("/")
def home():
    return render_template("OneSheet.html")

def map_columns(df, source_name):
    """Map incoming sheet columns to match TARGET_COLUMNS in order."""
    df.columns = df.columns.str.strip().str.lower()
    mapped_df = pd.DataFrame(columns=TARGET_COLUMNS)

    # SourceClient
    for col in SOURCE_CLIENT_VARIATIONS:
        if col in df.columns:
            mapped_df["SourceClient"] = df[col]
            break
    else:
        mapped_df["SourceClient"] = ""

    # Other mappings
    other_mapping = {
        "date": "Date",
        "name": "Candidate Name",
        "skill": "Skill",
        "current company": "Current Company",
        "email": "Email",
        "contact": "Contact No",
        "contact no": "Contact No",
        "notice period": "Notice Period",
        "update from goqii": "Update from Goqii",
        "final status by goqii": "Final Status by Goqii"
    }

    for col, target_col in other_mapping.items():
        if col in df.columns:
            mapped_df[target_col] = df[col]

    # Defaults
    mapped_df["Update from Goqii"] = mapped_df.get("Update from Goqii", "")
    mapped_df["Final Status by Goqii"] = mapped_df.get("Final Status by Goqii", "")
    mapped_df["Duplicate Status (True/False)"] = ""
    mapped_df["Source File"] = source_name
    return mapped_df

@app.route("/upload", methods=["POST"])
def upload_files():
    try:
        uploaded_files = request.files.getlist("files")
        sheet_links = request.form.getlist("links")

        if not uploaded_files and not sheet_links:
            return jsonify({"error": "No files or links provided"}), 400

        dataframes = []

        # Process Excel files
        for file in uploaded_files:
            filename = secure_filename(file.filename)
            filepath = os.path.join(UPLOAD_FOLDER, filename)
            file.save(filepath)
            df = pd.read_excel(filepath)
            if df.empty:
                continue
            mapped_df = map_columns(df, filename)
            dataframes.append(mapped_df)
            save_to_postgres(mapped_df)

        # Process Google Sheets
        for link in sheet_links:
            if not link.strip():
                continue
            try:
                if "docs.google.com/spreadsheets" in link and "/edit" in link:
                    link = link.replace("/edit", "/export?format=csv")
                resp = requests.get(link, timeout=10)
                resp.raise_for_status()
                df = pd.read_csv(io.StringIO(resp.text))
                if df.empty:
                    continue
                mapped_df = map_columns(df, "GoogleSheet")
                dataframes.append(mapped_df)
                save_to_postgres(mapped_df)
            except Exception as e:
                print(f"⚠️ Error reading Google Sheet: {e}")

        if not dataframes:
            return jsonify({"error": "No valid data to merge"}), 400

        merged_df = pd.concat(dataframes, ignore_index=True)
        merged_df = merged_df[TARGET_COLUMNS]

        # Duplicate Marking
        merged_df["Duplicate Status (True/False)"] = merged_df.duplicated(
            subset=["Candidate Name", "SourceClient"], keep=False
        ).apply(lambda x: "TRUE Duplicate" if x else "Unique")

        merged_df.to_excel(MERGED_FILE, index=False)
        return jsonify({"message": "✅ Merged and saved successfully!"}), 200

    except Exception as e:
        print("🔥 ERROR:", e)
        return jsonify({"error": str(e)}), 500


def save_to_postgres(df):
    """Save mapped DataFrame to PostgreSQL (Neon)."""
    conn, cur = get_db_connection()
    for _, row in df.iterrows():
        try:
            cur.execute("""
                INSERT INTO candidates 
                (date, name, sourceclient, skill, contact, email, current_company,
                 notice_period, update_from_goqii, final_status_by_goqii, source_file, is_duplicate)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (
                row.get("Date"),
                row.get("Candidate Name"),
                row.get("SourceClient"),
                row.get("Skill"),
                row.get("Contact No"),
                row.get("Email"),
                row.get("Current Company"),
                row.get("Notice Period"),
                row.get("Update from Goqii"),
                row.get("Final Status by Goqii"),
                row.get("Source File"),
                False
            ))
        except Exception as e:
            print(f"⚠️ Skipping row: {e}")
    conn.commit()


@app.route("/download", methods=["GET"])
def download_file():
    if os.path.exists(MERGED_FILE):
        return send_file(MERGED_FILE, as_attachment=True)
    return jsonify({"error": "Merged file not found"}), 404


@app.teardown_appcontext
def close_connection(exception):
    global conn, cur
    try:
        if cur: cur.close()
        if conn: conn.close()
    except:
        pass


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
