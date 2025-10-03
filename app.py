from flask import Flask, request, jsonify, render_template, send_file
import os
import json
import uuid
from werkzeug.utils import secure_filename
import threading
import requests
import pandas as pd
from tabulate import tabulate
import io

# Import pipeline
from pipeline.extractor import process_excel_file

app = Flask(__name__)

# === Configuration with absolute paths ===
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "data", "uploads")
SESSION_FOLDER = os.path.join(BASE_DIR, "data", "sessions")
SESSIONS_FILE = os.path.join(BASE_DIR, "data", "sessions.json")
OLLAMA_URL = "http://localhost:11434/api/generate"

# Create directories if not exist with proper permissions
def ensure_directory_exists(path):
    """Ensure directory exists and is writable"""
    try:
        os.makedirs(path, exist_ok=True)
        # Test if directory is writable
        test_file = os.path.join(path, ".write_test")
        with open(test_file, 'w') as f:
            f.write("test")
        os.remove(test_file)
    except (OSError, IOError) as e:
        raise RuntimeError(f"Cannot create or write to directory {path}: {e}")

# Initialize directories
ensure_directory_exists(UPLOAD_FOLDER)
ensure_directory_exists(SESSION_FOLDER)
ensure_directory_exists(os.path.dirname(SESSIONS_FILE))


def load_sessions():
    """Load sessions from file"""
    if os.path.exists(SESSIONS_FILE):
        try:
            with open(SESSIONS_FILE, "r") as f:
                return json.load(f)
        except (json.JSONDecodeError, IOError):
            return {}
    return {}


def save_sessions(sessions):
    """Save sessions to file"""
    try:
        with open(SESSIONS_FILE, "w") as f:
            json.dump(sessions, f, indent=2)
    except IOError as e:
        print(f"Error saving sessions: {e}")


def get_ollama_response(prompt, model="phi3:mini"):
    """Get response from Ollama with high timeout"""
    try:
        response = requests.post(
            OLLAMA_URL,
            json={
                "model": model,
                "prompt": prompt,
                "stream": False,
                "options": {"num_ctx": 4096, "temperature": 0.3},
            },
            timeout=600,
        )
        if response.status_code == 200:
            return response.json().get("response", "No response")
        return f"Error: {response.status_code}"
    except Exception as e:
        return f"Ollama error: {str(e)}"


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload_file():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    file = request.files["file"]
    
    # Fix 1: Handle None filename properly
    if file.filename is None or file.filename == "":
        return jsonify({"error": "No file selected"}), 400
    
    filename = file.filename
    
    # Fix 2: Validate filename before processing
    if not isinstance(filename, str) or not filename.endswith(".xlsx"):
        return jsonify({"error": "Only .xlsx files allowed"}), 400

    # Save file securely
    safe_filename = secure_filename(filename)
    if not safe_filename.endswith(".xlsx"):
        return jsonify({"error": "Invalid filename"}), 400
        
    file_path = os.path.join(UPLOAD_FOLDER, safe_filename)
    
    try:
        # Fix 3: Handle file save with proper error handling
        file.save(file_path)
    except (IOError, OSError) as e:
        return jsonify({"error": f"Failed to save file: {str(e)}"}), 500

    # Create session
    session_id = str(uuid.uuid4())
    sessions = load_sessions()
    sessions[session_id] = {"status": "processing", "file": safe_filename}
    save_sessions(sessions)

    # Process in background
    def process():
        try:
            session_dir, metadata_path = process_excel_file(
                file_path, SESSION_FOLDER
            )
            sessions = load_sessions()
            sessions[session_id]["status"] = "ready"
            sessions[session_id]["session_dir"] = session_dir
            sessions[session_id]["metadata"] = metadata_path
            save_sessions(sessions)
        except Exception as e:
            sessions = load_sessions()
            sessions[session_id]["status"] = "error"
            sessions[session_id]["error"] = str(e)
            save_sessions(sessions)

    threading.Thread(target=process).start()
    return jsonify({"session_id": session_id, "message": "Processing started"})


@app.route("/status/<session_id>")
def get_status(session_id):
    sessions = load_sessions()
    if session_id not in sessions:
        return jsonify({"error": "Session not found"}), 404
    return jsonify(sessions[session_id])


@app.route("/metadata/<session_id>")
def get_metadata(session_id):
    sessions = load_sessions()
    if session_id not in sessions or sessions[session_id]["status"] != "ready":
        return jsonify({"error": "Not ready"}), 400

    try:
        with open(sessions[session_id]["metadata"], "r") as f:
            return jsonify(json.load(f))
    except (IOError, json.JSONDecodeError) as e:
        return jsonify({"error": f"Failed to read meta {str(e)}"}), 500


@app.route("/table/<session_id>/<table_id>")
def get_table(session_id, table_id):
    sessions = load_sessions()
    if session_id not in sessions or sessions[session_id]["status"] != "ready":
        return jsonify({"error": "Not ready"}), 400

    session_dir = sessions[session_id]["session_dir"]
    table_path = os.path.join(session_dir, "tables_json", f"table_{table_id}.json")
    if not os.path.exists(table_path):
        return jsonify({"error": "Table not found"}), 404

    try:
        with open(table_path, "r") as f:
            return jsonify(json.load(f))
    except (IOError, json.JSONDecodeError) as e:
        return jsonify({"error": f"Failed to read table: {str(e)}"}), 500


# ================= NEW DOWNLOAD ENDPOINTS =================

@app.route("/download/table/<session_id>/<table_id>/<format>")
def download_table(session_id, table_id, format):
    """Download individual table as CSV or JSON"""
    sessions = load_sessions()
    if session_id not in sessions or sessions[session_id]["status"] != "ready":
        return jsonify({"error": "Session not ready"}), 400

    session_dir = sessions[session_id]["session_dir"]
    table_path = os.path.join(session_dir, "tables_json", f"table_{table_id}.json")
    if not os.path.exists(table_path):
        return jsonify({"error": "Table not found"}), 404

    try:
        with open(table_path, "r") as f:
            table_data = json.load(f)
        
        df = pd.DataFrame(table_data["data"])
        
        if format.lower() == "csv":
            csv_buffer = io.StringIO()
            df.to_csv(csv_buffer, index=False)
            csv_buffer.seek(0)
            filename = f"table_{table_id}.csv"
            return send_file(
                io.BytesIO(csv_buffer.getvalue().encode('utf-8')),
                mimetype='text/csv',
                as_attachment=True,
                download_name=filename
            )
        elif format.lower() == "json":
            json_buffer = io.BytesIO()
            json_buffer.write(json.dumps(table_data, indent=2).encode('utf-8'))
            json_buffer.seek(0)
            filename = f"table_{table_id}.json"
            return send_file(
                json_buffer,
                mimetype='application/json',
                as_attachment=True,
                download_name=filename
            )
        else:
            return jsonify({"error": "Invalid format. Use 'csv' or 'json'"}), 400
            
    except Exception as e:
        return jsonify({"error": f"Failed to generate download: {str(e)}"}), 500


@app.route("/download/sheet/<session_id>/<sheet_name>")
def download_sheet(session_id, sheet_name):
    """Download entire sheet as JSON"""
    sessions = load_sessions()
    if session_id not in sessions or sessions[session_id]["status"] != "ready":
        return jsonify({"error": "Session not ready"}), 400

    session_dir = sessions[session_id]["session_dir"]
    metadata_path = sessions[session_id]["metadata"]
    
    try:
        with open(metadata_path, "r") as f:
            meta = json.load(f)
        
        # Get all tables for this sheet
        sheet_tables = [t for t in meta["tables"] if t["sheet_name"] == sheet_name]
        
        if not sheet_tables:
            return jsonify({"error": "Sheet not found"}), 404
        
        # Combine all tables for the sheet
        sheet_data = {
            "sheet_name": sheet_name,
            "tables": []
        }
        
        for table_info in sheet_tables:
            table_path = table_info["json_path"]
            if os.path.exists(table_path):
                with open(table_path, "r") as f:
                    table_data = json.load(f)
                    sheet_data["tables"].append({
                        "table_id": table_info["table_id"],
                        "excel_range": table_info["excel_range"],
                        "data": table_data["data"]
                    })
        
        # Return as downloadable JSON
        json_buffer = io.BytesIO()
        json_buffer.write(json.dumps(sheet_data, indent=2).encode('utf-8'))
        json_buffer.seek(0)
        filename = f"sheet_{sheet_name}.json"
        return send_file(
            json_buffer,
            mimetype='application/json',
            as_attachment=True,
            download_name=filename
        )
        
    except Exception as e:
        return jsonify({"error": f"Failed to generate sheet download: {str(e)}"}), 500


@app.route("/download/file/<session_id>")
def download_file_metadata(session_id):
    """Download entire file metadata as JSON"""
    sessions = load_sessions()
    if session_id not in sessions or sessions[session_id]["status"] != "ready":
        return jsonify({"error": "Session not ready"}), 400

    session_dir = sessions[session_id]["session_dir"]
    metadata_path = sessions[session_id]["metadata"]
    
    try:
        # Read the full metadata file
        with open(metadata_path, "r") as f:
            full_metadata = json.load(f)
        
        # Create comprehensive file data
        file_data = {
            "file_name": full_metadata["file_name"],
            "sheets": full_metadata["sheets"],
            "tables": []
        }
        
        # Add all table data
        for table_info in full_metadata["tables"]:
            table_path = table_info["json_path"]
            if os.path.exists(table_path):
                with open(table_path, "r") as f:
                    table_data = json.load(f)
                    file_data["tables"].append({
                        "table_id": table_info["table_id"],
                        "sheet_name": table_info["sheet_name"],
                        "excel_range": table_info["excel_range"],
                        "data": table_data["data"]
                    })
        
        # Return as downloadable JSON
        json_buffer = io.BytesIO()
        json_buffer.write(json.dumps(file_data, indent=2).encode('utf-8'))
        json_buffer.seek(0)
        filename = f"{full_metadata['file_name']}_full_metadata.json"
        return send_file(
            json_buffer,
            mimetype='application/json',
            as_attachment=True,
            download_name=filename
        )
        
    except Exception as e:
        return jsonify({"error": f"Failed to generate file download: {str(e)}"}), 500


# ================= EXISTING QUERY ENDPOINTS =================

@app.route("/query", methods=["POST"])
def query():
    if not request.json:
        return jsonify({"error": "Invalid JSON"}), 400

    data = request.json
    session_id = data.get("session_id")
    query_text = data.get("query")
    target = data.get("target")

    if not session_id or not query_text or not target:
        return jsonify({"error": "Missing required fields"}), 400

    sessions = load_sessions()
    if session_id not in sessions or sessions[session_id]["status"] != "ready":
        return jsonify({"error": "Session not ready"}), 400

    session_dir = sessions[session_id]["session_dir"]
    context = ""

    if target.startswith("table:"):
        table_id = target.split(":")[1]
        table_path = os.path.join(session_dir, "tables_json", f"table_{table_id}.json")
        if os.path.exists(table_path):
            try:
                with open(table_path, "r") as f:
                    table_data = json.load(f)
                    df = pd.DataFrame(table_data["data"])
                    context = f"Table {table_id} from sheet '{table_data['metadata']['sheet_name']}':\n{tabulate(df.values.tolist(), headers=df.columns.tolist(), tablefmt='pipe')}"
            except (IOError, json.JSONDecodeError, ValueError) as e:
                context = f"Error reading table {table_id}: {str(e)}"

    elif target.startswith("sheet:"):
        sheet_name = target.split(":")[1]
        try:
            with open(os.path.join(session_dir, "full_metadata.json"), "r") as f:
                meta = json.load(f)
            tables = [t for t in meta["tables"] if t["sheet_name"] == sheet_name]
            context = f"Data from sheet '{sheet_name}':\n"
            for t in tables:
                try:
                    with open(t["json_path"], "r") as f:
                        table_data = json.load(f)
                        df = pd.DataFrame(table_data["data"])
                        context += f"\nTable {t['table_id']}:\n{tabulate(df.values.tolist(), headers=df.columns.tolist(), tablefmt='pipe')}\n"
                except (IOError, json.JSONDecodeError, ValueError) as e:
                    context += f"\nError reading table {t['table_id']}: {str(e)}\n"
        except (IOError, json.JSONDecodeError) as e:
            context = f"Error reading sheet meta {str(e)}"

    else:  # entire file
        try:
            with open(os.path.join(session_dir, "full_metadata.json"), "r") as f:
                meta = json.load(f)
            context = "Full Excel file data:\n"
            for t in meta["tables"]:
                try:
                    with open(t["json_path"], "r") as f:
                        table_data = json.load(f)
                        df = pd.DataFrame(table_data["data"])
                        context += f"\nSheet: {t['sheet_name']}, Table {t['table_id']}:\n{tabulate(df.values.tolist(), headers=df.columns.tolist(), tablefmt='pipe')}\n"
                except (IOError, json.JSONDecodeError, ValueError) as e:
                    context += f"\nError reading table {t['table_id']}: {str(e)}\n"
        except (IOError, json.JSONDecodeError) as e:
            context = f"Error reading file meta {str(e)}"

    prompt = f"""You are an expert data analyst. Answer based ONLY on the provided data.

Data:
{context}

Question: {query_text}

Answer concisely and accurately:"""

    response = get_ollama_response(prompt)
    return jsonify({"response": response})


@app.route("/summary/<session_id>/<target>")
def get_summary(session_id, target):
    sessions = load_sessions()
    if session_id not in sessions or sessions[session_id]["status"] != "ready":
        return jsonify({"error": "Not ready"}), 400

    session_dir = sessions[session_id]["session_dir"]
    context = ""

    if target.startswith("table:"):
        table_id = target.split(":")[1]
        table_path = os.path.join(session_dir, "tables_json", f"table_{table_id}.json")
        if os.path.exists(table_path):
            try:
                with open(table_path, "r") as f:
                    table_data = json.load(f)
                    df = pd.DataFrame(table_data["data"])
                    context = f"Table {table_id} from sheet '{table_data['metadata']['sheet_name']}':\n{tabulate(df.values.tolist(), headers=df.columns.tolist(), tablefmt='pipe')}"
            except (IOError, json.JSONDecodeError, ValueError) as e:
                context = f"Error reading table {table_id}: {str(e)}"

    elif target.startswith("sheet:"):
        sheet_name = target.split(":")[1]
        try:
            with open(os.path.join(session_dir, "full_metadata.json"), "r") as f:
                meta = json.load(f)
            tables = [t for t in meta["tables"] if t["sheet_name"] == sheet_name]
            context = f"Data from sheet '{sheet_name}':\n"
            for t in tables:
                try:
                    with open(t["json_path"], "r") as f:
                        table_data = json.load(f)
                        df = pd.DataFrame(table_data["data"])
                        context += f"\nTable {t['table_id']}:\n{tabulate(df.values.tolist(), headers=df.columns.tolist(), tablefmt='pipe')}\n"
                except (IOError, json.JSONDecodeError, ValueError) as e:
                    context += f"\nError reading table {t['table_id']}: {str(e)}\n"
        except (IOError, json.JSONDecodeError) as e:
            context = f"Error reading sheet metadata: {str(e)}"

    else:
        try:
            with open(os.path.join(session_dir, "full_metadata.json"), "r") as f:
                meta = json.load(f)
            context = "Full Excel file \n"
            for t in meta["tables"]:
                try:
                    with open(t["json_path"], "r") as f:
                        table_data = json.load(f)
                        df = pd.DataFrame(table_data["data"])
                        context += f"\nSheet: {t['sheet_name']}, Table {t['table_id']}:\n{tabulate(df.values.tolist(), headers=df.columns.tolist(), tablefmt='pipe')}\n"
                except (IOError, json.JSONDecodeError, ValueError) as e:
                    context += f"\nError reading table {t['table_id']}: {str(e)}\n"
        except (IOError, json.JSONDecodeError) as e:
            context = f"Error reading file metadata: {str(e)}"

    prompt = f"""Generate a professional executive summary of the following data. Highlight key insights, trends, and notable values.

{context}

Summary:"""

    summary = get_ollama_response(prompt)
    return jsonify({"summary": summary})


if __name__ == "__main__":
    # Disable debug mode to prevent auto-reload issues
    app.run(debug=False, host="0.0.0.0", port=5000, threaded=True)