import os
from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
import io
from flask_limiter import Limiter
from flask_limiter.util import get_remote_address
from datetime import datetime
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

# 1. Import the Engine and the Writer
from python_excel.generators.excel.engine import generate_full_report
from python_excel.generators.excel.writer import save_to_memory

# Add this import at the top
from python_pdf.converter import excel_to_pdf
import tempfile  # For temporary file handling

# Import authentication middleware
from middleware.auth import authenticate_token, validate_user_ownership

import uuid
import logging
import subprocess
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = Flask(__name__)

# Configure CORS for development and production
CORS(
    app,
    origins=[
        "http://localhost:8080",  # Vite dev server
        "http://localhost:3000",  # React dev server
        "http://localhost:5173",  # Vite default
        "http://127.0.0.1:8080",
        "http://127.0.0.1:3000",
        "http://127.0.0.1:5173",
        "http://10.10.20.122:8080",  # Your network IP
        os.getenv("FRONTEND_URL", "http://localhost:3000"),  # Production fallback
    ],
    supports_credentials=True,  # ESSENTIAL for cookies
    methods=["GET", "POST", "PUT", "DELETE", "OPTIONS"],
    allow_headers=["Authorization", "Content-Type", "X-Requested-With"],
    expose_headers=["Content-Disposition"],  # For file downloads
)

# Security: Validate required environment variables
jwt_secret = os.getenv("JWT_SECRET")
if not jwt_secret:
    app.logger.error("❌ CRITICAL: JWT_SECRET environment variable not set")
    exit(1)

app.logger.info(f"✅ JWT_SECRET loaded successfully, length: {len(jwt_secret)}")

limiter = Limiter(
    key_func=get_remote_address,
    app=app,
    storage_uri="redis://localhost:6379"
)

@app.before_request
def add_request_id():
    request.request_id = str(uuid.uuid4())
    logger.info(f"Request {request.request_id} started: {request.method} {request.path}")

@app.after_request
def log_request_completion(response):
    if hasattr(request, 'request_id'):
        logger.info(f"Request {request.request_id}: Completed with status {response.status_code}")
    return response

@app.before_request
def limit_file_size():
    content_length = request.content_length
    if content_length and content_length > 10 * 1024 * 1024:  # 10MB limit
        return "File too large", 413

# --- REFACTORED ROUTES ---

@app.route("/generate-report", methods=["POST"])
@authenticate_token
def generate_report():
    try:
        payload = request.json
        mode = payload.get("mode", "report")
        data = payload.get("data")  # Extract the actual data

        # Validate user ownership of data
        validate_user_ownership(data)

        # Security: Log minimal info for debugging
        app.logger.info(
            f"Report generation: Mode={mode}, UserID={request.user.get('userId')}"
        )
        
        wb = generate_full_report(data, mode=mode)
        output = save_to_memory(wb)
        
        return send_file(
            output,
            as_attachment=True,
            download_name=f"Report_{request.user.get('userId')}_Verification.xlsm",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        app.logger.error(f"Report generation error: {str(e)}")
        return jsonify({"error": "Report generation failed"}), 401

@app.route("/generate-reference", methods=["POST"])
@authenticate_token
def generate_reference():
    try:
        data = request.json

        # Validate user ownership of data
        validate_user_ownership(data)

        app.logger.info(f"Reference generation: UserID={request.user.get('userId')}")

        # Use the engine with mode="reference" (it will delete the report sheet automatically)
        wb = generate_full_report(data, mode="reference")
        output = save_to_memory(wb)

        return send_file(
            output,
            as_attachment=True,
            download_name=f"Reference_{request.user.get('userId')}_Verification.xlsm",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        app.logger.error(f"Reference generation error: {str(e)}")
        return jsonify({"error": "Reference generation failed"}), 401

@app.route("/generate-car", methods=["POST"])
@authenticate_token
def generate_car():
    try:
        payload = request.json
        # The payload structure: {"data": {"description": "...", "photo_groups": [...]}}
        data = payload.get('data') 
        
        if not data:
            logger.error(f"Request {request.request_id}: Missing 'data' in CAR payload")
            return jsonify({"error": "No data provided"}), 400

        # Validate user ownership of data
        validate_user_ownership(data)

        app.logger.info(f"CAR generation: UserID={request.user.get('userId')}")

        # We call the engine with mode="car"
        wb = generate_full_report(data, mode="car")
        
        # Save to memory using your existing helper
        output = save_to_memory(wb)
        
        # Generate a dynamic filename
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"CAR_{request.user.get('userId')}_{timestamp}.xlsm"

        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        app.logger.error(f"CAR generation error: {str(e)}")
        return jsonify({"error": "CAR generation failed"}), 401

@app.route("/generate-combined", methods=["POST"])
@authenticate_token
def generate_combined():
    try:
        data = request.json

        # Validate user ownership of data
        validate_user_ownership(data)

        app.logger.info(
            f"Combined report generation: UserID={request.user.get('userId')}"
        )

        # Use the engine with mode="combined" (keeps both sheets)
        wb = generate_full_report(data, mode="combined")
        output = save_to_memory(wb)

        return send_file(
            output,
            as_attachment=True,
            download_name=f"Combined_{request.user.get('userId')}_Report.xlsm",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        app.logger.error(f"Combined report generation error: {str(e)}")
        return jsonify({"error": "Combined report generation failed"}), 401

@app.route("/generate-report-pdf", methods=["POST"])
@limiter.limit("5 per minute")
@authenticate_token
def generate_report_pdf():
    if not request.json:
        return "Invalid JSON format", 400
    if 'data' not in request.json:
        return "Missing 'data' field", 400
    if not isinstance(request.json['data'], dict):
        return "'data' must be an object", 400

    payload = request.json
    mode = payload.get('mode', 'report')
    data = payload.get('data')
    
    try:
        # 1. Generate Excel first
        wb = generate_full_report(data, mode=mode)
        excel_output = save_to_memory(wb)
        
        # 2. Save Excel to temporary file
        with tempfile.NamedTemporaryFile(suffix='.xlsm', delete=False) as tmp_excel:
            tmp_excel.write(excel_output.getvalue())
            tmp_excel_path = tmp_excel.name
        
        # 3. Convert to PDF (using temp directory)
        pdf_data = excel_to_pdf(tmp_excel_path)

        if pdf_data:  # Just check if bytes exist, not os.path.exists()
            return send_file(
                io.BytesIO(pdf_data),  # Use the bytes directly
                as_attachment=True,
                download_name="Report_Only_Verification.pdf",  # or appropriate name
                mimetype="application/pdf"
            )
        else:
            return "PDF conversion failed", 500
            
    except Exception as e:
        return "PDF generation failed", 500
        
    finally:
        # 6. Clean up ALL temporary files
        cleanup_files = []
        
        # Add temp Excel file
        if 'tmp_excel_path' in locals():
            cleanup_files.append(tmp_excel_path)
        
        # Clean up everything
        for file_path in cleanup_files:
            try:
                if os.path.isfile(file_path):
                    os.unlink(file_path)
                elif os.path.isdir(file_path):
                    os.rmdir(file_path)
            except:
                pass

@app.route("/generate-reference-pdf", methods=["POST"])
@limiter.limit("5 per minute")
@authenticate_token
def generate_reference_pdf():
    try:
        if not request.json:
            return "Invalid JSON format", 400
        if 'data' not in request.json:
            return "Missing 'data' field", 400
        if not isinstance(request.json['data'], dict):
            return "'data' must be an object", 400

        payload = request.json
        mode = payload.get('mode', 'reference')
        data = payload.get('data')
        
        # Validate user ownership of data
        validate_user_ownership(data)

        app.logger.info(f"Reference PDF generation: UserID={request.user.get('userId')}")
        
        # 1. Generate Excel first
        wb = generate_full_report(data, mode="reference")
        excel_output = save_to_memory(wb)
        
        # 2. Save Excel to temporary file
        with tempfile.NamedTemporaryFile(suffix='.xlsm', delete=False) as tmp_excel:
            tmp_excel.write(excel_output.getvalue())
            tmp_excel_path = tmp_excel.name
        
        # 3. Convert to PDF (using temp directory)
        pdf_data = excel_to_pdf(tmp_excel_path)

        if pdf_data:  # Just check if bytes exist, not os.path.exists()
            return send_file(
                io.BytesIO(pdf_data),  # Use the bytes directly
                as_attachment=True,
                download_name=f"Reference_{request.user.get('userId')}_Verification.pdf",
                mimetype="application/pdf"
            )
        else:
            return "PDF conversion failed", 500
            
    except Exception as e:
        app.logger.error(f"Reference PDF generation error: {str(e)}")
        return jsonify({"error": "Reference PDF generation failed"}), 401
        
    finally:
        # 6. Clean up ALL temporary files
        cleanup_files = []
        
        # Add temp Excel file
        if 'tmp_excel_path' in locals():
            cleanup_files.append(tmp_excel_path)
        
        # Clean up everything
        for file_path in cleanup_files:
            try:
                if os.path.isfile(file_path):
                    os.unlink(file_path)
                elif os.path.isdir(file_path):
                    os.rmdir(file_path)
            except:
                pass

if __name__ == "__main__":
    # Note: Using your port 5001 as per your original code
    app.run(host="0.0.0.0", port=5001, debug=False)