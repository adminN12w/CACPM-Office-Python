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
from daily_report.python_excel.generators.excel.engine import generate_full_report
from daily_report.python_excel.generators.excel.writer import save_to_memory
from daily_report.python_pdf.engine import generate_merged_pdf

# Import purchase request excel builder
from purchase_request.pr_excel.engine import generate_pr_excel
from purchase_request.pr_pdf.engine import generate_pr_pdf

# Add this import at the top
# from daily_report.python_pdf.converter import excel_to_pdf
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
        "https://daily-report-frontend.officemuckup.com",  # Production frontend URL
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

@app.route("/health")
def health():
    try:
        # Quick LibreOffice check - ensure it's working
        result = subprocess.run(
            ["libreoffice", "--version"], 
            check=True, 
            capture_output=True, 
            text=True, 
            timeout=5
        )
        
        return {
            "status": "healthy", 
            "libreoffice": "ok",
            "version": result.stdout.strip()
        }, 200
        
    except subprocess.TimeoutExpired:
        logger.error(f"Request {getattr(request, 'request_id', 'unknown')}: Health check: LibreOffice timeout")
        return {
            "status": "unhealthy", 
            "libreoffice": "timeout"
        }, 503
        
    except subprocess.CalledProcessError as e:
        logger.error(f"Request {getattr(request, 'request_id', 'unknown')}: Health check: LibreOffice error - {e}")
        return {
            "status": "unhealthy", 
            "libreoffice": "error",
            "error": str(e)
        }, 503
        
    except Exception as e:
        logger.error(f"Request {getattr(request, 'request_id', 'unknown')}: Health check failed: {e}")
        return {
            "status": "unhealthy", 
            "error": "system_error"
        }, 503

@app.before_request
def limit_file_size():
    content_length = request.content_length
    if content_length and content_length > 60 * 1024 * 1024:  # 60MB limit
        return "File too large", 413

# --- REFACTORED ROUTES ---

@app.route("/generate-report", methods=["POST"])
def generate_report():
    payload = request.json
    mode = payload.get('mode', 'report')
    data = payload.get('data')  # Extract the actual data
    
    logger.info(f"Request {request.request_id}: Processing request for mode: {mode}")
    
    wb = generate_full_report(data, mode=mode)
    output = save_to_memory(wb)
    
    return send_file(
        output,
        as_attachment=True,
        download_name="Report_Only_Verification.xlsm",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

@app.route("/generate-reference", methods=["POST"])
def generate_reference():
    data = request.json 
    # Use the engine with mode="reference" (it will delete the report sheet automatically)
    wb = generate_full_report(data, mode="reference")
    output = save_to_memory(wb)

    return send_file(
        output,
        as_attachment=True,
        download_name="Reference_Only_Verification.xlsm",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

@app.route("/generate-car", methods=["POST"])
def generate_car():
    payload = request.json
    # The payload structure: {"data": {"description": "...", "photo_groups": [...]}}
    data = payload.get('data') 
    
    if not data:
        logger.error(f"Request {request.request_id}: Missing 'data' in CAR payload")
        return jsonify({"error": "No data provided"}), 400

    logger.info(f"Request {request.request_id}: Generating Corrective Action Report (CAR)")

    try:
        # We call the engine with mode="car"
        wb = generate_full_report(data, mode="car")
        
        # Save to memory using your existing helper
        output = save_to_memory(wb)
        
        # Generate a dynamic filename
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"CAR_Report_{timestamp}.xlsm"

        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        logger.exception(f"Request {request.request_id}: CAR Generation failed: {str(e)}")
        return jsonify({"error": "Failed to generate CAR report", "details": str(e)}), 500

@app.route("/generate-combined", methods=["POST"])
@authenticate_token
def generate_combined():
    try:
        data = request.json 

        # Validate user ownership of data
        validate_user_ownership(data)

        app.logger.info(f"Combined report generation: UserID={request.user.get('userId')}")

        # Use the engine with mode="combined" (keeps both sheets)
        wb = generate_full_report(data, mode="combined")
        output = save_to_memory(wb)

        return send_file(
            output,
            as_attachment=True,
            download_name="Full_Combined_Report.xlsm",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        app.logger.error(f"Combined report generation error: {str(e)}")
        return jsonify({"error": "Combined report generation failed"}), 401

@app.route("/generate-report-pdf", methods=["POST"])
@limiter.limit("5 per minute")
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
def generate_reference_pdf():
    if not request.json:
        return "Invalid JSON format", 400
    if 'data' not in request.json:
        return "Missing 'data' field", 400
    if not isinstance(request.json['data'], dict):
        return "'data' must be an object", 400

    payload = request.json
    mode = payload.get('mode', 'reference')
    data = payload.get('data')
    
    try:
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
                download_name="Reference_Only_Verification.pdf",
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

@app.route("/generate-combined-pdf", methods=["POST"])
@authenticate_token
@limiter.limit("5 per minute")
def generate_combined_pdf():
    if not request.is_json:
        return jsonify({"error": "Invalid JSON format"}), 400

    data = request.json.get('data')

    if data is None:
        return jsonify({"error": "Missing 'data' field"}), 400
    if not isinstance(data, dict):
        return jsonify({"error": "'data' must be an object"}), 400

    try:
        validate_user_ownership(data)
    except Exception as e:
        app.logger.warning(f"Ownership validation failed: {e}")
        return jsonify({"error": "Unauthorized"}), 401

    app.logger.info(f"Combined PDF generation: UserID={request.user.get('userId')}")

    buf = io.BytesIO()
    try:
        success = generate_merged_pdf(data=data, output_path=buf)

        if not success:
            return jsonify({"error": "PDF generation failed"}), 500

        buf.seek(0)
        return send_file(
            buf,
            as_attachment=True,
            download_name="Full_Combined_Report.pdf",
            mimetype="application/pdf"
        )

    except Exception as e:
        app.logger.error(f"PDF generation error: {e}", exc_info=True)
        buf.close()
        return jsonify({"error": "PDF generation failed"}), 500

@app.route("/generate-pr-excel", methods=["POST"])
@authenticate_token
@limiter.limit("5 per minute")
def generate_pr_excel_endpoint():
    if not request.is_json:
        return jsonify({"error": "Invalid JSON format"}), 400

    data = request.json

    if data is None:
        return jsonify({"error": "No data provided"}), 400
    if not isinstance(data, dict):
        return jsonify({"error": "Data must be an object"}), 400

    try:
        validate_user_ownership(data)
    except Exception as e:
        app.logger.warning(f"Ownership validation failed: {e}")
        return jsonify({"error": "Unauthorized"}), 401

    app.logger.info(f"PR Excel generation: UserID={request.user.get('userId')}")

    try:
        excel_file = generate_pr_excel(data=data)
        return send_file(
            excel_file,
            as_attachment=True,
            download_name="Purchase_Request.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        app.logger.error(f"Excel generation error: {e}", exc_info=True)
        return jsonify({"error": "Excel generation failed"}), 500

@app.route("/generate-pr-pdf", methods=["POST"])
@authenticate_token
@limiter.limit("5 per minute")
def generate_pr_pdf_endpoint():
    if not request.is_json:
        return jsonify({"error": "Invalid JSON format"}), 400

    data = request.json

    if data is None:
        return jsonify({"error": "No data provided"}), 400
    if not isinstance(data, dict):
        return jsonify({"error": "Data must be an object"}), 400

    try:
        validate_user_ownership(data)
    except Exception as e:
        app.logger.warning(f"Ownership validation failed: {e}")
        return jsonify({"error": "Unauthorized"}), 401

    app.logger.info(f"PR Excel generation: UserID={request.user.get('userId')}")

    buf = io.BytesIO()
    try:
        success = generate_pr_pdf(pr_data=data, summary_data=data, output_path=buf)

        if not success:
            return jsonify({"error": "PDF generation failed"}), 500

        buf.seek(0)
        return send_file(
            buf,
            as_attachment=True,
            download_name="Purchase_Request.pdf",
            mimetype="application/pdf"
        )

    except Exception as e:
        app.logger.error(f"PDF generation error: {e}", exc_info=True)
        return jsonify({"error": "Excel generation failed"}), 500

if __name__ == "__main__":
    # Note: Using your port 5001 as per your original code
    app.run(host="0.0.0.0", port=5001, debug=True)