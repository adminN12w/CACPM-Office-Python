import os
from flask import Flask, request, send_file, jsonify, send_from_directory
from flask_cors import CORS
import io
from flask_limiter import Limiter
from flask_limiter.util import get_remote_address
from datetime import datetime
from dotenv import load_dotenv
from celery.result import AsyncResult
from tasks import process_full_report_task, celery_app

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

# @app.route("/generate-combined", methods=["POST"])
# @authenticate_token
# def generate_combined():
#     # ADD HERE: Initial memory tracking
#     import psutil
#     process = psutil.Process()
#     initial_memory = process.memory_info().rss / 1024 / 1024
#     app.logger.info(f"🚀 Starting combined Excel generation - Initial memory: {initial_memory:.2f} MB")

#     try:
#         data = request.json 
#         # ADD HERE: Input data size
#         input_data_size = len(str(data))
#         app.logger.info(f"📥 Input data size: {input_data_size / 1024:.2f} KB")

#         # Validate user ownership of data
#         validate_user_ownership(data)

#         app.logger.info(f"Combined report generation: UserID={request.user.get('userId')}")

#         # Use the engine with mode="combined" (keeps both sheets)
#         wb = generate_full_report(data, mode="combined")
#         output = save_to_memory(wb)
#         # ADD HERE: Excel file size
#         excel_size = len(output.getvalue())
#         app.logger.info(f"📊 Combined Excel file size: {excel_size / 1024:.2f} KB ({excel_size:,} bytes)")
#         # ADD HERE: Final memory
#         final_memory = process.memory_info().rss / 1024 / 1024
#         app.logger.info(f"✅ Combined Excel completed - Final memory: {final_memory:.2f} MB (+{final_memory - initial_memory:.2f} MB)")
#         return send_file(
#             output,
#             as_attachment=True,
#             download_name="Full_Combined_Report.xlsm",
#             mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#         )

#     except Exception as e:
#         app.logger.error(f"Combined report generation error: {str(e)}")
#         return jsonify({"error": "Combined report generation failed"}), 401

# @app.route("/generate-combined-pdf", methods=["POST"])
# @authenticate_token
# @limiter.limit("5 per minute")
# def generate_combined_pdf():
#     # ADD HERE: Initial memory tracking
#     import psutil
#     process = psutil.Process()
#     initial_memory = process.memory_info().rss / 1024 / 1024
#     app.logger.info(f"🚀 Starting PDF generation - Initial memory: {initial_memory:.2f} MB")

#     try:
#         if not request.json:
#             return "Invalid JSON format", 400
#         if 'data' not in request.json:
#             return "Missing 'data' field", 400
#         if not isinstance(request.json['data'], dict):
#             return "'data' must be an object", 400

#         payload = request.json
#         mode = payload.get('mode', 'combined')
#         data = payload.get('data')

#         # ADD HERE: Input data size
#         input_data_size = len(str(data))
#         app.logger.info(f"📥 Input data size: {input_data_size / 1024:.2f} KB")

#         # Validate user ownership of data
#         validate_user_ownership(data)
#         app.logger.info(f"Combined PDF generation: UserID={request.user.get('userId')}")
        
#         try:
#             # 1. Generate Excel first
#             wb = generate_full_report(data, mode="combined")
#             excel_output = save_to_memory(wb)

#             # ADD HERE: Excel file size
#             excel_size = len(excel_output.getvalue())
#             app.logger.info(f"📊 Excel file size: {excel_size / 1024:.2f} KB ({excel_size:,} bytes)")
            
#             # 2. Save Excel to temporary file
#             with tempfile.NamedTemporaryFile(suffix='.xlsm', delete=False) as tmp_excel:
#                 tmp_excel.write(excel_output.getvalue())
#                 tmp_excel_path = tmp_excel.name

#                 # ADD HERE: Temp file size
#                 temp_file_size = os.path.getsize(tmp_excel_path)
#                 app.logger.info(f"💾 Temp file size: {temp_file_size / 1024:.2f} KB ({temp_file_size:,} bytes)")
            
#             # 3. Convert to PDF (using temp directory)
#             pdf_data = excel_to_pdf(tmp_excel_path)
#             # ADD HERE: PDF size logging
#             if pdf_data:
#                 pdf_size = len(pdf_data)
#                 app.logger.info(f"📄 Generated PDF size: {pdf_size / 1024:.2f} KB ({pdf_size:,} bytes)")

#             if pdf_data:  # Just check if bytes exist, not os.path.exists()
#                 return send_file(
#                     io.BytesIO(pdf_data),  # Use the bytes directly
#                     as_attachment=True,
#                     download_name="Full_Combined_Report.pdf",
#                     mimetype="application/pdf"
#                 )
#                 # ADD HERE: Final memory and timing
#                 final_memory = process.memory_info().rss / 1024 / 1024
#                 app.logger.info(f"✅ Final memory: {final_memory:.2f} MB (+{final_memory - initial_memory:.2f} MB)")
#             else:
#                 return "PDF conversion failed", 500
                
#         except Exception as e:
#             return "PDF generation failed", 500
            
#         finally:
#             # 6. Clean up ALL temporary files
#             cleanup_files = []
            
#             # Add temp Excel file
#             if 'tmp_excel_path' in locals():
#                 cleanup_files.append(tmp_excel_path)
            
#             # Clean up everything
#             for file_path in cleanup_files:
#                 try:
#                     if os.path.isfile(file_path):
#                         os.unlink(file_path)
#                     elif os.path.isdir(file_path):
#                         os.rmdir(file_path)
#                 except:
#                     pass
#     except Exception as e:
#         app.logger.error(f"Combined PDF generation error: {str(e)}")
#         return jsonify({"error": "Combined PDF generation failed"}), 401

@app.route("/generate-combined", methods=["POST"])
@authenticate_token
def generate_combined():
    try:
        data = request.json 
        validate_user_ownership(data) 
        job_id = request.request_id 
        
        # IMPROVEMENT: Get the format from the request, default to 'excel'
        # Your frontend can send {"format": "zip"} or {"format": "pdf"}
        # Removes 'format' from data and stores it
        target_type = data.pop('format', 'excel') 

        # Trigger the Celery task with the NEW target_type argument
        task = process_full_report_task.delay(
            data, 
            mode="combined", 
            request_id=job_id, 
            target_type=target_type
        )

        return jsonify({
            "status": "accepted",
            "job_id": task.id, # Used for /status
            "file_id": job_id, # Used for /download
            "message": f"{target_type} generation started."
        }), 202

    except Exception as e:
        app.logger.error(f"Error queueing job: {str(e)}")
        return jsonify({"error": "Failed to start generation"}), 500

@app.route("/status/<job_id>")
def get_status(job_id):
    res = AsyncResult(job_id, app=celery_app)
    
    response = {
        "status": res.state,
        "info": ""
    }

    if res.state == 'SUCCESS':
        # res.result is the dictionary you returned from the task
        if isinstance(res.result, dict):
            response["file_id"] = res.result.get("file_id")
            response["type"] = res.result.get("type")
    
    return jsonify(response)

@app.route("/download/<file_id>/<file_type>")
def download_file(file_id, file_type):
    # Mapping the types to their real file extensions
    # 'xlsm' for Excel, 'pdf' for PDF, 'zip' for ZIP
    ext_map = {
        "pdf": "pdf",
        "excel": "xlsm",
        "xlsm": "xlsm",
        "zip": "zip"
    }
    
    extension = ext_map.get(file_type.lower(), "xlsm")
    filename = f"{file_id}.{extension}"

    # Check if the frontend wants a preview or a download
    # Default to False if the 'preview' param isn't there
    is_preview = request.args.get('preview', 'false').lower() == 'true'
    
    # If previewing, we use 'inline'. If downloading, we use 'attachment'
    disposition = 'inline' if is_preview else 'attachment'
    
    # NEW: Get the desired name from a query parameter (e.g. ?name=MyReport)
    custom_name = request.args.get('name')
    if custom_name:
        if not custom_name.lower().endswith(f".{extension}"):
            download_name = f"{custom_name}.{extension}"
        else:
            download_name = custom_name
    else:
        download_name = filename

    return send_from_directory(
        "exports", 
        filename, 
        as_attachment=(not is_preview), # False if previewing
        download_name=download_name # This tells the browser the real name
    )

if __name__ == "__main__":
    # Note: Using your port 5001 as per your original code
    app.run(host="0.0.0.0", port=5001, debug=True)