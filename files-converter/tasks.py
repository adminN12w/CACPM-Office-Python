import os
import time
import zipfile
from celery import Celery
from python_excel.generators.excel.engine import generate_full_report
from python_pdf.converter import excel_to_pdf

# 1. Configuration
REDIS_URL = os.getenv("REDIS_URL", "redis://localhost:6379")
celery_app = Celery('tasks', broker=REDIS_URL, backend=REDIS_URL)
celery_app.conf.update(
    task_track_started=True,
    task_ignore_result=False,
    result_persistent=False,
    # If a task takes longer than 5 minutes, kill it
    task_time_limit = 300 
    # If a task doesn't respond for 2 minutes, kill it
    task_soft_time_limit = 120
    # This ensures your JSON data is sent quickly
    task_serializer='json',
    result_serializer='json',
    accept_content=['json']
)

@celery_app.task(bind=True)
def process_full_report_task(self, data, mode, request_id, target_type="excel"):
    """
    target_type: 'excel', 'pdf', or 'zip'
    """
    try:
        output_dir = "exports"
        os.makedirs(output_dir, exist_ok=True)
        files_to_package = []

        # --- PHASE 1: EXCEL ---
        self.update_state(state='PROGRESS', meta={'status': 'Generating Excel...'})
        wb = generate_full_report(data, mode=mode)
        excel_path = os.path.join(output_dir, f"{request_id}.xlsm")
        wb.save(excel_path)
        files_to_package.append(excel_path)

        # --- PHASE 2: PDF (if needed) ---
        if target_type in ['pdf', 'zip']:
            self.update_state(state='PROGRESS', meta={'status': 'Converting to PDF...'})
            pdf_bytes = excel_to_pdf(excel_path)
            
            if pdf_bytes:
                pdf_path = os.path.join(output_dir, f"{request_id}.pdf")
                with open(pdf_path, 'wb') as f:
                    f.write(pdf_bytes)
                files_to_package.append(pdf_path)

        # --- PHASE 3: ZIP (if needed) ---
        if target_type == 'zip':
            self.update_state(state='PROGRESS', meta={'status': 'Zipping files...'})
            zip_path = os.path.join(output_dir, f"{request_id}.zip")
            with zipfile.ZipFile(zip_path, 'w') as zf:
                for file_path in files_to_package:
                    # arcname ensures the ZIP doesn't contain the full folder path
                    zf.write(file_path, arcname=os.path.basename(file_path))
            
            return {"status": "SUCCESS", "type": "zip", "file_id": request_id}

        # Return status for single file types
        return {"status": "SUCCESS", "type": target_type, "file_id": request_id}

    except Exception as e:
        return {"status": "FAILURE", "error": str(e)}

@celery_app.task
def cleanup_old_files():
    output_dir = "exports"
    if not os.path.exists(output_dir): return
    now = time.time()
    for f in os.listdir(output_dir):
        f_path = os.path.join(output_dir, f)
        if os.stat(f_path).st_mtime < now - 7200:
            try:
                os.remove(f_path)
            except OSError: pass