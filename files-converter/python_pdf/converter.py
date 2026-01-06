import subprocess
import os
import tempfile
import platform
import shutil

def get_libreoffice_command():
    """Returns the correct LibreOffice command based on the OS."""
    if platform.system() == "Windows":
        return [r"C:\Program Files\LibreOffice\program\soffice.exe"]
    else:
        # On Render/Linux, we use 'libreoffice' and a custom UserInstallation
        # to ensure the process has a writable home directory in Docker.
        return ["libreoffice", "-env:UserInstallation=file:///tmp/libo_user"]

def excel_to_pdf(input_excel_path):
    """
    Converts Excel to PDF and returns the PDF data as bytes.
    Automatically cleans up all temporary files after reading.
    """
    input_excel_path = os.path.abspath(input_excel_path)
    
    # 1. Use a context manager for automatic cleanup
    with tempfile.TemporaryDirectory() as tmp_dir:
        # 2. Build the command
        command = get_libreoffice_command() + [
            '--headless',
            '--convert-to', 'pdf',
            '--outdir', tmp_dir,
            input_excel_path
        ]

        try:
            # 3. Run conversion
            subprocess.run(command, check=True, capture_output=True, text=True)
            
            # 4. Identify the resulting PDF
            filename = os.path.basename(input_excel_path).replace('.xlsx', '.pdf')
            pdf_path = os.path.join(tmp_dir, filename)
            
            # 5. Read the file into memory before the folder is deleted
            if os.path.exists(pdf_path):
                with open(pdf_path, 'rb') as f:
                    return f.read()
            return None
            
        except subprocess.CalledProcessError as e:
            print(f"LibreOffice Error: {e.stderr}")
            return None
    # At this point, tmp_dir and its contents are automatically DELETED.