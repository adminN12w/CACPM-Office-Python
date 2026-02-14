# generators/excel/engine.py
import os
import io
from openpyxl import load_workbook
from .sheets.report.report import (
    fill_report_header, 
    fill_report_sheet
)
from .sheets.hse_reference.hse import fill_hse_sheet
from .sheets.site_reference.site_ref import fill_site_reference_sheet
from .sheets.car.car import fill_car_sheet
import time

# Calculate the path once when the module loads
BASE_DIR = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
# TEMPLATE_PATH = os.path.join(BASE_DIR, "templates", "template.xlsx")
TEMPLATE_PATH = os.path.join(BASE_DIR, "templates", "template.xlsm")

# READ FROM DISK ONLY ONCE
with open(TEMPLATE_PATH, "rb") as f:
    TEMPLATE_BINARY = f.read()

def generate_full_report(data, mode="combined"):
    # print(f"Processing data: {data}")
    
    # 1. Validation Logic
    if mode == "reference":
        if not data or 'reference' not in data:
            print("ERROR: Missing reference data")
    else:
        if not data or 'projectName' not in data:
            print("ERROR: Missing required data")

    # 2. Setup Workbook
    template_stream = io.BytesIO(TEMPLATE_BINARY)
    wb = load_workbook(template_stream, keep_vba=True)
    
    ws_report = wb.worksheets[0]
    ws_hse = wb.worksheets[1]
    ws_site = wb.worksheets[2]
    ws_car = wb.worksheets[3]

    # --- REMOVED THE LOOSE CALLS FROM HERE ---
    # We don't call fill_activities etc. here because they are 
    # called inside fill_report_sheet below.

    # 3. FILLING LOGIC
    if mode == "report":
        fill_report_header(ws_report, data)
        fill_report_sheet(ws_report, data)  # This handles all shifts
        wb.remove(ws_ref) 

    elif mode == "reference":
        reference_data = data.get('reference', [])
        fill_reference_sheet(ws_ref, reference_data, data.get("table_title", "PHOTO REFERENCE"))
        _apply_reference_print_settings(ws_ref)
        wb.remove(ws_report)

    elif mode == "car":
            # 1. Identify the CAR sheet. 
            # If your template has Report(0), Ref(1), and CAR(2):
            ws_car = wb.worksheets[2] 
            
            # 2. Fill the data using our Smart Joint logic
            fill_car_sheet(ws_car, data)
            
            # 3. Clean up: Remove the other tabs so the user only gets the CAR
            # Be careful: removing index 0 shifts the list!
            while len(wb.worksheets) > 1:
                for sheet in wb.worksheets:
                    if sheet != ws_car:
                        wb.remove(sheet)
                        break

    elif mode == "combined":
        # start_report = time.perf_counter()
        fill_report_header(ws_report, data)
        fill_report_sheet(ws_report, data) # This handles all shifts
        # print(f"   >> Report Sheet Part took: {(time.perf_counter() - start_report)*1000:.2f}ms")
        
        # start_ref = time.perf_counter()
        hse_data = data.get('hse', [])
        fill_hse_sheet(ws_hse, hse_data, data.get("hse_title", "PHOTO REFERENCE"))
        _apply_print_settings(ws_hse, 1, 3)
        # print(f"   >> Reference Sheet Part took: {(time.perf_counter() - start_ref)*1000:.2f}ms")

        # start_ref = time.perf_counter()
        site_ref_data = data.get('site_ref', [])
        fill_site_reference_sheet(ws_site, site_ref_data, data.get("site_title", "PHOTO REFERENCE"))
        _apply_print_settings(ws_site, 1, 4)
        # print(f"   >> Reference Sheet Part took: {(time.perf_counter() - start_ref)*1000:.2f}ms")

        fill_car_sheet(ws_car, data)

        # Tab focus management
        wb.active = 0
        wb.worksheets[0].sheet_view.tabSelected = True

    return wb

def _apply_print_settings(ws, row_start=1, row_end=3):
    """
    Ensures the Reference sheet fits perfectly on paper/PDF.
    """
    # 1. THE BIG ONE: Fit all columns to 1 page width
    ws.page_setup.fitToWidth = 1
    
    # 2. DO NOT fit to height (Set to 0/False)
    # This allows our manual page breaks to work!
    ws.page_setup.fitToHeight = 0 
    
    # 3. Enable the "Fit to" logic 
    # (Openpyxl requires setting this so the numbers above are used)
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # 4. Standard Paper Settings
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    
    # 5. Repeating Header (Rows 1-3)
    ws.print_title_rows = f"{row_start}:{row_end}"
    
    # 6. Center on page horizontally
    ws.page_setup.horizontalCentered = True