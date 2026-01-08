from openpyxl.styles import Alignment
from ..report_helpers import safe_merge

def force_car_header_merges(ws, start_row):
    """Merges for the top section (Rows 3-5)."""
    # Description Label & Input (A:G)
    safe_merge(ws, start_row, 1, start_row, 7)
    safe_merge(ws, start_row + 1, 1, start_row + 1, 7)
    
    # Sub-headers (Photos A:D, Date E:G)
    safe_merge(ws, start_row + 2, 1, start_row + 2, 4)
    safe_merge(ws, start_row + 2, 5, start_row + 2, 7)

def force_photo_row_merges(ws, block_row):
    """Merges for the repeatable 4-row photo unit (excluding the Date Joint)."""
    img_row = block_row + 1
    ftr_row = block_row + 3

    # Image Lanes (A:B and C:D)
    safe_merge(ws, img_row, 1, img_row, 2) 
    safe_merge(ws, img_row, 3, img_row, 4) 

    # Footer Lanes (A:B and C:D)
    safe_merge(ws, ftr_row, 1, ftr_row, 2)
    safe_merge(ws, ftr_row, 3, ftr_row, 4)

    # Set the 'Tall' row height for images (standard for your template)
    ws.row_dimensions[img_row].height = 267

def apply_date_joint_style(ws, row, col):
    """Applies centered alignment to the date joint."""
    ws.cell(row=row, column=col).alignment = Alignment(
        horizontal='center', 
        vertical='center', 
        wrap_text=True
    )