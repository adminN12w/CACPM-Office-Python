from openpyxl.styles import Alignment
from ..report.report_helpers import safe_merge
from openpyxl.styles import Border, Side, Alignment

def force_car_header_merges(ws, start_row):
    """Merges for the top section (Rows 3-5) with seamless 'Closed Box' styling."""
    thin = Side(border_style="thin", color="000000")
    
    # 1. STYLE: Top Box (Row 3 - Label) - No Bottom Border
    top_border = Border(top=thin, left=thin, right=thin, bottom=None)
    safe_merge(ws, start_row, 1, start_row, 7)
    for col in range(1, 8):
        ws.cell(row=start_row, column=col).border = top_border
    
    # 2. STYLE: Bottom Box (Row 4 - Input) - No Top Border
    bottom_border = Border(top=None, left=thin, right=thin, bottom=thin)
    safe_merge(ws, start_row + 1, 1, start_row + 1, 7)
    for col in range(1, 8):
        ws.cell(row=start_row + 1, column=col).border = bottom_border
        # Ensure text wraps inside the description area
        ws.cell(row=start_row + 1, column=col).alignment = Alignment(wrap_text=True, vertical='top')

    # 3. Sub-headers (Row 5 - Static Labels)
    full_border = Border(top=thin, left=thin, right=thin, bottom=thin)
    
    # Photos A:D
    safe_merge(ws, start_row + 2, 1, start_row + 2, 4)
    for col in range(1, 5):
        ws.cell(row=start_row + 2, column=col).border = full_border
        
    # Date E:G
    safe_merge(ws, start_row + 2, 5, start_row + 2, 7)
    for col in range(5, 8):
        ws.cell(row=start_row + 2, column=col).border = full_border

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

def apply_date_joint_style(ws, start_row, end_row, start_col=5, end_col=7):
    """
    Applies consistent borders and alignment to the entire Date Joint box.
    """
    thin = Side(border_style="thin", color="000000")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)
    
    # Apply to every cell in the merged range to ensure borders don't vanish
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            # Only need alignment on the top-left cell, but safe on all
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)