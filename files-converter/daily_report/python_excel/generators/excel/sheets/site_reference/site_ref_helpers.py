from ..report.report_helpers import safe_merge
from ....common.helpers import write_to_merged_safe
from ....excel.templates import copy_row, copy_merged_cells

def prepare_entry_block(ws, current_row, template_start, template_end):
    """
    Clones the template structure and FORCES the merges for both lanes.
    """
    # 1. Clone the structure
    if current_row != template_start:
        offset = current_row - template_start
        for r in range(template_start, template_end + 1):
            copy_row(ws, r, current_row + (r - template_start))
        copy_merged_cells(ws, template_start, template_end, offset)
    
    # 2. Define our relative rows based on your 6-9 structure
    # Row 6 is padding, 7 is Image, 8 is padding, 9 is Footer
    img_row = current_row + 1 # Row 7, then 11, etc.
    ftr_row = current_row + 3 # Row 9, then 13, etc.

    # 3. FORCE THE MERGES (The Safety Net)
    # Lane 1 (Col A to B -> 1 to 2)
    safe_merge(ws, img_row, 1, img_row, 2)
    safe_merge(ws, ftr_row, 1, ftr_row, 2)
    
    # Lane 2 (Col C to D -> 3 to 4) 
    # This is the one that was failing at Row 13!
    safe_merge(ws, img_row, 3, img_row, 4)
    safe_merge(ws, ftr_row, 3, ftr_row, 4)

    # 4. Set row height
    ws.row_dimensions[img_row].height = 267

def write_footers(ws, row, entry, footer_columns):
    """
    Writes footer data (like labels or dates) into the 
    pre-merged footer cells in the Excel sheet.
    """
    footers = entry.get("footers", ["", ""])
    for idx, text in enumerate(footers):
        if idx < len(footer_columns):
            # Using the common helper to ensure we don't break merged cells
            write_to_merged_safe(ws, row, footer_columns[idx], text)