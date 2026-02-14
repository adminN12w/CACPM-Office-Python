from ....excel.templates import copy_row, copy_merged_cells
from ....common.helpers import write_to_merged_safe
from openpyxl.styles import Alignment
from ....common.config import (
    ENTRY_BLOCK_START, 
    ENTRY_BLOCK_END, 
    ENTRY_HEIGHT, 
    DATA_COLUMNS, 
    FOOTER_COLUMNS
)
from ...images import process_and_insert_images
from openpyxl.worksheet.pagebreak import Break
from ..report.report_helpers import safe_merge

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

def fill_hse_sheet(ws, reference_entries, hse_title="PHOTO REFERENCE"):
    # 1. Header setup (Rows 1-3)
    write_to_merged_safe(ws, 3, 2, f"◙ {hse_title}")
    ws.cell(row=3, column=1).alignment = Alignment(horizontal='center', vertical='center')

    current_row = ENTRY_BLOCK_START - 1 # Start at Row 5
    last_section = None
    image_cache = {}
    entries_on_current_page = 0 

    for entry in reference_entries:
        current_section = entry.get("section_title")
        section_changed = (current_section and current_section != last_section)

        # --- REFACTORED BREAK & HEADER LOGIC ---
        
        # A. Check for Page Break
        # Trigger if page is full OR if section changed and page is nearly full
        if entries_on_current_page >= 4:
            ws.row_breaks.append(Break(id=current_row - 1))
            entries_on_current_page = 0
            # If the page broke but section DIDN'T change, we need to re-print the current header
            if not section_changed and last_section is not None:
                copy_row(ws, 4, current_row)
                copy_merged_cells(ws, 4, 4, current_row - 4)
                write_to_merged_safe(ws, current_row, 2, f"{current_section} (Continued)")
                current_row += 1

        # B. Handle New Section Header
        if section_changed:
            if last_section is not None:
                copy_row(ws, 4, current_row)
                copy_merged_cells(ws, 4, 4, current_row - 4)
                write_to_merged_safe(ws, current_row, 2, current_section)
                current_row += 1 
            else:
                # First section of the document (Row 4)
                write_to_merged_safe(ws, 4, 2, current_section)
                # We don't increment current_row here because Entry 1 starts at Row 5
            
            last_section = current_section

        # 4. IMAGE BLOCK LOGIC (Remains the same)
        prepare_entry_block(ws, current_row, ENTRY_BLOCK_START - 1, ENTRY_BLOCK_END - 1) # CHANGE: Update template indices to 5-8 (was 6-9)
        process_and_insert_images(ws, entry, image_cache, current_row + 1, DATA_COLUMNS)
        write_footers(ws, current_row + 3, entry, FOOTER_COLUMNS)
        
        current_row += ENTRY_HEIGHT
        entries_on_current_page += 1 

    # Final Setup
    ws.print_title_rows = '1:3' # CHANGE: Print titles now only cover 1 to 3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0