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
from .hse_helpers import prepare_entry_block, write_footers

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