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
from .site_ref_helpers import prepare_entry_block, write_footers

def fill_site_reference_sheet(ws, reference_entries, site_title="PHOTO REFERENCE"):

    """Fill the Site Reference sheet with Site Reference sections"""

    # 1. Header setup
    write_to_merged_safe(ws, 3, 2, f"◙ {site_title}")
    ws.cell(row=3, column=1).alignment = Alignment(horizontal='center', vertical='center')

    current_row = ENTRY_BLOCK_START - 1 # Row 5 instead of 6
    last_section = None
    image_cache = {}
    entries_on_current_page = 0 

    for entry in reference_entries:
        current_section = entry.get("section_title")

        # --- CHANGE 1: SECTION HEADER LOGIC ---
        if current_section and current_section != last_section:
            # If we reached 4 entries, break BEFORE printing the next Section Title
            if entries_on_current_page >= 4 and last_section is not None:
                ws.row_breaks.append(Break(id=current_row - 1))
                entries_on_current_page = 0 

            if last_section is not None:
                # CHANGE: Template row is now 4 (was 5)
                copy_row(ws, 4, current_row)
                copy_merged_cells(ws, 4, 4, current_row - 4)
                write_to_merged_safe(ws, current_row, 2, current_section)
                current_row += 1 
            else:
                # First section of the whole document
                write_to_merged_safe(ws, 4, 2, current_section) # CHANGE: First section row is now 4 (was 5)
            
            last_section = current_section

        # --- CHANGE 2: ENTRY BREAK LOGIC ---
        # If an entry (not a section title) is about to be the 5th item, break first
        if entries_on_current_page >= 4:
            ws.row_breaks.append(Break(id=current_row - 1))
            entries_on_current_page = 0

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