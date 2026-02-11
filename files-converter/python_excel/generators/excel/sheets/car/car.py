import math
from ...templates import copy_row, copy_merged_cells
from ...images import process_and_insert_images
from ....common.helpers import write_to_merged_safe
from .car_helpers import (
    force_car_header_merges, 
    force_photo_row_merges, 
    apply_date_joint_style
)
from ..report.report_helpers import safe_merge

def fill_car_sheet(ws, car_data):
    """
    Fills a CAR sheet with a single Header and repeatable 5-row Photo Blocks.
    Each block contains a Deadline header and two side-by-side photo slots.
    
    Expected data structure: 
    {
        'photo_groups': [{'images': [img1, img2], 'date': '...', 'footers': [f1, f2]}]
    }
    """
    # 1. Fill Master Header (Row 3 only)
    # Merges A3:F3 and writes the static title
    safe_merge(ws, 3, 1, 3, 6)
    write_to_merged_safe(ws, 3, 1, "PHOTOS OF CAR")
    
    photo_groups = car_data.get("photo_groups", [])
    current_row = 4  # Repeatable blocks start at Row 4
    image_cache = {}

    for i, group in enumerate(photo_groups):
        # 2. Stamp Photo Block (Rows 4-8 from Template)
        # We copy if i > 0 because Row 4-8 already exists in the template
        if i > 0:
            # Copy styles/values for the 5-row block
            for r in range(4, 9):
                copy_row(ws, r, current_row + (r - 4))
            
            # Copy merged ranges (A:F for deadline, A:C & D:F for footer merges)
            copy_merged_cells(ws, 4, 8, current_row - 4)

        # 3. Data Extraction (2 items per group)
        this_date = str(group.get('date', 'N/A'))
        images = group.get("images", [])
        footers = group.get("footers", [])

        # --- Row 4: Deadline (Merged A-F) ---
        write_to_merged_safe(ws, current_row, 1, f"Deadline: {this_date}")

        # --- Row 5 & 6: Slot 1 - LEFT (Col B / 2) ---
        if len(footers) > 0:
            # Style (Text Wrap) is inherited from Template Row 5
            ws.cell(row=current_row + 1, column=2).value = footers[0]
        
        if len(images) > 0:
            # Insert first image into Column B
            process_and_insert_images(ws, {"images": [images[0]]}, image_cache, current_row + 2, [2])

        # --- Row 5 & 6: Slot 2 - RIGHT (Col E / 5) ---
        # Only fill if the second data point exists in the arrays
        if len(images) > 1:
            if len(footers) > 1:
                ws.cell(row=current_row + 1, column=5).value = footers[1]
            
            # Insert second image into Column E
            process_and_insert_images(ws, {"images": [images[1]]}, image_cache, current_row + 2, [5])

        # Force the structural footer merges for the current block
        footer_row = current_row + 4
        safe_merge(ws, footer_row, 1, footer_row, 3) # Merges A to C
        ws.cell(row=footer_row, column=1).value = "Before Correction"

        safe_merge(ws, footer_row, 4, footer_row, 6) # Merges D to F
        ws.cell(row=footer_row, column=4).value = "After Correction"

        # 4. Move cursor to the start of the next 5-row block
        current_row += 5 

    return current_row