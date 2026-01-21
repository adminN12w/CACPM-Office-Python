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
    Fills a CAR sheet with one Master Description and repeatable Photo Blocks.
    Expected data structure: 
    {
        'description': '...', 
        'photo_groups': [{'images': [], 'date': '', 'footers': []}]
    }
    """
    # 1. Fill Master Header (Row 3-5)
    force_car_header_merges(ws, 3)
    write_to_merged_safe(ws, 4, 1, car_data.get('description', ''))
    
    photo_groups = car_data.get("photo_groups", [])
    current_row = 6 
    image_cache = {}

    # Tracking variables for the "Smart Joint" in Lane 3 (Col E:G)
    last_date = None
    date_start_row = 6

    for i, group in enumerate(photo_groups):
        this_date = str(group.get('date', 'N/A'))

        # 2. Stamp Photo Block (Rows 6-9 from Template)
        if i > 0:
            # First, copy the styles and values for the 4 rows
            for r in range(6, 10):
                copy_row(ws, r, current_row + (r - 6))
            
            # Second, copy all merged ranges for this 4-row block in one go
            # This is much faster and cleaner
            copy_merged_cells(ws, 6, 9, current_row - 6)

        # 3. Apply standard merges for Lane 1 & 2
        # This ensures that even if the template copy missed something, 
        # Lane 1 and 2 are perfectly set for images.
        force_photo_row_merges(ws, current_row)

        # 4. Handle Lane 3: The Smart Joint logic
        if i > 0 and this_date == last_date:
            # Merge from the VERY TOP of the first block in this date group
            safe_merge(ws, date_start_row, 5, current_row + 3, 7)
            apply_date_joint_style(ws, date_start_row, current_row + 3)
        else:
            # Start a new date box at the current padding row
            safe_merge(ws, current_row, 5, current_row + 3, 7)
            write_to_merged_safe(ws, current_row, 5, this_date)
            apply_date_joint_style(ws, current_row, current_row + 3)
            
            # Anchor tracking to the padding row
            date_start_row = current_row
            last_date = this_date

        # 5. Insert Images into Lane 1 (Col 1) and Lane 2 (Col 3)
        images = group.get("images", [])
        process_and_insert_images(ws, {"images": images}, image_cache, current_row + 1, [2, 4])

        # 6. Fill Footers (Row 9, 13, 17...)
        footers = group.get("footers", [])
        for idx, col in enumerate([1, 3]): # Column A and C
            if idx < len(footers):
                write_to_merged_safe(ws, current_row + 3, col, footers[idx])

        # Move cursor to the start of the next 4-row block
        current_row += 4 

    return current_row