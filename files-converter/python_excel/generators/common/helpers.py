# generators/common/helpers.py
from io import BytesIO
from PIL import Image
import os

def write_to_merged_safe(ws, row, col, value):
    """
    Safely writes a value to a cell that might be part of a merged range.
    Openpyxl requires writing to the top-left cell of a merge to display correctly.
    """
    for merged in ws.merged_cells.ranges:
        if (
            merged.min_row <= row <= merged.max_row
            and merged.min_col <= col <= merged.max_col
        ):
            # Write to the absolute top-left coordinate of the merge
            ws.cell(row=merged.min_row, column=merged.min_col).value = value
            return
            
    # If not merged, write normally
    ws.cell(row=row, column=col).value = value

def get_image_from_path(file_path):
    """
    Reads an image from a local path or HTTP(S) URL.
    Supports the new flow where files may be served directly
    from an API instead of a local 'uploads' folder.
    """
    if not file_path:
        return None

    # Remote URL
    if isinstance(file_path, str) and file_path.startswith(("http://", "https://")):
        try:
            import urllib.request

            with urllib.request.urlopen(file_path) as response:
                return response.read()
        except Exception:
            return None

    # Local file
    if os.path.exists(file_path):
        with open(file_path, 'rb') as f:
            return f.read()

    return None

def to_num(value):
    """
    Safely converts a value to a float. 
    Equivalent to the Node.js 'safeNumber' logic.
    """
    try:
        if value is None or value == "":
            return 0.0
        return float(value)
    except (ValueError, TypeError):
        return 0.0