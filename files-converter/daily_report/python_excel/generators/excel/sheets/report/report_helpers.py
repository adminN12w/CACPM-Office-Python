import textwrap
from copy import copy
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from ....common.helpers import to_num
import base64
from openpyxl.drawing.image import Image
from io import BytesIO
from openpyxl.cell.cell import Cell

def safe_merge(ws, start_row, start_col, end_row, end_col):
    """Safely merges cells with terminal logging to catch corruption sources."""
    # 1. Validation: Excel crashes if start is greater than end
    if start_row > end_row or start_col > end_col:
        print(f"!!! CANCELLED MERGE: Invalid Range ({start_row},{start_col}) to ({end_row},{end_col})")
        return

    # 2. Validation: Don't merge a single cell (Excel hates this)
    if start_row == end_row and start_col == end_col:
        return

    # 3. Conflict Resolution
    target_coord = f"{ws.cell(row=start_row, column=start_col).coordinate}:{ws.cell(row=end_row, column=end_col).coordinate}"
    
    for m_range in list(ws.merged_cells.ranges):
        if (m_range.min_row <= end_row and m_range.max_row >= start_row and
            m_range.min_col <= end_col and m_range.max_col >= start_col):
            try:
                ws.unmerge_cells(range_string=m_range.coord)
                # print(f"CLEARED Conflict: {m_range.coord} removed to allow {target_coord}")
            except:
                continue

    # 4. Perform Merge
    try:
        ws.merge_cells(start_row=start_row, start_column=start_col, 
                       end_row=end_row, end_column=end_col)
    except Exception as e:
        print(f"FAILED to merge {target_coord}: {e}")

def write_wrapped_rows(ws, start_row, col, text, width=80):
    if not text: return 0

    paragraphs = str(text).splitlines()
    all_lines = []
    for p in paragraphs:
        if p.strip():
            # Adding break_long_words ensures nothing pushes past the margin
            wrapped = textwrap.wrap(p, width=width, break_long_words=True)
            all_lines.extend(wrapped)
        else:
            all_lines.append("") 

    for i, line in enumerate(all_lines):
        ws.cell(row=start_row + i, column=col).value = line
    
    return len(all_lines)

def insert_dynamic_rows(ws, start_row, base_rows, data_length, buffer_rows=1):
    """
    Calculates shift, inserts rows if needed, and returns the 
    starting row for the NEXT section.
    """
    needed_rows = max(base_rows, data_length)
    shift = max(0, needed_rows - base_rows)
    
    if shift > 0:
        # Insert rows before the section ends to push everything down
        ws.insert_rows(start_row + base_rows, amount=shift)
        
    # Returns where the NEXT section should start
    # (Current start + rows we used + any gap/buffer)
    return start_row + needed_rows + buffer_rows, shift

def get_wrap_count(text, width=90):
    if not text: return 0
    lines = []
    for p in str(text).splitlines():
        wrapped = textwrap.wrap(p.strip(), width=width) or [""]
        lines.extend(wrapped)
    return len(lines)

def unmerge_range(ws, start_row, end_row):
    """Unmerge any merged ranges that overlap [start_row, end_row] in a single pass."""
    for m_range in list(ws.merged_cells.ranges):
        if m_range.min_row <= end_row and m_range.max_row >= start_row:
            try:
                ws.unmerge_cells(range_string=m_range.coord)
            except:
                continue


def unmerge_rows(ws, target_rows):
    """Unmerge all cells in specified rows by delegating to unmerge_range with contiguous ranges."""
    if not target_rows:
        return
    rows = sorted(set(target_rows))
    # Consolidate contiguous blocks to minimize calls
    start = prev = rows[0]
    ranges = []
    for r in rows[1:]:
        if r == prev + 1:
            prev = r
        else:
            ranges.append((start, prev))
            start = prev = r
    ranges.append((start, prev))

    for s, e in ranges:
        unmerge_range(ws, s, e)

def create_standard_border():
    """Create standard thin border"""
    thin_side = Side(style='thin')
    return Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

def apply_standard_cell_style(cell, font_size=10, bold=False, center=True, white_fill=False, fill_color="000000", font_color="000000"):
    """Apply standard cell styling"""
    cell.font = Font(name="Arial", size=font_size, bold=bold, color=font_color)
    if center:
        cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = create_standard_border()
    if white_fill:
        cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    else:
        cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")

def apply_number_format(cell, format_string='#,##0;(#,##0);"-"'):
    """Apply number formatting with center alignment"""
    if cell.value is None or cell.value == "":
        cell.number_format = 'General' # Keeps it totally invisible
    else:
        cell.number_format = format_string
        cell.alignment = Alignment(horizontal='center', vertical='center')

def fill_team_data_row(ws, row_idx, team_data, start_col, prev_col, today_col, accum_col):
    """Fill data for a single team row - Smart Version"""
    
    # 1. Check if we actually have data for this side
    description = team_data.get('description', '')
    has_data = description != '' # True if there is a name/title
    
    # 2. Description cell
    desc_cell = ws.cell(row=row_idx, column=start_col)
    desc_cell.value = description
    desc_cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    
    # 3. Numeric data (Only fill if has_data is True)
    if has_data:
        ws.cell(row=row_idx, column=prev_col).value = to_num(team_data.get('prev', 0))
        ws.cell(row=row_idx, column=today_col).value = to_num(team_data.get('today', 0))
        # Formulas (using your chr logic)
        ws.cell(row=row_idx, column=accum_col).value = f"={chr(64+prev_col)}{row_idx}+{chr(64+today_col)}{row_idx}"
    else:
        # If no data, keep cells empty so number format doesn't trigger a dash
        ws.cell(row=row_idx, column=prev_col).value = None
        ws.cell(row=row_idx, column=today_col).value = None
        ws.cell(row=row_idx, column=accum_col).value = None
    
    # 4. Apply formatting (Centered Dash Format)
    # We use the specific string to ensure perfect centering
    dash_format = '#,##0;(#,##0);"-";@'
    
    for col in [prev_col, today_col, accum_col]:
        cell = ws.cell(row=row_idx, column=col)
        cell.number_format = dash_format
        cell.alignment = Alignment(horizontal='center', vertical='center')

def apply_borders_to_range(ws, start_row, end_row, start_col, end_col):
    """Apply borders to a range of cells"""
    border = create_standard_border()
    for r_idx in range(start_row, end_row + 1):
        for c_idx in range(start_col, end_col + 1):
            ws.cell(row=r_idx, column=c_idx).border = border

def fill_material_machinery_data_row(ws, row_idx, mat_data, mach_data):
    dash_format = '#,##0;(#,##0);"-";@'

    # --- 1. MATERIALS SIDE ---
    # Only fill numbers if there is at least a description or unit
    has_mat = any([mat_data.get('description'), mat_data.get('unit')])
    
    ws.cell(row=row_idx, column=2).value = mat_data.get('description', '')
    ws.cell(row=row_idx, column=3).value = mat_data.get('unit', '')
    
    # If no data exists for this side, keep it None (Blank)
    # Otherwise, use to_num which results in a 0 (Dash)
    ws.cell(row=row_idx, column=4).value = to_num(mat_data.get('prev')) if has_mat else None
    ws.cell(row=row_idx, column=5).value = to_num(mat_data.get('today')) if has_mat else None
    ws.cell(row=row_idx, column=6).value = f"=D{row_idx}+E{row_idx}" if has_mat else None

    # --- 2. MACHINERY SIDE ---
    has_mach = any([mach_data.get('description'), mach_data.get('unit')])
    
    ws.cell(row=row_idx, column=7).value = mach_data.get('description', '')
    ws.cell(row=row_idx, column=8).value = mach_data.get('unit', '')
    
    ws.cell(row=row_idx, column=9).value = to_num(mach_data.get('prev')) if has_mach else None
    ws.cell(row=row_idx, column=10).value = to_num(mach_data.get('today')) if has_mach else None
    ws.cell(row=row_idx, column=11).value = f"=I{row_idx}+J{row_idx}" if has_mach else None

    # --- 3. APPLY FORMATS ---
    for col in [4, 5, 6, 9, 10, 11]:
        cell = ws.cell(row=row_idx, column=col)
        cell.number_format = dash_format
        cell.alignment = Alignment(horizontal='center', vertical='center')

def style_footer_row(ws, footer_row):
    """Style the footer row with blue background and borders"""
    footer_fill = PatternFill(start_color="657C9C", end_color="657C9C", fill_type="solid")
    
    for col in range(2, 12):
        cell = ws.cell(row=footer_row, column=col)
        cell.value = None
        cell.fill = footer_fill
        cell.border = create_standard_border()
    
    safe_merge(ws, footer_row, 2, footer_row, 11)
    ws.row_dimensions[footer_row].height = 15

def style_material_machinery_headers(ws, header_row, sub_header_row):
    """Style the materials/machinery section headers"""
    # Blue header styling
    header_fill = PatternFill(start_color="657C9C", end_color="657C9C", fill_type="solid")
    white_font_bold = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    label_font_small = Font(name="Arial", size=10, bold=False, color="000000")
    
    # Style main header row
    for col in range(2, 12):
        cell = ws.cell(row=header_row, column=col)
        cell.fill = header_fill
        cell.font = white_font_bold
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = create_standard_border()
    
    # Style sub header row
    labels = ["Description", "Unit", "Up to Previous", "Today", "Accumulated", 
              "Description", "Unit", "Up to Previous", "Today", "Accumulated"]
    
    for i, col in enumerate(range(2, 12)):
        cell = ws.cell(row=sub_header_row, column=col)
        cell.value = labels[i]
        cell.font = label_font_small
        cell.fill = PatternFill(fill_type=None)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = create_standard_border()

def _add_logo_to_sheet(ws, logo_data, position, logo_name):
    """Helper function to add logo to worksheet"""
    try:
        # Handle both base64 and local paths
        if logo_data.startswith('data:image'):
            # Base64 handling (existing code)
            header, encoded = logo_data.split(',', 1)
            image_bytes = base64.b64decode(encoded)
        else:
            # Local file path handling
            with open(logo_data, 'rb') as f:
                image_bytes = f.read()
        
        img = Image(BytesIO(image_bytes))
        
        # Handle positioning
        if position == "koica_end_K1":
            from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, XDRPositiveSize2D
            from openpyxl.utils.units import pixels_to_EMU
            
            # 1. Pixel Math for alignment
            col_widths = {'J': 8.43, 'K': 12.71}
            col_widths_pixels = {col: width * 7.4 for col, width in col_widths.items()}
            total_target_width = col_widths_pixels['J'] + col_widths_pixels['K']
            
            # 2. Calculate Offset (How much to nudge it right)
            offset_pixels = total_target_width - img.width
            offset_emus = pixels_to_EMU(offset_pixels)
            
            # 3. Define the size (Extent) of the image in EMUs
            size = XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height))
            
            # 4. Create the Marker (Column 9 is J)
            # We anchor at J1 (row 0) and nudge it right by offset_emus
            marker = AnchorMarker(col=9, colOff=offset_emus, row=0, rowOff=0)
            
            # 5. Create the Anchor object
            img.anchor = OneCellAnchor(_from=marker, ext=size)
            
            print(f"🎯 KOICA: Anchored to J1 with {offset_pixels}px offset to hit end of K1")
            
        elif position == "B1":
            # Simple left align
            img.anchor = "B1"
        else:
            img.anchor = position
            
        ws.add_image(img)
        return True
        
    except Exception as e:
        print(f"❌ Error adding {logo_name} logo: {e}")
        return False

def remove_static_logo(ws, anchor_string, anchor_col):
    """Extracted logo removal logic"""
    if not hasattr(ws, '_images'):
        return 0
    
    new_images = []
    for img in ws._images:
        try:
            is_target = (img.anchor == anchor_string) or \
                      (hasattr(img.anchor, '_from') and img.anchor._from.col == anchor_col)
            if not is_target:
                new_images.append(img)
        except:
            new_images.append(img)
    
    ws._images = new_images
    return len(new_images)

def set_conditional_cell(ws, cell_ref, value, alignment='left'):
    """Set cell value with conditional check and alignment"""
    if value:
        cell = ws[cell_ref]
        cell.value = value
        cell.alignment = Alignment(horizontal=alignment, vertical='center')

def style_activity_row(ws, row, start_col=2, end_col=11):
    """Style activity row with consistent formatting"""
    std_border = create_standard_border()
    std_alignment = Alignment(horizontal='left', vertical='center', wrap_text=False, indent=1)
    std_font = Font(name="Arial", size=10)
    
    ws.row_dimensions[row].height = 16.5
    
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.alignment = std_alignment
        cell.font = std_font
        cell.border = std_border

def merge_activity_columns(ws, row):
    """Merge activity columns for a single row"""
    safe_merge(ws, row, 2, row, 6)   # Left (B:F)
    safe_merge(ws, row, 7, row, 11)  # Right (G:K)

def ensure_standard_cell(ws, row, col):
    """Ensure cell is standard Cell, not MergedCell"""
    cell = ws.cell(row=row, column=col)
    if not isinstance(cell, Cell):
        ws._cells[(row, col)] = Cell(ws, row=row, column=col)
        cell = ws.cell(row=row, column=col)
    return cell

def style_label_row(ws, row, labels, start_col=2):
    """Style label row with consistent formatting"""
    for i, col in enumerate(range(start_col, start_col + len(labels))):
        cell = ws.cell(row=row, column=col)
        cell.value = labels[i]
        apply_standard_cell_style(cell, font_size=10, bold=False, center=True, white_fill=True)

def style_header_row(ws, row, start_col=2, end_col=11, fill_color="657C9C", font_color="FFFFFF", font_size=11):
    """Style header row with consistent formatting"""
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        apply_standard_cell_style(cell, font_size=font_size, bold=True, center=True, white_fill=False, fill_color=fill_color, font_color=font_color)

def style_material_data_row(ws, row, start_col=2, end_col=11):
    """Style material/machinery data rows with consistent formatting"""
    for col in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col)
        apply_standard_cell_style(cell, font_size=10, bold=False, center=True, white_fill=True)
        cell.border = create_standard_border()
        
        # Custom alignment logic
        if col in [2, 7]:  # Description columns
            cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        else:  # All other columns
            cell.alignment = Alignment(horizontal='center', vertical='center')