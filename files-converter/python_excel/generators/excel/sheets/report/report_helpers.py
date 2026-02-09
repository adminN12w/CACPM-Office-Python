import textwrap
from copy import copy
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from ....common.helpers import to_num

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

def apply_standard_cell_style(cell, font_size=10, bold=False, center=True, white_fill=False):
    """Apply standard cell styling"""
    cell.font = Font(name="Arial", size=font_size, bold=bold)
    if center:
        cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = create_standard_border()
    if white_fill:
        cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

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