from datetime import datetime
from openpyxl.styles import Font, Alignment, PatternFill
from ...common.helpers import to_num
from copy import copy
from ..templates import copy_cell_style
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Border, Side
from .report_helpers import (
    write_wrapped_rows, 
    get_wrap_count, 
    insert_dynamic_rows, 
    unmerge_rows,
    unmerge_range,
    create_standard_border,
    apply_standard_cell_style,
    apply_number_format,
    fill_team_data_row,
    apply_borders_to_range,
    fill_material_machinery_data_row,
    style_footer_row,
    style_material_machinery_headers,
    safe_merge
)

def fill_report_header(ws, data):
    # We are switching from "B" to "A" because "B" is a read-only MergedCell
    
    # Project Name (B7)
    ws["B7"].value = f"Project Name : {data.get('projectName', '')}"

    # Weather (B8)
    weather_am = data.get('weatherAM', "")
    weather_pm = data.get('weatherPM', "")
    ws["B8"].value = f"Weather          : AM {weather_am}  |  PM {weather_pm}"

    # Temperature (B9)
    temp_am = f"{data.get('tempAM')}°C" if data.get('tempAM') else ""
    temp_pm = f"{data.get('tempPM')}°C" if data.get('tempPM') else ""
    ws["B9"].value = f"Temperature  : AM {temp_am}    |  PM {temp_pm}"

    # Date (I9) - Usually not merged with H, so I9 should be fine
    report_date = data.get('reportDate')
    if report_date:
        try:
            dt_str = str(report_date).replace('Z', '')
            dt = datetime.fromisoformat(dt_str)
            cell = ws["I9"]
            cell.value = dt
            
            # Apply the exact format from your template
            # The [$-F800] ensures it follows the system's "Long Date" style
            cell.number_format = '[$-F800]dddd, mmmm dd, yyyy'
            
            # Since "Wednesday, September 25, 2026" is very long, 
            # make sure it aligns to the left so it doesn't hide behind other cells
            cell.alignment = Alignment(horizontal='right', vertical='center')
            
        except Exception as e:
            print(f"Date Error: {e}")
            ws["I9"].value = report_date

def fill_activities(ws, data, start_row=11): # Use start_row
    width_limit = 80
    count_today = get_wrap_count(data.get('activityToday', ''), width=width_limit)
    count_next = get_wrap_count(data.get('workPlanNextDay', ''), width=width_limit)

    # Template capacity is 10 rows (Rows 12 to 21)
    CAPACITY = 10
    needed_rows = max(CAPACITY, count_today, count_next)
    shift = max(0, needed_rows - CAPACITY)

    # --- STEP 2: PREPARE SPACE ---
    if shift > 0:
        ws.insert_rows(start_row + 1 + CAPACITY, amount=shift)

    # --- STEP 3: THE SPILLER WRITE ---
    n_today = write_wrapped_rows(ws, start_row=start_row + 1, col=2, text=data.get('activityToday', ''), width=width_limit)
    n_next = write_wrapped_rows(ws, start_row=start_row + 1, col=7, text=data.get('workPlanNextDay', ''), width=width_limit)

    # --- STEP 4: REPAIR MERGES & APPLY STYLE (OPTIMIZED) ---
    block_start = start_row + 1
    block_end = block_start + needed_rows - 1

    # Unmerge any merged ranges that intersect our block in a single pass
    unmerge_range(ws, block_start, block_end)

    # Reuse style objects (fewer object creations)
    std_border = create_standard_border()
    std_alignment = Alignment(horizontal='left', vertical='top', wrap_text=False, indent=1)
    std_font = Font(name="Arial", size=10)

    for i in range(needed_rows):
        r = block_start + i

        # Only merge/format sides that have content (reduces merge ops when empty)
        if i < n_today:
            safe_merge(ws, r, 2, r, 6)
        else:
            # Ensure left-side cells are unmerged and cleared
            unmerge_range(ws, r, r)

        if i < n_next:
            safe_merge(ws, r, 7, r, 11)
        else:
            # Ensure right-side cells are unmerged and cleared
            unmerge_range(ws, r, r)

        ws.row_dimensions[r].height = 16.5

        # Only style cells if the corresponding side has content
        for col in range(2, 7):
            if i < n_today:
                cell = ws.cell(row=r, column=col)
                cell.alignment = std_alignment
                cell.font = std_font
                cell.border = std_border
            else:
                # Keep it blank and avoid styling
                continue

        for col in range(7, 12):
            if i < n_next:
                cell = ws.cell(row=r, column=col)
                cell.alignment = std_alignment
                cell.font = std_font
                cell.border = std_border
            else:
                continue

    return shift

def fill_team_tables(ws, data, start_row): 
    mgmt_team = data.get('managementTeam', [])
    work_team = data.get('workingTeam', [])
    
    # CAPACITY: Your template has 6 rows (25-30)
    base_rows = 6
    data_length = max(len(mgmt_team), len(work_team))
    
    # --- STEP 1: CONDITIONAL INSERTION (NO HELPER) ---
    # Only insert if data exceeds the 6 pre-built rows
    if data_length > base_rows:
        shift = data_length - base_rows
        # Insert rows at the end of the block (start_row + base_rows)
        ws.insert_rows(start_row + base_rows, amount=shift)
        needed_rows = data_length
    else:
        shift = 0
        needed_rows = base_rows

    # --- STEP 1.5: DEFINE HEADER ROWS RELATIVELY ---
    # Based on your template: 
    # If data starts at 25, then 24 is SubHeader, 23 is TeamLabel, 22 is MainTitle
    col_header_row = start_row - 1     # Row 24
    team_label_row = start_row - 2     # Row 23
    header_title_row = start_row - 3   # Row 22

    # 1. THE NUCLEAR UNMERGE (Keep this - it's good practice)
    unmerge_rows(ws, [header_title_row, team_label_row, col_header_row])

    # 2. STYLE THE MAIN TITLE (2. MANPOWER / TEAM)
    # Applying White Text and a Dark Fill for visibility
    title_cell = ws.cell(row=header_title_row, column=2)
    title_cell.value = "Resources Employed"
    title_cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF") 
    title_cell.fill = PatternFill(start_color="657C9C", end_color="657C9C", fill_type="solid")
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[header_title_row].height = 20
    safe_merge(ws, header_title_row, 2, header_title_row, 11)

    # 3. STYLE TEAM LABELS (MANAGEMENT / WORKING)
    for col in [2, 7]:
        cell = ws.cell(row=team_label_row, column=col)
        cell.font = Font(name="Arial", size=10, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    ws.cell(row=team_label_row, column=2).value = "Site Management Team"
    ws.cell(row=team_label_row, column=7).value = "Site Working Team"
    safe_merge(ws, team_label_row, 2, team_label_row, 6)
    safe_merge(ws, team_label_row, 7, team_label_row, 11)

    # 4. STYLE COLUMN HEADERS
    col_headers = {
        2: "Description", 4: "Up to Previous", 5: "Today", 6: "Accumulated",
        7: "Description", 9: "Up to Previous", 10: "Today", 11: "Accumulated"
    }

    from openpyxl.cell.cell import MergedCell

    # --- THE CLEAN SLATE ---
    # Instead of unmerging inside the loop, we clear the WHOLE row first.
    # This prevents the 'Second Run' crash you are seeing in the logs.
    unmerge_rows(ws, [col_header_row])

    # Now we loop through the columns
    for col_idx, label in col_headers.items():
        # Force re-fetch to ensure we have a standard 'Cell'
        cell = ws.cell(row=col_header_row, column=col_idx)
        
        # If it's STILL a MergedCell, it's a 'Ghost Merge'. 
        # We handle it by writing to the top-left coordinate of the sheet's internal grid.
        if isinstance(cell, MergedCell):
            # This is the "Nuclear" write: it bypasses the cell object and writes to the coordinate
            ws.cell(row=col_header_row, column=col_idx).value = label
        else:
            cell.value = label

        # Apply styles safely
        apply_standard_cell_style(cell, font_size=10, bold=False, center=True, white_fill=False)

    # ONLY merge AFTER all values are written
    try:
        safe_merge(ws, col_header_row, 2, col_header_row, 3)
        safe_merge(ws, col_header_row, 7, col_header_row, 8)
    except Exception as e:
        print(f"Merge skipped: {e}")

    # 2. STYLE & DATA LOOP
    style_source_row = start_row 
    standard_border = create_standard_border()

    # Precompute source styles for the template row to avoid copying per-data-row
    style_map = {}
    for col in range(2, 12):
        s = ws.cell(row=style_source_row, column=col)
        if s.has_style:
            style_map[col] = (copy(s.font), copy(s.fill), copy(s.alignment), s.number_format)
        else:
            style_map[col] = None

    for i in range(needed_rows):
        r = start_row + i
        ws.row_dimensions[r].height = 18 

        mgmt = mgmt_team[i] if i < len(mgmt_team) else {}
        work = work_team[i] if i < len(work_team) else {}

        # 1. STYLE CLONING & BORDER ENFORCEMENT (fast)
        # Avoid copying styles for empty sides to save expensive style assignments
        mgmt_has = bool(mgmt.get('description', ''))
        work_has = bool(work.get('description', ''))

        for col in range(2, 12):
            target_cell = ws.cell(row=r, column=col)
            s = style_map[col]
            # Only apply style copies if the relevant side has data
            if col <= 6 and mgmt_has:
                if s:
                    target_cell.font = s[0]
                    target_cell.fill = s[1]
            elif col >= 7 and work_has:
                if s:
                    target_cell.font = s[0]
                    target_cell.fill = s[1]
            # Borders still applied to every cell for consistent grid
            target_cell.border = standard_border

        # 2. MERGES (Description B:C and G:H)
        unmerge_rows(ws, [r])
        
        
        safe_merge(ws, r, 2, r, 3) # Description B:C
        safe_merge(ws, r, 7, r, 8) # Description G:H

        # 3. FILL DATA & ALIGNMENT
        fill_team_data_row(ws, r, mgmt, start_col=2, prev_col=4, today_col=5, accum_col=6)
        fill_team_data_row(ws, r, work, start_col=7, prev_col=9, today_col=10, accum_col=11)

        # 5. APPLY NUMBER FORMATTING & CENTER ALIGN FOR NUMBERS
        for col_idx in [4, 5, 6, 9, 10, 11]:
            apply_number_format(ws.cell(row=r, column=col_idx))

    # 3. TOTAL ROW LOGIC
    total_row_idx = start_row + needed_rows
    full_border = create_standard_border()

    # --- FIX 3: FORCE BORDERS ---
    # We use start_row - 1 (SubHeader) to make sure the border is continuous
    apply_borders_to_range(ws, start_row - 1, total_row_idx, 2, 11)

    # --- STEP A: AGGRESSIVE UNMERGE ---
    unmerge_rows(ws, [total_row_idx])

    # --- STEP B: STYLE INDIVIDUAL CELLS (CRASH-PROOF VERSION) ---
    from openpyxl.cell.cell import MergedCell, Cell

    for col in range(2, 12):
        # 1. Get the cell coordinate (e.g., "B31")
        cell_coord = ws.cell(row=total_row_idx, column=col).coordinate
        
        # 2. Check and destroy merges specifically for this coordinate
        unmerge_rows(ws, [total_row_idx])
        
        # 3. IMPORTANT: Re-fetch the cell from the worksheet
        # This turns it from a 'MergedCell' into a standard 'Cell'
        cell = ws.cell(row=total_row_idx, column=col)
        
        # 4. Now it is safe to set the value
        if not isinstance(cell, MergedCell):
            cell.value = None 
            apply_standard_cell_style(cell, font_size=10, bold=True, center=True, white_fill=True)

    # --- STEP C: RE-APPLY THE TOTAL MERGES (B:C and G:H) ---
    safe_merge(ws, total_row_idx, 2, total_row_idx, 3)
    safe_merge(ws, total_row_idx, 7, total_row_idx, 8)

    # --- STEP D: SET THE DATA & LEFT ALIGN "TOTAL" ---
    # Setting Left Alignment with Indent to match your descriptions
    total_label_alignment = Alignment(horizontal='left', vertical='center', indent=1)
    
    cell_total_mgmt = ws.cell(row=total_row_idx, column=2)
    cell_total_mgmt.value = "TOTAL"
    cell_total_mgmt.alignment = total_label_alignment
    
    cell_total_work = ws.cell(row=total_row_idx, column=7)
    cell_total_work.value = "TOTAL"
    cell_total_work.alignment = total_label_alignment
    
    # Formula Map for Summation
    formula_map = {4:'D', 5:'E', 6:'F', 9:'I', 10:'J', 11:'K'}
    for col_idx, col_let in formula_map.items():
        cell = ws.cell(row=total_row_idx, column=col_idx)
        cell.value = f"=SUM({col_let}{start_row}:{col_let}{total_row_idx-1})"
        apply_number_format(cell)

    # FINALLY: Return the shift calculated at the top of fill_team_tables
    return shift

def fill_material_machinery_tables(ws, data, start_row):
    materials = data.get('materials', [])
    machinery = data.get('machinery', [])
    
    header_row = start_row
    sub_header_row = start_row + 1
    data_start_row = start_row + 2 
    
    PRE_BUILT_CAPACITY = 41 
    footer_original_row = start_row + 2 + PRE_BUILT_CAPACITY # This is 75 in template
    
    data_length = max(len(materials), len(machinery))

    # --- DEBUG 1: INPUT DATA ---
    # print(f"\n[DEBUG: MATERIALS SECTION]")
    # print(f"-> Base start_row: {start_row}")
    # print(f"-> Materials count: {len(materials)}")
    # print(f"-> Machinery count: {len(machinery)}")
    
    # If data exceeds 41, we push the footer down.
    if data_length > PRE_BUILT_CAPACITY:
        shift = data_length - PRE_BUILT_CAPACITY
        print(f"-> STATUS: OVERFLOW. Data length {data_length} > Capacity {PRE_BUILT_CAPACITY}.")
        print(f"-> ACTION: Inserting {shift} rows at row {start_row + 2 + PRE_BUILT_CAPACITY}")
        # Insert rows ABOVE the footer
        ws.insert_rows(footer_original_row, amount=shift)
    else:
        shift = 0
        print(f"-> STATUS: WITHIN CAPACITY. Using pre-built template rows.")
    # --- EVERYTHING BELOW WAS BEING IGNORED BEFORE ---
    
    ws.row_dimensions[header_row].height = 20
    
    # 1. Clear existing merges for these rows
    unmerge_rows(ws, [header_row, sub_header_row])

    # --- 1. SETUP STYLES ---
    # Blue background for the Top Header only
    header_fill = PatternFill(start_color="657C9C", end_color="657C9C", fill_type="solid")
    white_font_bold = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    
    # White background with black text for the Label Row
    label_font_small = Font(name="Arial", size=10, bold=False, color="000000")
    thin_border = create_standard_border()

    # --- 2. STYLE THE MAIN BLUE HEADER (Row 1) ---
    ws.row_dimensions[header_row].height = 20
    align_center = Alignment(horizontal='center', vertical='center')
    for col in range(2, 12):
        cell = ws.cell(row=header_row, column=col)
        cell.fill = header_fill
        cell.font = white_font_bold
        cell.alignment = align_center
        cell.border = thin_border

    # Merge the Top Header into two blocks
    safe_merge(ws, header_row, 2, header_row, 6)
    ws.cell(row=header_row, column=2).value = "Materials Deliveries"
    
    safe_merge(ws, header_row, 7, header_row, 11)
    ws.cell(row=header_row, column=7).value = "Machinery & Equipment"

    # --- 3. STYLE THE LABEL ROW (Row 2 - White BG, Black Text) ---
    ws.row_dimensions[sub_header_row].height = 20
    labels = ["Description", "Unit", "Up to Previous", "Today", "Accumulated", 
              "Description", "Unit", "Up to Previous", "Today", "Accumulated"]

    # Clear any merges in the label row so "Unit" isn't hidden
    unmerge_rows(ws, [sub_header_row])

    align_center = Alignment(horizontal='center', vertical='center')
    for i, col in enumerate(range(2, 12)):
        cell = ws.cell(row=sub_header_row, column=col)
        cell.value = labels[i]
        cell.font = label_font_small
        cell.fill = PatternFill(fill_type=None) # Ensure no background color
        cell.alignment = align_center
        cell.border = thin_border

    # 5. DATA FILLING

    # Precompute style for the data template row to avoid copying each iteration
    thin_border = create_standard_border()
    style_map_mat = {}
    for col in range(2, 12):
        s = ws.cell(row=data_start_row, column=col)
        if s.has_style:
            style_map_mat[col] = (copy(s.font), copy(s.fill), copy(s.alignment), s.number_format)
        else:
            style_map_mat[col] = None

    for i in range(data_length):
        r = data_start_row + i 
        ws.row_dimensions[r].height = 18
        
        mat = materials[i] if i < len(materials) else {}
        mach = machinery[i] if i < len(machinery) else {}

        # --- STEP A: UNMERGE TO SHOW UNIT ---
        # This kills any leftover merges from the template in this specific row
        unmerge_rows(ws, [r])

        # --- STEP B: STYLE & BORDER ---
        centered_dash_format = '#,##0;(#,##0);"-"'
        
        for col in range(2, 12):
            cell = ws.cell(row=r, column=col)
            s = style_map_mat[col]
            if s:
                cell.font = s[0]
                cell.fill = s[1]
                # alignment will be set below
            cell.border = thin_border
            
            # --- CUSTOM ALIGNMENT LOGIC (reused objects) ---
            if col in [2, 7]:  # Columns B and G (Descriptions)
                cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
            else:              # All other columns (Unit, Prev, Today, Accum)
                cell.alignment = align_center

        fill_material_machinery_data_row(ws, r, mat, mach)

    # 6. COLOR THE DYNAMIC FOOTER
    # This ensures the footer is exactly 1 row below the last data row
    footer_row = footer_original_row + shift
    print(f"-> FINAL FOOTER ROW: {footer_row}")
    print(f"[DEBUG END]\n")

    # --- 5.5 ADD TOTALS ROW (Dual-Sided like Team Tables) ---
    total_r = footer_row - 1
    
    # Define styles
    total_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    total_font = Font(name="Arial", size=10, bold=True)
    dash_num_format = '#,##0;(#,##0);"-";@'
    left_align_total = Alignment(horizontal='left', vertical='center', indent=1)

    # Clear template merges in this row first
    unmerge_rows(ws, [total_r])

    for col in range(2, 12):
        cell = ws.cell(row=total_r, column=col)
        cell.fill = total_fill
        cell.font = total_font
        cell.border = thin_border
        
        # --- LEFT SIDE (Materials) ---
        if col == 2:
            cell.value = "TOTAL"
            cell.alignment = left_align_total
            # Merge Description and Unit for the label
            safe_merge(ws, total_r, 2, total_r, 3) 
        
        # --- RIGHT SIDE (Machinery) ---
        elif col == 7:
            cell.value = "TOTAL"
            cell.alignment = left_align_total
            # Merge Description and Unit for the label
            safe_merge(ws, total_r, 7, total_r, 8)

        # --- NUMBER COLUMNS ---
        elif col in [4, 5, 6, 9, 10, 11]:
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.number_format = dash_num_format
            
            col_map = {4:'D', 5:'E', 6:'F', 9:'I', 10:'J', 11:'K'}
            L = col_map[col]
            cell.value = f"=SUM({L}{data_start_row}:{L}{total_r - 1})"
        
        else:
            # Ensures any unused cells (like column 8 after unmerge) are styled correctly
            cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # AGGRESSIVE CLEANUP: Kill template merges in this specific row
    unmerge_rows(ws, [total_r])

    style_footer_row(ws, footer_row)

    # --- PRINT & VIEW SETTINGS ---
    
    # 1. Page Break Preview
    ws.sheet_view.view = 'pageBreakPreview'

    # 2. Dynamic Print Area (From B1 to K and our new footer row)
    ws.print_area = f'B1:K{footer_row}'

    # 3. Fit to 1 Page Logic
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # 4. Alignment & Paper Size
    ws.page_setup.horizontalCentered = True
    ws.page_setup.verticalCentered = False 
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    
    # We return the total shift created in THIS section 
    # (used if you had even more sections below this one)
    return shift

def fill_report_sheet(ws, data):
    """Fill the main report sheet with form data using Waterfall Logic"""
    
    # 1. Fill static project info (These rows never move)
    ws['B7'] = f"Project Name : {data.get('projectName', '')}"
    ws['B8'] = f"Weather          : AM {data.get('weatherAM', '')}  |  PM {data.get('weatherPM', '')}"
    ws['B9'] = f"Temperature  : AM {data.get('tempAM', '')}°C    |  PM {data.get('tempPM', '')}°C"
    
    # 2. Fill Activities (Starts at Row 12)
    # This function now returns the 'shift' (how many rows it added)
    act_shift = fill_activities(ws, data)
    
    # 3. Fill Team Tables
    # Originally started at 25. Now starts at 25 + however much activities grew.
    team_start = 25 + act_shift
    team_shift = fill_team_tables(ws, data, start_row=team_start)
    
    # 4. Fill Materials/Machinery
    # Originally started at 32. Now starts at 32 + BOTH previous shifts.
    mat_start = 32 + act_shift + team_shift
    fill_material_machinery_tables(ws, data, start_row=mat_start)