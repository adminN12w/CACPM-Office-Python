from datetime import datetime
from openpyxl.styles import Font, Alignment, PatternFill
from copy import copy
from .report_helpers import (
    write_wrapped_rows, 
    get_wrap_count, 
    unmerge_rows,
    unmerge_range,
    create_standard_border,
    apply_standard_cell_style,
    apply_number_format,
    fill_team_data_row,
    apply_borders_to_range,
    fill_material_machinery_data_row,
    style_footer_row,
    safe_merge,
    _add_logo_to_sheet,
    remove_static_logo,
    set_conditional_cell,
    insert_dynamic_rows,
    style_activity_row,
    merge_activity_columns,
    ensure_standard_cell,
    style_label_row,
    style_header_row, 
    style_material_data_row,
)
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.cell.cell import Cell, MergedCell 

def fill_report_header(ws, data):
    # print("=== PROCESSING DYNAMIC LOGOS ===")
    
    logos = data.get('logos', {})
    cacpm_logo = logos.get('cacpm')
    koica_logo = logos.get('koica')

    # Static Logo Removal
    if logos.get('cacpm'):
        count = remove_static_logo(ws, 'B1', 1)
        print(f"🗑️ Removed CACPM static logo. Images remaining: {count}")

    if logos.get('koica'):
        count = remove_static_logo(ws, 'koica_end_K1', 8)
        print(f"🔍 Removed KOICA static logo. Images remaining: {count}")

    # print(f"📊 Starting logo addition. CACPM: {'Yes' if cacpm_logo else 'No'}, KOICA: {'Yes' if koica_logo else 'No'}")
    # Add the logos
    if cacpm_logo:
        # _add_logo_to_sheet(ws, cacpm_logo, 'B1', "CACPM")
        if _add_logo_to_sheet(ws, cacpm_logo, 'B1', "CACPM"):
            print("✅ Added CACPM logo at B1")
            
    if koica_logo:
        # _add_logo_to_sheet(ws, koica_logo, 'koica_end_K1', "KOICA")
        if _add_logo_to_sheet(ws, koica_logo, 'koica_end_K1', "KOICA"):
            print("✅ Added KOICA logo at K1")
    # We are switching from "B" to "A" because "B" is a read-only MergedCell
    
    # Project Name (B7)
    set_conditional_cell(ws, "B7", f"Project Name : {data.get('projectName', '')}")

    # Weather (B8)
    weather_am = data.get('weatherAM', "")
    weather_pm = data.get('weatherPM', "")
    set_conditional_cell(ws, "B8", f"Weather          : AM {weather_am}  |  PM {weather_pm}")

    # Temperature (B9)
    temp_am = f"{data.get('tempAM')}°C" if data.get('tempAM') else ""
    temp_pm = f"{data.get('tempPM')}°C" if data.get('tempPM') else ""
    set_conditional_cell(ws, "B9", f"Temperature  : AM {temp_am}    |  PM {temp_pm}")

    # Location (B10)
    set_conditional_cell(ws, "B10", f"Location : {data.get('location', '')}")
    
    # Created By (K8)  
    set_conditional_cell(ws, "K8", f"Created By : {data.get('createdBy', '')}", alignment='right')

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

    # Calculate required rows and prepare space
    needed_rows = max(2, count_today, count_next)

    # Clear existing merges before inserting new rows
    block_start = start_row + 1
    block_end = block_start + needed_rows - 1
    unmerge_range(ws, block_start, block_end)

    # Insert dynamic rows if needed
    next_start_row, shift = insert_dynamic_rows(
        ws, start_row + 1, 2, max(count_today, count_next)
    )

    # Write wrapped text content to both columns
    n_today = write_wrapped_rows(ws, start_row=start_row + 1, col=2, text=data.get('activityToday', ''), width=width_limit)
    n_next = write_wrapped_rows(ws, start_row=start_row + 1, col=7, text=data.get('workPlanNextDay', ''), width=width_limit)

    # Apply consistent styling and merging to all activity rows
    for i in range(needed_rows):
        r = start_row + 1 + i

        # Apply borders, fonts, alignment
        style_activity_row(ws, r)
        # Merge left (B:F) and right (G:K) columns
        merge_activity_columns(ws, r)

    return shift

def fill_team_tables(ws, data, start_row): 
    mgmt_team_title = data.get('firstSectionTitle', 'Management Team')
    work_team_title = data.get('secondSectionTitle', 'Site Team')
    mgmt_team = data.get('managementTeam', [])
    work_team_interior = data.get('workingTeamInterior', [])
    work_team_mep = data.get('workingTeamMEP', [])
    
    # CAPACITY: Your template has 6 rows (25-30)
    base_rows = 6
    # The left side needs: Max(Default 3 slots, Actual Mgmt count) + 1 (Header) + len(mep)
    mgmt_slots = max(3, len(mgmt_team)) 
    left_side_total = mgmt_slots + 1 + len(work_team_mep)
    right_side_total = len(work_team_interior)

    data_length = max(left_side_total, right_side_total)
    # This ensures that if mgmt_team is 4, data_length increases and shift triggers.

    # Only insert if data exceeds the 6 pre-built rows
    next_start_row, shift = insert_dynamic_rows(
        ws, start_row, base_rows, data_length
    )
    needed_rows = max(base_rows, data_length)

    # Define header row positions relative to start_row
    col_header_row = start_row - 2     # Row 23
    team_label_row = start_row - 1     # Row 24
    header_title_row = start_row - 3   # Row 22

    # Clear existing merges from header rows
    unmerge_rows(ws, [header_title_row, team_label_row, col_header_row])

    # STYLE THE MAIN TITLE ( MANPOWER )
    # Applying White Text and a Dark Fill for visibility
    title_cell = ws.cell(row=header_title_row, column=2)
    title_cell.value = "Manpower"
    apply_standard_cell_style(title_cell, font_size=10, bold=True, center=True, white_fill=False, fill_color="657C9C", font_color="FFFFFF")
    ws.row_dimensions[header_title_row].height = 20
    safe_merge(ws, header_title_row, 2, header_title_row, 11)

    # STYLE TEAM LABELS (MANAGEMENT / SITE)
    for col in [2, 7]:
        cell = ws.cell(row=team_label_row, column=col)
        apply_standard_cell_style(cell, font_size=10, bold=True, center=True, white_fill=True)
    
    ws.cell(row=team_label_row, column=2).value = mgmt_team_title
    ws.cell(row=team_label_row, column=7).value = work_team_title
    safe_merge(ws, team_label_row, 2, team_label_row, 6)
    safe_merge(ws, team_label_row, 7, team_label_row, 11)

    # STYLE COLUMN HEADERS
    col_headers = {
        2: "Description", 4: "Up to Previous", 5: "Today", 6: "Accumulated",
        7: "Description", 9: "Up to Previous", 10: "Today", 11: "Accumulated"
    }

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
        apply_standard_cell_style(cell, font_size=10, bold=False, center=True, white_fill=True)

    # ONLY merge AFTER all values are written
    try:
        safe_merge(ws, col_header_row, 2, col_header_row, 3)
        safe_merge(ws, col_header_row, 7, col_header_row, 8)
    except Exception as e:
        print(f"Merge skipped: {e}")

    # STYLE & DATA LOOP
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
        
        # 1. THE CLEANER: 
        # Before we do ANYTHING, we check if this row has any merges 
        # inherited from the template's old 'Hybrid' or 'Total' rows.
        unmerge_rows(ws, [r])

        # HYBRID ROW LOGIC: Check for row 20 (MEP header)
        # MEP Header is at Row 20 (start+3) OR immediately after Mgmt, whichever is lower
        mep_header_row = start_row + max(3, len(mgmt_team))
        if r < mep_header_row:
            # Management data (rows 1-3)
            mgmt_idx = r - start_row
            mgmt = mgmt_team[mgmt_idx] if mgmt_idx < len(mgmt_team) else {}
            work_idx = r - start_row
            work = work_team_interior[work_idx] if work_idx < len(work_team_interior) else {}
        elif r == mep_header_row:
            # MEP header row
            mgmt = {}  # No management data
            work_idx = r - start_row
            work = work_team_interior[work_idx] if work_idx < len(work_team_interior) else {}
        else:
            # --- 1. Pull from the MEP list, NOT the Management list ---
            # r - mep_header_row - 1 resets the index to 0 for the first row after the header
            mep_idx = r - mep_header_row - 1 
            mgmt = work_team_mep[mep_idx] if mep_idx < len(work_team_mep) else {}
            
            # --- 2. Interior continues its separate count ---
            work_idx = r - start_row
            work = work_team_interior[work_idx] if work_idx < len(work_team_interior) else {}
        
        # STYLE CLONING & BORDER ENFORCEMENT (fast)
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

        # --- THE CLEANER ---
        # Nukes any ghost merges from the template (Total rows, etc.)
        for merged_range in list(ws.merged_cells.ranges):
            if r >= merged_range.min_row and r <= merged_range.max_row:
                ws.unmerge_cells(str(merged_range))
        
        # Standard row-level unmerge for safety
        unmerge_rows(ws, [r])

        # --- RENDER BRANCH ---
        if r == mep_header_row:
            # MEP HEADER MODE (The "Hybrid" Row)
            
            # Left Side (B:F): One big header title
            mep_cell = ws.cell(row=r, column=2)
            mep_cell.value = "MEP Team"
            mep_cell.font = Font(name="Arial", size=10, bold=True)
            mep_cell.alignment = Alignment(horizontal='center', vertical='center')
            safe_merge(ws, r, 2, r, 6) # Merge B:F
            
            # Right Side (G:K): Normal Interior worker data
            fill_team_data_row(ws, r, work, start_col=7, prev_col=9, today_col=10, accum_col=11)
            safe_merge(ws, r, 7, r, 8) # Merge G:H for description
            
        else:
            # --- NORMAL DATA MODE ---
            
            # THE "GHOST BUSTER": Force-convert MergedCells to standard Cells
            # We do this for the columns fill_team_data_row is about to touch
            for col_idx in [2, 4, 5, 6, 7, 9, 10, 11]:
                ensure_standard_cell(ws, r, col_idx) # Convert MergedCell to Cell
            
            # Now it is GUARANTEED safe to call these
            fill_team_data_row(ws, r, mgmt, start_col=2, prev_col=4, today_col=5, accum_col=6)
            safe_merge(ws, r, 2, r, 3) 
            
            fill_team_data_row(ws, r, work, start_col=7, prev_col=9, today_col=10, accum_col=11)
            safe_merge(ws, r, 7, r, 8)

        # --- SELECTIVE FORMATTING ---
        # We skip columns 4, 5, 6 on the header row because they are hidden under the B:F merge
        target_cols = [9, 10, 11] if r == mep_header_row else [4, 5, 6, 9, 10, 11]
        for col_idx in target_cols:
            apply_number_format(ws.cell(row=r, column=col_idx))

    # 3. TOTAL ROW LOGIC
    total_row_idx = start_row + needed_rows
    full_border = create_standard_border()

    # --- FORCE BORDERS ---
    # We use start_row - 1 (SubHeader) to make sure the border is continuous
    apply_borders_to_range(ws, start_row - 1, total_row_idx, 2, 11)

    # --- AGGRESSIVE UNMERGE ---
    unmerge_rows(ws, [total_row_idx])

    # --- STYLE INDIVIDUAL CELLS (CRASH-PROOF VERSION) ---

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

    # --- RE-APPLY THE TOTAL MERGES (B:C and G:H) ---
    safe_merge(ws, total_row_idx, 2, total_row_idx, 3)
    safe_merge(ws, total_row_idx, 7, total_row_idx, 8)

    # --- SET THE DATA & LEFT ALIGN "TOTAL" ---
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
    
    # Fixed Floor Constraint
    TARGET_TOTAL_ROW = 73
    REQUIRED_CAPACITY = TARGET_TOTAL_ROW - data_start_row

    actual_data_count = max(len(materials), len(machinery))
    loop_range = max(actual_data_count, REQUIRED_CAPACITY)

    # Template Anchor Correction - original footer at Row 43
    original_footer_row = 43
    if actual_data_count > REQUIRED_CAPACITY:
        next_start_row, shift = insert_dynamic_rows(
            ws, original_footer_row, REQUIRED_CAPACITY, actual_data_count
        )
    else:
        shift = 0
        next_start_row = data_start_row + loop_range
    
    # 1. Clear existing merges for these rows
    unmerge_rows(ws, [header_row, sub_header_row])

    ws.row_dimensions[header_row].height = 20
    style_header_row(ws, header_row)

    # Merge the Top Header into two blocks
    safe_merge(ws, header_row, 2, header_row, 6)
    ws.cell(row=header_row, column=2).value = "Materials"
    
    safe_merge(ws, header_row, 7, header_row, 11)
    ws.cell(row=header_row, column=7).value = "Equipment"

    # --- 3. STYLE THE LABEL ROW (Row 2 - White BG, Black Text) ---
    ws.row_dimensions[sub_header_row].height = 20
    labels = ["Description", "Unit", "Up to Previous", "Today", "Accumulated", 
              "Description", "Unit", "Up to Previous", "Today", "Accumulated"]

    # Clear any merges in the label row so "Unit" isn't hidden
    unmerge_rows(ws, [sub_header_row])

    style_label_row(ws, sub_header_row, labels)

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

    for i in range(loop_range):  # Use loop_range instead of data_length
        r = data_start_row + i 
        ws.row_dimensions[r].height = 18
        
        # Style enforcement - always style the row
        style_material_data_row(ws, r)
        
        # Only fill data if it exists
        if i < len(materials) or i < len(machinery):
            mat = materials[i] if i < len(materials) else {}
            mach = machinery[i] if i < len(machinery) else {}
            fill_material_machinery_data_row(ws, r, mat, mach)
        else:
            # Still unmerge to maintain consistency
            unmerge_rows(ws, [r])

    # 6. COLOR THE DYNAMIC FOOTER
    # This ensures the footer is exactly 1 row below the last data row
    # print(f"Materials Items: {len(materials)}")
    # print(f"Machinery Items: {len(machinery)}")
    # print(f"Data Start Row: {data_start_row}")
    # print(f"Data Length: {data_length}")
    # print(f"Footer Original Row: {footer_original_row}")
    # print(f"Shift: {shift}")
    # print(f"[DEBUG END]\n")

    # --- 5.5 ADD TOTALS ROW (Dual-Sided like Team Tables) ---
    total_r = data_start_row + loop_range + shift

    footer_row = total_r + 1
    # print(f"-> FINAL FOOTER ROW: {footer_row}")
    
    # Define styles
    left_align_total = Alignment(horizontal='left', vertical='center', indent=1)

    # Clear template merges in this row first
    unmerge_rows(ws, [total_r])

    for col in range(2, 12):
        cell = ws.cell(row=total_r, column=col)
        apply_standard_cell_style(cell, font_size=10, bold=True, center=True, white_fill=True)
        
        # --- LEFT SIDE (Materials) ---
        # if col == 2:
        #     cell.value = "TOTAL"
        #     cell.alignment = left_align_total
        #     # Merge Description and Unit for the label
        #     safe_merge(ws, total_r, 2, total_r, 3) 
        
        # --- RIGHT SIDE (Machinery) ---
        if col == 7:
            cell.value = "TOTAL"
            cell.alignment = left_align_total
            # Merge Description and Unit for the label
            safe_merge(ws, total_r, 7, total_r, 8)

        # --- NUMBER COLUMNS ---
        elif col in [9, 10, 11]:
            cell.alignment = Alignment(horizontal='center', vertical='center')
            apply_number_format(cell, '#,##0;(#,##0);"-"')
            
            col_map = {9:'I', 10:'J', 11:'K'}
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
    # Originally started at 17. Now starts at 17 + however much activities grew.
    team_start = 17 + act_shift
    team_shift = fill_team_tables(ws, data, start_row=team_start)
    
    # 4. Fill Materials/Machinery
    # Originally started at 24. Now starts at 24 + BOTH previous shifts.
    mat_start = 24 + act_shift + team_shift
    fill_material_machinery_tables(ws, data, start_row=mat_start)