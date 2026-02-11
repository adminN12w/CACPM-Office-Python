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
    safe_merge
)
import base64
from io import BytesIO
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor, XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.cell.cell import Cell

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

def fill_report_header(ws, data):
    print("=== PROCESSING DYNAMIC LOGOS ===")
    
    logos = data.get('logos', {})
    cacpm_logo = logos.get('cacpm')
    koica_logo = logos.get('koica')

    # 1. Targeted removal for CACPM (B1)
    if cacpm_logo and hasattr(ws, '_images'):
        new_images = []
        for img in ws._images:
            try:
                # Check if it's a string anchor 'B1' OR an object pointing to Col 1 (B)
                is_b1 = (img.anchor == 'B1') or (hasattr(img.anchor, '_from') and img.anchor._from.col == 1)
                if not is_b1:
                    new_images.append(img)
            except:
                new_images.append(img) # If check fails, keep it to be safe
        ws._images = new_images
        print(f"🗑️ Removed CACPM static logo. Images remaining: {len(new_images)}")

    # 2. Targeted removal for KOICA (K1)
    if koica_logo and hasattr(ws, '_images'):
        print(f"🔍 Before KOICA removal: {len(ws._images)} images")
        for i, img in enumerate(ws._images):
            # Safe printing - don't print the anchor object directly
            anchor_type = type(img.anchor).__name__
            if hasattr(img.anchor, '_from'):
                col_val = img.anchor._from.col
                print(f"  Image {i}: anchor_type={anchor_type}, _from.col={col_val}")
            else:
                anchor_str = str(img.anchor) if img.anchor else "None"
                print(f"  Image {i}: anchor_type={anchor_type}, anchor={anchor_str}")
        
        new_images = []
        for img in ws._images:
            try:
                # KOICA is at column 8 (I) in your template
                is_k1 = (img.anchor == 'koica_end_K1') or (hasattr(img.anchor, '_from') and img.anchor._from.col == 8)
                if not is_k1:
                    new_images.append(img)
            except:
                new_images.append(img)
        ws._images = new_images
        print(f"🔍 After KOICA removal: {len(new_images)} images")

    print(f"📊 Starting logo addition. CACPM: {'Yes' if cacpm_logo else 'No'}, KOICA: {'Yes' if koica_logo else 'No'}")
    # 3. Add the logos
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
    ws["B7"].value = f"Project Name : {data.get('projectName', '')}"

    # Weather (B8)
    weather_am = data.get('weatherAM', "")
    weather_pm = data.get('weatherPM', "")
    ws["B8"].value = f"Weather          : AM {weather_am}  |  PM {weather_pm}"

    # Temperature (B9)
    temp_am = f"{data.get('tempAM')}°C" if data.get('tempAM') else ""
    temp_pm = f"{data.get('tempPM')}°C" if data.get('tempPM') else ""
    ws["B9"].value = f"Temperature  : AM {temp_am}    |  PM {temp_pm}"

    # Location (K7)
    location = data.get('location', '')
    if location:
        ws["B10"].value = f"Location : {location}"
        ws["B10"].alignment = Alignment(horizontal='left', vertical='center')
    
    # Created By (K8)  
    created_by = data.get('createdBy', '')
    if created_by:
        ws["K8"].value = f"Created By : {created_by}"
        ws["K8"].alignment = Alignment(horizontal='right', vertical='center')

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

    # Template capacity is 10 rows (Rows 12 to 13)
    CAPACITY = 2
    needed_rows = max(CAPACITY, count_today, count_next)
    shift = max(0, needed_rows - CAPACITY)

    # --- STEP 2: PREPARE SPACE ---
    if shift > 0:
        ws.insert_rows(start_row + 1 + CAPACITY, amount=shift)

    # --- STEP 3: THE SPILLER WRITE ---
    n_today = write_wrapped_rows(ws, start_row=start_row + 1, col=2, text=data.get('activityToday', ''), width=width_limit)
    n_next = write_wrapped_rows(ws, start_row=start_row + 1, col=7, text=data.get('workPlanNextDay', ''), width=width_limit)

    # --- STEP 4: REPAIR MERGES & APPLY STYLE (FIXED & SYMMETRICAL) ---
    block_start = start_row + 1
    block_end = block_start + needed_rows - 1

    # 1. Clean the entire block area once
    unmerge_range(ws, block_start, block_end)

    # 2. Setup styles once
    std_border = create_standard_border()
    std_alignment = Alignment(horizontal='left', vertical='center', wrap_text=False, indent=1)
    std_font = Font(name="Arial", size=10)

    for i in range(needed_rows):
        r = block_start + i

        # Force merge both sides so Row 16+ is never individual cells
        safe_merge(ws, r, 2, r, 6)   # Left (B:F)
        safe_merge(ws, r, 7, r, 11)  # Right (G:K)

        ws.row_dimensions[r].height = 16.5

        # Style the whole row consistently
        for col in range(2, 12):
            cell = ws.cell(row=r, column=col)
            cell.alignment = std_alignment
            cell.font = std_font
            cell.border = std_border

    return shift

def fill_team_tables(ws, data, start_row): 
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
    # If data starts at 25, then 24 is TeamLabel, 23 is ColHeader, 22 is MainTitle
    col_header_row = start_row - 2     # Row 23
    team_label_row = start_row - 1     # Row 24
    header_title_row = start_row - 3   # Row 22

    # 1. THE NUCLEAR UNMERGE (Keep this - it's good practice)
    unmerge_rows(ws, [header_title_row, team_label_row, col_header_row])

    # 2. STYLE THE MAIN TITLE (2. MANPOWER / TEAM)
    # Applying White Text and a Dark Fill for visibility
    title_cell = ws.cell(row=header_title_row, column=2)
    title_cell.value = "Manpower"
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
    
    ws.cell(row=team_label_row, column=2).value = "Management Team"
    ws.cell(row=team_label_row, column=7).value = "Site Team"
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
        
        # 1. THE CLEANER: 
        # Before we do ANYTHING, we check if this row has any merges 
        # inherited from the template's old 'Hybrid' or 'Total' rows.
        for merged_range in list(ws.merged_cells.ranges):
            if r >= merged_range.min_row and r <= merged_range.max_row:
                try:
                    ws.unmerge_cells(str(merged_range))
                except KeyError:
                    # This happens if Openpyxl already cleared the cell 
                    # from its internal map during a previous unmerge.
                    pass

        # HYBRID ROW LOGIC: Check for row 28 (MEP header)
        # MEP Header is at Row 28 (start+3) OR immediately after Mgmt, whichever is lower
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
        
        # 1. STYLE CLONING & BORDER ENFORCEMENT (fast)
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

        # --- 2. THE CLEANER ---
        # Nukes any ghost merges from the template (Total rows, etc.)
        for merged_range in list(ws.merged_cells.ranges):
            if r >= merged_range.min_row and r <= merged_range.max_row:
                ws.unmerge_cells(str(merged_range))
        
        # Standard row-level unmerge for safety
        unmerge_rows(ws, [r])

        # --- 3. RENDER BRANCH ---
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
                c = ws.cell(row=r, column=col_idx)
                if not isinstance(c, Cell): # If it's a MergedCell or weird type
                    # This is a hack that forces Openpyxl to replace the object
                    ws._cells[(r, col_idx)] = Cell(ws, row=r, column=col_idx)
            
            # Now it is GUARANTEED safe to call these
            fill_team_data_row(ws, r, mgmt, start_col=2, prev_col=4, today_col=5, accum_col=6)
            safe_merge(ws, r, 2, r, 3) 
            
            fill_team_data_row(ws, r, work, start_col=7, prev_col=9, today_col=10, accum_col=11)
            safe_merge(ws, r, 7, r, 8)

        # --- 4. SELECTIVE FORMATTING ---
        # We skip columns 4, 5, 6 on the header row because they are hidden under the B:F merge
        target_cols = [9, 10, 11] if r == mep_header_row else [4, 5, 6, 9, 10, 11]
        for col_idx in target_cols:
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
    from openpyxl.cell.cell import MergedCell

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
    
    PRE_BUILT_CAPACITY = 17
    footer_original_row = start_row + 2 + PRE_BUILT_CAPACITY # This is 51 in template
    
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
    ws.cell(row=header_row, column=2).value = "Materials"
    
    safe_merge(ws, header_row, 7, header_row, 11)
    ws.cell(row=header_row, column=7).value = "Equipment"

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
            cell.number_format = dash_num_format
            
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
    # Originally started at 25. Now starts at 25 + however much activities grew.
    team_start = 17 + act_shift
    team_shift = fill_team_tables(ws, data, start_row=team_start)
    
    # 4. Fill Materials/Machinery
    # Originally started at 32. Now starts at 32 + BOTH previous shifts.
    mat_start = 24 + act_shift + team_shift
    fill_material_machinery_tables(ws, data, start_row=mat_start)