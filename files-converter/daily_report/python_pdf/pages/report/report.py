from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Image, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from datetime import datetime
import os
from pathlib import Path

styles = getSampleStyleSheet()
header_style = ParagraphStyle(
	'Header', 
	parent=styles['Normal'], 
	fontSize=12, 
	leading=14, 
	spaceAfter=6, 
	alignment=0, 
	fontName='Helvetica-Bold'
)
label_style = ParagraphStyle(
	'Label', 
	parent=styles['Normal'], 
	fontSize=10, 
	leading=12, 
	spaceAfter=4, 
	alignment=0, 
	fontName='Helvetica-Bold'
)
cell_style_left = ParagraphStyle(
	'Cell', 
	parent=styles['Normal'], 
	fontSize=6, 
	leading=4, 
	spaceAfter=2, 
	alignment=0,
	fontName='Helvetica-Bold'
)
cell_style_right = ParagraphStyle(
	'Cell', 
	parent=styles['Normal'], 
	fontSize=6, 
	leading=4, 
	spaceAfter=2, 
	alignment=2, # Right
	fontName='Helvetica-Bold'
)
cell_style = ParagraphStyle(
	'Cell', 
	parent=styles['Normal'], 
	fontSize=6, 
	leading=7, 
	spaceAfter=4, 
	alignment=0, # Left
)
cell_number_style = ParagraphStyle(
	'CellNumber', 
	parent=styles['Normal'], 
	fontSize=6, 
	leading=6, 
	spaceAfter=4, 
	alignment=1, # Center
)
title_style = ParagraphStyle(
	'Label', 
	parent=styles['Normal'], 
	fontSize=10, 
	leading=12, # Line height
	spaceAfter=4, 
	alignment=1, # 0=Left, 1=Center, 2=Right 
	fontName='Helvetica-Bold', 
)

def build_header(data):
	flow = []
	logos = data.get('logos', {})
	# Default logo paths

	project_root = Path(__file__).resolve().parents[2]
	assets_dir = project_root / "assets"
	# Test with absolute paths
	# cacpm_default = r"D:\Documents\Dual-Repos\Daily-Report-Python\files-converter\daily_report\python_pdf\assets\image2.png"
	# koica_default = r"D:\Documents\Dual-Repos\Daily-Report-Python\files-converter\daily_report\python_pdf\assets\image1.png"
	koica_default = assets_dir / "image1.png"
	cacpm_default = assets_dir / "image2.png"

	cacpm_logo = logos.get('cacpm') or cacpm_default
	koica_logo = logos.get('koica') or koica_default

	# Create a table for logo positioning
	# Left cell: KOICA logo, Right cell: CACPM logo
	# Calculate the middle gap to fill the page (approx 160mm total)
	page_width = 190*mm 
	left_w = 28.9*mm
	right_w = 25.2*mm
	middle_w = page_width - left_w - right_w

	logo_table = Table([
			[
					Image(cacpm_logo, width=left_w, height=10.6*mm),
					"", # Empty spacer column
					Image(koica_logo, width=right_w, height=12.9*mm)
			]
	], colWidths=[left_w, middle_w, right_w])

	logo_table.setStyle(TableStyle([
		('LEFTPADDING', (0, 0), (-1, -1), 0),      # Force zero space at left of cells
		('RIGHTPADDING', (0, 0), (-1, -1), 0),   # Force zero space at right of cells
		('ALIGN', (0, 0), (0, 0), 'LEFT'),   # Left logo stays left
		('ALIGN', (-1, -0), (-1, -1), 'RIGHT'), # Right logo stays right
		('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), # Options: TOP, MIDDLE, BOTTOM
	]))
	
	flow.append(logo_table)
	flow.append(Spacer(1, -5*mm))  # Add some space after logos

	flow.append(Paragraph("<u>DAILY REPORT</u>", title_style))
	flow.append(Spacer(1, 0*mm))  # Add some space after logos

	# Project Info Table (Splitting Left and Right on same lines)
	# Format the date first
	report_date = data.get('reportDate')
	date_str = ""
	if report_date:
			try:
					dt_str = str(report_date).replace('Z', '')
					dt = datetime.fromisoformat(dt_str)
					date_str = dt.strftime('%A, %B %d, %Y')
			except Exception:
					date_str = str(report_date)

	# Define rows: [Left Column Text, Right Column Text]
	info_rows = [
			[f"Project Name : {data.get('projectName', '')}", ""],
			[f"Weather : AM {data.get('weatherAM', '')} | PM {data.get('weatherPM', '')}", f"Created By : {data.get('createdBy', '')}"],
			[f"Temperature : AM {data.get('tempAM', '')}°C | PM {data.get('tempPM', '')}°C", f"{date_str}"],
			[f"Location : {data.get('location', '')}", ""]
	]

	# Split the 190mm width (e.g., 110mm for left, 80mm for right)
	info_col_widths = [95*mm, 95*mm]
	
	# Wrap strings in Paragraphs to respect your styles
	info_table_content = []
	for row in info_rows:
			info_table_content.append([
					Paragraph(row[0], cell_style_left),
					Paragraph(row[1], cell_style_right)
			])

	info_table = Table(info_table_content, colWidths=info_col_widths)
	info_table.setStyle(TableStyle([
			('SPAN', (0, 0), (1, 0)), # Project Name spans both columns
			('LEFTPADDING', (0, 0), (-1, -1), 0),
			('RIGHTPADDING', (0, 0), (-1, -1), 0),
			('TOPPADDING', (0, 0), (-1, -1), 1*mm),    # Tighten vertical gaps between info lines
			('BOTTOMPADDING', (0, 0), (-1, -1), 1*mm),
			('ALIGN', (0, 0), (0, -1), 'LEFT'),        # Left column align
			('ALIGN', (1, 0), (1, -1), 'RIGHT'),       # Right column align
			('VALIGN', (0, 0), (-1, -1), 'TOP'),
	]))

	flow.append(info_table)
	flow.append(Spacer(1, 2*mm))
	
	# Calculate approximate height used
	height_used = 15*mm  # Logo table (12.9mm max)
	height_used += 0*mm   # Spacer after logos (-5mm brings it closer)
	height_used += 15*mm # Title + spacing
	height_used += 24*mm  # Project info table (4 rows × ~6mm each)
	height_used += 1*mm  # Final spacer
	
	return flow, height_used

def build_activities(data):
	flow = []
	
	# 1. Header Table (Now exactly 2 columns)
	header_table = Table(
		[["Today's Activities", "Work Plan Next Day"]], 
		colWidths=[95*mm, 95*mm],
		rowHeights=[4*mm]
	)

	header_table.setStyle(TableStyle([
		('BACKGROUND', (0, 0), (1, 0), colors.HexColor('#657C9C')),
		('FONTNAME', (0, 0), (1, 0), 'Helvetica-Bold'),
		('FONTSIZE', (0, 0), (1, 0), 6),
		('TEXTCOLOR', (0, 0), (1, 0), colors.white),
		
		# 1. THE RESET: Force equal padding on top and bottom
		('TOPPADDING', (0, 0), (-1, -1), 0.5*mm),
		('BOTTOMPADDING', (0, 0), (-1, -1), 1*mm),
		
		# 2. THE ALIGNMENT
		('ALIGN', (0, 0), (-1, -1), 'CENTER'),
		('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
		
		# 3. THE LEADING: Match this to your FONTSIZE to remove "ghost height"
		('LEADING', (0, 0), (1, 0), 7), 

		('GRID', (0, 0), (-1, -1), 0.5, colors.black),
	]))

	flow.append(header_table)

	# 2. Extract Data
	activity_today = data.get('activityToday', '')
	activity_next = data.get('workPlanNextDay', '')

	today_lines = [line.strip() for line in activity_today.split('\n') if line.strip()]
	next_lines = [line.strip() for line in activity_next.split('\n') if line.strip()]

	if not today_lines and not next_lines:
			today_lines, next_lines = ["No activities reported."], [""]

	# 3. Prepare Rows (REMOVED THE "" SPACER HERE)
	table_data = []
	min_rows = 5
	data_rows = max(len(today_lines), len(next_lines))
	max_rows = data_rows if data_rows > min_rows else min_rows
	empty_rows_to_add = max_rows - data_rows if data_rows < max_rows else 0
	rows_heights = ([None] * data_rows) + ([4*mm] * empty_rows_to_add)
	
	for i in range(max_rows):
			t_text = today_lines[i] if i < len(today_lines) else ""
			n_text = next_lines[i] if i < len(next_lines) else ""
			
			# ONLY 2 items in this list now:
			table_data.append([
					Paragraph(t_text, cell_style), 
					Paragraph(n_text, cell_style)
			])

	# 4. Build Data Table (Matched to 2 columns)
	activities_data_table = Table(table_data, colWidths=[95*mm, 95*mm], rowHeights=rows_heights)
	
	activities_data_table.setStyle(TableStyle([
			('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
			('GRID', (0, 0), (-1, -1), 0.5, colors.black), # Grid starts at 0
			('LEFTPADDING', (0, 0), (-1, -1), 2*mm),      # More padding looks cleaner
			('RIGHTPADDING', (0, 0), (-1, -1), 2*mm),
			('TOPPADDING', (0, 0), (-1, -1), 0.5*mm),
			('BOTTOMPADDING', (0, 0), (-1, -1), 1*mm),
			('LEADING', (0, 0), (-1, -1), 6), 
	]))
	
	flow.append(activities_data_table)
	flow.append(Spacer(1, 0*mm))
	
	# Calculate height based on content
	# Header + data rows
	# TODO: max_rows height is a bit fixed at 4*mm but you could calculate it based on actual rows height of activities_data_table
	height_used = 4*mm + (max_rows * 4*mm)
	
	return flow, height_used

def extract_activity_type(text, type_marker):
	"""Extract activities that start with type_marker (e.g., 'Type-B:')"""
	lines = text.split('\n')
	type_activities = []
	
	for line in lines:
			if line.strip().startswith(f'{type_marker}'):
					# Remove the marker and clean up
					activity = line.replace(f'{type_marker}', '').strip()
					if activity:
							type_activities.append(activity)
	
	return type_activities

def build_team_tables(data):
	flow = []
	
	# Extract team data
	mgmt_team_title = data.get('firstSectionTitle', 'Management Team')
	work_team_title = data.get('secondSectionTitle', 'Site Team')
	mgmt_team = data.get('managementTeam', [])
	work_team_interior = data.get('workingTeamInterior', [])
	work_team_mep = data.get('workingTeamMEP', [])
	
	# 1. Main Header - "Manpower" (spans all columns)
	header_table = Table(
		[["Manpower"]], 
		colWidths=[190*mm],
		rowHeights=[4*mm]
	)  # Full width

	header_table.setStyle(TableStyle([
		('BACKGROUND', (0, 0), (0, 0), colors.HexColor('#657C9C')),
		('FONTNAME', (0, 0), (0, 0), 'Helvetica-Bold'),
		('FONTSIZE', (0, 0), (0, 0), 6),
		('TEXTCOLOR', (0, 0), (0, 0), colors.white),
		
		# 1. THE RESET: Force equal padding on top and bottom
		('TOPPADDING', (0, 0), (0, 0), 0.5*mm),
		('BOTTOMPADDING', (0, 0), (0, 0), 1*mm),
		
		# 2. THE ALIGNMENT
		('ALIGN', (0, 0), (1, 0), 'CENTER'),
		('VALIGN', (0, 0), (1, 0), 'MIDDLE'),
		
		# 3. THE LEADING: Match this to your FONTSIZE to remove "ghost height"
		('LEADING', (0, 0), (0, 0), 7), 

		('GRID', (0, 0), (0, 0), 0.5, colors.black),
	]))
	
	flow.append(header_table)
	
	# 2. Column Headers
	col_headers = Table(
		[["Description", "Up to Previous", "Today", "Accumulated", 
			"Description", "Up to Previous", "Today", "Accumulated"]
		], 
		colWidths=[40*mm, 21*mm, 13*mm, 21*mm, 40*mm, 21*mm, 13*mm, 21*mm],
		rowHeights=[4*mm]
	)

	col_headers.setStyle(TableStyle([
		('FONTSIZE', (0, 0), (7, 0), 6),
		
		# 1. THE RESET: Force equal padding on top and bottom
		('TOPPADDING', (0, 0), (7, 0), 0.5*mm),
		('BOTTOMPADDING', (0, 0), (7, 0), 1*mm),
		
		# 2. THE ALIGNMENT
		('ALIGN', (0, 0), (7, 0), 'CENTER'),
		('VALIGN', (0, 0), (7, 0), 'MIDDLE'),
		
		# 3. THE LEADING: Match this to your FONTSIZE to remove "ghost height"
		('LEADING', (0, 0), (7, 0), 7), 

		('GRID', (0, 0), (7, 0), 0.5, colors.black),
	]))
	
	flow.append(col_headers)

	# 3. Sub Headers - "Management Team" and "Site Team"
	sub_header_table = Table(
		[[mgmt_team_title, work_team_title]], 
		colWidths=[95*mm, 95*mm],
		rowHeights=[4*mm]
	)

	sub_header_table.setStyle(TableStyle([
		('FONTNAME', (0, 0), (1, 0), 'Helvetica-Bold'),
		('FONTSIZE', (0, 0), (1, 0), 6),
		
		# 1. THE RESET: Force equal padding on top and bottom
		('TOPPADDING', (0, 0), (1, 0), 0.5*mm),
		('BOTTOMPADDING', (0, 0), (1, 0), 1*mm),
		
		# 2. THE ALIGNMENT
		('ALIGN', (0, 0), (1, 0), 'CENTER'),
		('VALIGN', (0, 0), (1, 0), 'MIDDLE'),
		
		# 3. THE LEADING: Match this to your FONTSIZE to remove "ghost height"
		('LEADING', (0, 0), (1, 0), 7), 

		('GRID', (0, 0), (1, 0), 0.5, colors.black),
	]))
	
	flow.append(sub_header_table)
	
	# 4. Data Rows
	# LEFT SIDE: Management + 1 row for Header + MEP members
	left_side_count = len(mgmt_team) + (1 if work_team_mep else 0) + len(work_team_mep)
	# RIGHT SIDE: Just Interior (since that's all that's on the right)
	right_side_count = len(work_team_interior)
	# The table must be as tall as the longest side
	max_rows = max(left_side_count, right_side_count)
	
	team_data = []
	mep_row_index = -1 # We will store the position here

	# Counters for the Left Side (Management + MEP)
	total_left_prev = 0
	total_left_today = 0
	total_left_acc = 0

	# Counters for the Right Side (Site/Interior)
	total_right_prev = 0
	total_right_today = 0
	total_right_acc = 0

	for i in range(max_rows):
			# --- LEFT SIDE LOGIC (Management + MEP) ---
			
			# 1. First, print Management Team members
			if i < len(mgmt_team):
					mgmt = mgmt_team[i]
					mgmt_prev = '-' if mgmt.get('prev', 0) == 0 else mgmt.get('prev', 0)
					mgmt_today = '-' if mgmt.get('today', 0) == 0 else mgmt.get('today', 0)
					mgmt_acc = '-' if mgmt.get('accumulated', 0) == 0 else mgmt.get('accumulated', 0)

					total_left_prev += mgmt.get('prev', 0)
					total_left_today += mgmt.get('today', 0)
					total_left_acc += mgmt.get('accumulated', 0)

					mgmt_row = [
							Paragraph(mgmt.get('description', ''), cell_style),
							Paragraph(str(mgmt_prev), cell_number_style),
							Paragraph(str(mgmt_today), cell_number_style),
							Paragraph(str(mgmt_acc), cell_number_style)
					]
			
			# 2. Exactly one row after Management, print the MEP Header
			elif i == len(mgmt_team) and work_team_mep:
					mgmt_row = ["MEP Team", "", "", ""]
					mep_row_index = i # For the SPAN (merged cell) we talked about
					
			# 3. After the header, print the MEP Team members
			elif i > len(mgmt_team) and work_team_mep:
					# We subtract the length of mgmt_team AND 1 (for the header row)
					mep_idx = i - len(mgmt_team) - 1
					
					if mep_idx < len(work_team_mep):
							mep = work_team_mep[mep_idx]
							mep_prev = '-' if mep.get('prev', 0) == 0 else mep.get('prev', 0)
							mep_today = '-' if mep.get('today', 0) == 0 else mep.get('today', 0)
							mep_acc = '-' if mep.get('accumulated', 0) == 0 else mep.get('accumulated', 0)

							total_left_prev += mep.get('prev', 0)
							total_left_today += mep.get('today', 0)
							total_left_acc += mep.get('accumulated', 0)

							mgmt_row = [
									Paragraph(mep.get('description', ''), cell_style),
									Paragraph(str(mep_prev), cell_number_style),
									Paragraph(str(mep_today), cell_number_style),
									Paragraph(str(mep_acc), cell_number_style)
							]
					else:
							mgmt_row = ["", "", "", ""]
			else:
					mgmt_row = ["", "", "", ""]
			
			# Site team data (right side)
			if i < len(work_team_interior):
					site = work_team_interior[i]
					site_prev = '-' if site.get('prev', 0) == 0 else site.get('prev', 0)
					site_today = '-' if site.get('today', 0) == 0 else site.get('today', 0)
					site_acc = '-' if site.get('accumulated', 0) == 0 else site.get('accumulated', 0)

					total_right_prev += site.get('prev', 0)
					total_right_today += site.get('today', 0)
					total_right_acc += site.get('accumulated', 0)

					site_row = [
							Paragraph(site.get('description', ''), cell_style),
							Paragraph(str(site_prev), cell_number_style),
							Paragraph(str(site_today), cell_number_style),
							Paragraph(str(site_acc), cell_number_style)
					]
			else:
					site_row = ["", "", "", ""]
			
			team_data.append(mgmt_row + site_row)
	
	# 5. Data Table
	rows_height = [4*mm] * len(team_data)
	data_table = Table(
		team_data, 
		colWidths=[40*mm, 21*mm, 13*mm, 21*mm, 40*mm, 21*mm, 13*mm, 21*mm],
		rowHeights=rows_height
	)

	style_commands = [
		('FONTNAME', (0, 0), (7, -1), 'Helvetica'),
		('FONTSIZE', (0, 0), (7, -1), 6),
		('ALIGN', (0, 0), (7, -1), 'CENTER'),
		('VALIGN', (0, 0), (7, -1), 'MIDDLE'),
		('GRID', (0, 0), (7, -1), 0.5, colors.black),
		('LEFTPADDING', (0, 0), (7, -1), 2*mm),
		('RIGHTPADDING', (0, 0), (7, -1), 2*mm),
		# CHANGED: (1, 0) changed to (-1, -1) to apply padding to ALL rows
		('TOPPADDING', (0, 0), (-1, -1), 0.5*mm),
		('BOTTOMPADDING', (0, 0), (-1, -1), 1*mm),
	]

	# ADD THIS: If we have an MEP header, merge the cells!
	if mep_row_index != -1:
		# 1. Merge the cells
		style_commands.append(('SPAN', (0, mep_row_index), (3, mep_row_index)))
		
		# 2. Appearance
		style_commands.append(('FONTNAME', (0, mep_row_index), (3, mep_row_index), 'Helvetica-Bold'))
		style_commands.append(('FONTSIZE', (0, mep_row_index), (3, mep_row_index), 6)) # Slightly smaller helps centering

		# 3. THE "VERTICAL CENTER" TRICK
		style_commands.append(('VALIGN', (0, mep_row_index), (3, mep_row_index), 'MIDDLE'))
		style_commands.append(('ALIGN', (0, mep_row_index), (3, mep_row_index), 'CENTER'))
		
		# 4. RESET PADDING specifically for this row to be even
		style_commands.append(('TOPPADDING', (0, mep_row_index), (3, mep_row_index), 1*mm))
		style_commands.append(('BOTTOMPADDING', (0, mep_row_index), (3, mep_row_index), 1*mm))
		
		# 5. FORCE LEADING (This is usually why it looks off)
		style_commands.append(('LEADING', (0, mep_row_index), (3, mep_row_index), 8))

	data_table.setStyle(TableStyle(style_commands))
	
	flow.append(data_table)
	
	# 6. Total Row (Using the calculated variables)
	total_table_data = [
			[
					"TOTAL", 
					Paragraph(str(total_left_prev if total_left_prev != 0 else '-'), cell_number_style),
					Paragraph(str(total_left_today if total_left_today != 0 else '-'), cell_number_style),
					Paragraph(str(total_left_acc if total_left_acc != 0 else '-'), cell_number_style),
					"TOTAL", 
					Paragraph(str(total_right_prev if total_right_prev != 0 else '-'), cell_number_style),
					Paragraph(str(total_right_today if total_right_today != 0 else '-'), cell_number_style),
					Paragraph(str(total_right_acc if total_right_acc != 0 else '-'), cell_number_style)
			]
	]

	# Use the EXACT same colWidths as your data_table so vertical lines match
	total_table = Table(
		total_table_data, 
		colWidths=[40*mm, 21*mm, 13*mm, 21*mm, 40*mm, 21*mm, 13*mm, 21*mm],
	)
	
	total_table.setStyle(TableStyle([
			('FONTNAME', (0, 0), (7, 0), 'Helvetica-Bold'),
			('FONTSIZE', (0, 0), (7, 0), 6),
			('ALIGN', (0, 0), (7, 0), 'LEFT'),
			('VALIGN', (0, 0), (7, 0), 'MIDDLE'),
			('GRID', (0, 0), (7, 0), 0.5, colors.black),
			('TOPPADDING', (0, 0), (7, 0), 0.5*mm),
			('BOTTOMPADDING', (0, 0), (7, 0), 1*mm),
			('LEADING', (0, 0), (7, 0), 7), 
	]))
	
	flow.append(total_table)
	
	# Calculate height
	mgmt_team = data.get('managementTeam', [])
	work_team_interior = data.get('workingTeamInterior', [])
	work_team_mep = data.get('workingTeamMEP', [])
	max_team_rows = max((len(mgmt_team) + len(work_team_mep) + 1), len(work_team_interior))
	height_used = 4*mm + 4*mm + 4*mm + (max_team_rows * 4*mm) + 4*mm
	# Main header + Sub header + column headers + data rows + total
	
	return flow, height_used

def build_material_machinery_tables(data, remaining_height):
	flow = []
	
	materials = data.get('materials', [])
	machinery = data.get('machinery', [])
	
	max_rows = max(len(materials), len(machinery))
	mat_mach_data = []

	# Calculate available space for empty rows
	available_height = remaining_height

	# Calculate required space for headers, total, footer
	header_height = 4*mm + 4*mm  # Main header + column header
	total_height = 4*mm  # Total row
	footer_height = 4*mm  # Footer
	fixed_space = header_height + total_height + footer_height

	# Calculate available space for data rows + empty rows
	available_for_data = available_height - fixed_space

	# 1. Main Headers - "Materials" and "Equipment"
	main_header_table = Table([
			["Materials", "Equipment"]
	], colWidths=[95*mm, 95*mm])
	
	main_header_table.setStyle(TableStyle([
			('BACKGROUND', (0, 0), (1, 0), colors.HexColor('#657C9C')),
			('FONTNAME', (0, 0), (1, 0), 'Helvetica-Bold'),
			('FONTSIZE', (0, 0), (1, 0), 6),
			('TEXTCOLOR', (0, 0), (1, 0), colors.white),
			('ALIGN', (0, 0), (1, 0), 'CENTER'),
			('VALIGN', (0, 0), (1, 0), 'MIDDLE'),
			('TOPPADDING', (0, 0), (1, 0), 0.5*mm),
			('BOTTOMPADDING', (0, 0), (1, 0), 1*mm),
			('LEADING', (0, 0), (1, 0), 7),
			('GRID', (0, 0), (1, 0), 0.5, colors.black),
	]))
	
	flow.append(main_header_table)
	
	# 2. Column Headers
	col_headers = Table([
			["Description", "Unit", "Up to Previous", "Today", "Accumulated",
				"Description", "Unit", "Up to Previous", "Today", "Accumulated"]
	], colWidths=[30*mm, 10*mm, 21*mm, 13*mm, 21*mm, 30*mm, 10*mm, 21*mm, 13*mm, 21*mm],
			rowHeights=[4*mm])
	
	col_headers.setStyle(TableStyle([
			('FONTSIZE', (0, 0), (9, 0), 6),
			('ALIGN', (0, 0), (9, 0), 'CENTER'),
			('VALIGN', (0, 0), (9, 0), 'MIDDLE'),
			('TOPPADDING', (0, 0), (9, 0), 0.5*mm),
			('BOTTOMPADDING', (0, 0), (9, 0), 1*mm),
			('LEADING', (0, 0), (9, 0), 7),
			('GRID', (0, 0), (9, 0), 0.5, colors.black),
	]))
	
	flow.append(col_headers)
	
	# 3. Data Rows
	# Counters for totals
	total_mat_prev = 0
	total_mat_today = 0
	total_mat_acc = 0
	total_mach_prev = 0
	total_mach_today = 0
	total_mach_acc = 0
	
	for i in range(max_rows):
			# Materials data (left side)
			if i < len(materials):
					mat = materials[i]
					mat_prev = '-' if mat.get('prev', 0) == 0 else mat.get('prev', 0)
					mat_today = '-' if mat.get('today', 0) == 0 else mat.get('today', 0)
					mat_acc = '-' if mat.get('accumulated', 0) == 0 else mat.get('accumulated', 0)
					total_mat_prev += mat.get('prev', 0)
					total_mat_today += mat.get('today', 0)
					total_mat_acc += mat.get('accumulated', 0)
					
					mat_row = [
							Paragraph(mat.get('description', ''), cell_style),
							Paragraph(mat.get('unit', ''), cell_style),
							Paragraph(str(mat_prev), cell_number_style),
							Paragraph(str(mat_today), cell_number_style),
							Paragraph(str(mat_acc), cell_number_style)
					]
			else:
					mat_row = ["", "", "", "", ""]
			
			# Machinery data (right side)
			if i < len(machinery):
					mach = machinery[i]
					mach_prev = '-' if mach.get('prev', 0) == 0 else mach.get('prev', 0)
					mach_today = '-' if mach.get('today', 0) == 0 else mach.get('today', 0)
					mach_acc = '-' if mach.get('accumulated', 0) == 0 else mach.get('accumulated', 0)
					total_mach_prev += mach.get('prev', 0)
					total_mach_today += mach.get('today', 0)
					total_mach_acc += mach.get('accumulated', 0)
					
					mach_row = [
							Paragraph(mach.get('description', ''), cell_style),
							Paragraph(mach.get('unit', ''), cell_style),
							Paragraph(str(mach_prev), cell_number_style),
							Paragraph(str(mach_today), cell_number_style),
							Paragraph(str(mach_acc), cell_number_style)
					]
			else:
					mach_row = ["", "", "", "", ""]
			
			mat_mach_data.append(mat_row + mach_row)

	total_width = (30+10+21+13+21+30+10+21+13+21) * mm

	# Create a draft table to calculate row heights
	draft_data_table = Table(
			mat_mach_data, 
			colWidths=[30*mm, 10*mm, 21*mm, 13*mm, 21*mm, 30*mm, 10*mm, 21*mm, 13*mm, 21*mm],
	)

	draft_data_table.wrap(total_width, 0)
	data_rows_heights_mm = []

	for row_index, row in enumerate(mat_mach_data[:max_rows+1]):
			current_row_max_height = 0
			
			for cell in row:
					# Check if it's a Paragraph (which has the 'height' attribute)
					if hasattr(cell, 'height'):
							cell_height = cell.height
					else:
							# If it's just a string, we estimate based on default font size (approx 7pt)
							# or treat it as 0 if it's an empty string ""
							cell_height = 10 if cell != "" else 7
							
					# Keep track of the tallest cell in this row
					if cell_height > current_row_max_height:
							current_row_max_height = cell_height
							
			# Convert the tallest height to mm and store it
			height_in_mm = (current_row_max_height / mm) + 1.53
			data_rows_heights_mm.append(height_in_mm)
			
			# print(f"Row {row_index} Calculated Height: {height_in_mm:.2f} mm")

	availible_empty_rows_height_mm = (available_for_data/mm) - sum(data_rows_heights_mm)
	empty_rows = max(0, int(availible_empty_rows_height_mm / 4))

	# Add dynamic empty rows after actual data
	for i in range(empty_rows):
			mat_row = ["", "", "", "", ""]
			mach_row = ["", "", "", "", ""]
			mat_mach_data.append(mat_row + mach_row)

	# 4. Data Table
	data_table = Table(
			mat_mach_data, 
			colWidths=[30*mm, 10*mm, 21*mm, 13*mm, 21*mm, 30*mm, 10*mm, 21*mm, 13*mm, 21*mm],
	)
	
	data_table.setStyle(TableStyle([
			('FONTNAME', (0, 0), (9, -1), 'Helvetica'),
			('FONTSIZE', (0, 0), (9, -1), 6),
			('ALIGN', (0, 0), (9, -1), 'CENTER'),
			('VALIGN', (0, 0), (9, -1), 'MIDDLE'),
			('GRID', (0, 0), (9, -1), 0.5, colors.black),
			('LEFTPADDING', (0, 0), (9, -1), 2*mm),
			('RIGHTPADDING', (0, 0), (9, -1), 2*mm),
			('TOPPADDING', (0, 0), (9, -1), 0.5*mm),
			('BOTTOMPADDING', (0, 0), (9, -1), 1*mm),
			('LEADING', (0, 0), (-1, -1), 6), 
	]))

	# print(f"Empty rows: {empty_rows}")
	# print(f"Available height: {available_height/mm:.1f}mm")
	# print(f"All Row Heights (mm) Sum Up: {sum(data_rows_heights_mm):.2f} mm")
	# print(f"Available for data: {available_for_data/mm:.1f}mm")
	# print(f"Fixed space: {fixed_space/mm:.1f}mm") 

	flow.append(data_table)
	
	# 5. Total Row
	total_table_data = [
			[
					"", "", "", "", "",
					"TOTAL", "",
					Paragraph(str(total_mach_prev if total_mach_prev != 0 else '-'), cell_number_style),
					Paragraph(str(total_mach_today if total_mach_today != 0 else '-'), cell_number_style),
					Paragraph(str(total_mach_acc if total_mach_acc != 0 else '-'), cell_number_style)
			]
	]
	
	total_table = Table(
			total_table_data,
			colWidths=[30*mm, 10*mm, 21*mm, 13*mm, 21*mm, 30*mm, 10*mm, 21*mm, 13*mm, 21*mm],
	)
	
	total_table.setStyle(TableStyle([
			('FONTNAME', (0, 0), (9, 0), 'Helvetica-Bold'),
			('FONTSIZE', (0, 0), (9, 0), 6),
			('ALIGN', (0, 0), (9, 0), 'LEFT'),
			('VALIGN', (0, 0), (9, 0), 'MIDDLE'),
			('GRID', (0, 0), (9, 0), 0.5, colors.black),
			('TOPPADDING', (0, 0), (9, 0), 0.5*mm),
			('BOTTOMPADDING', (0, 0), (9, 0), 1*mm),
			('LEADING', (0, 0), (9, 0), 7),
	]))
	
	flow.append(total_table)

	footer_row = Table(
		[[""]], 
		colWidths=[190*mm],
		rowHeights=[4*mm]
	)  # Full width

	footer_row.setStyle(TableStyle([
		('BACKGROUND', (0, 0), (0, 0), colors.HexColor('#657C9C')),
		('GRID', (0, 0), (0, 0), 0.5, colors.black),
	]))

	flow.append(footer_row)
	
	return flow

def fill_report_pdf(output_path, data):
	# 1. Print the raw points (A4 is 595.27 x 841.89)
	# print(f"Page Width in Points: {A4[0]}")

	# 2. Print the width in Millimeters (A4 is 210mm)
	# print(f"Page Width in mm: {A4[0] / mm:.2f}mm")
	# print(f"Page Height in mm: {A4[1] / mm:.2f}mm")

	doc = SimpleDocTemplate(
		output_path,
		pagesize=(A4),
		rightMargin=20*mm,
		leftMargin=20*mm,
		topMargin=10*mm,
		bottomMargin=10*mm
	)
	flow = []
	cumulative_height = 0
	page_height = 297*mm
	
	# Build sections and track height
	header_flow, header_height = build_header(data)
	flow.extend(header_flow)
	cumulative_height += header_height
	# print("Header Used Height", header_height/mm, "mm")
	
	activities_flow, activities_height = build_activities(data)
	flow.extend(activities_flow)
	cumulative_height += activities_height
	# print("Activities Used Height", activities_height/mm, "mm")
	
	team_flow, team_height = build_team_tables(data)
	flow.extend(team_flow)
	cumulative_height += team_height
	# print("Team Used Height", team_height/mm, "mm")
	
	# Calculate remaining height for materials/machinery
	remaining_height = page_height - cumulative_height
	# print("Remaining Height: ", remaining_height/mm, "mm")

	# Build materials/machinery with accurate space calculation
	mat_mach_flow = build_material_machinery_tables(data, remaining_height)
	flow.extend(mat_mach_flow)

	# print(f"================================================")
	# print(f"Header height: {header_height/mm:.1f}mm")
	# print(f"Activities height: {activities_height/mm:.1f}mm") 
	# print(f"Team height: {team_height/mm:.1f}mm")
	# print(f"Cumulative height: {cumulative_height/mm:.1f}mm")
	# print(f"Page height: {page_height/mm:.1f}mm")
	# print(f"Remaining height: {remaining_height/mm:.1f}mm")

	doc.build(flow)