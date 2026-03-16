# PDF implementation for CAR photo sheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Image, Spacer, PageBreak, KeepTogether
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle  # Add this import
from pages.hse_reference.hse_helpers import process_and_insert_images, write_footers, create_section_header

styles = getSampleStyleSheet()

deadline_style = ParagraphStyle(
	'Deadline', 
	parent=styles['Normal'], 
	fontSize=8, 
	leading=8, 
	spaceAfter=4, 
	alignment=0, 
	fontName='Helvetica-Bold'
)

def fill_car_pdf(output_path, car_data, title="CORRECTIVE ACTION REQUEST"):
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        rightMargin=25*mm,
        leftMargin=25*mm,
        topMargin=8.5*mm,
        bottomMargin=8*mm
    )
    flow = []
    image_cache = {}
    
    # Header
    header_table = create_section_header(title, '#BFBFBF', col_width=180*mm, row_height=5*mm)
    flow.append(header_table)

    # Sub-Header
    sub_header_table = create_section_header("PHOTOS OF CAR", '#8194AD', col_width=180*mm, row_height=5*mm)
    flow.append(sub_header_table)

    photo_groups = car_data
    blocks_per_page = 4
    block_count = 0

    for i, group in enumerate(photo_groups):
        # Page break logic
        if block_count > 0 and block_count % blocks_per_page == 0:
            flow.append(PageBreak())
            # Repeat header on new page
            flow.append(create_section_header(title, '#BFBFBF', col_width=180*mm, row_height=5*mm))
            flow.append(create_section_header("PHOTOS OF CAR", '#8194AD', col_width=180*mm, row_height=5*mm))

        # Deadline header
        deadline = str(group.get('date', 'N/A'))
        deadline_table = Table(
            [[Paragraph(f"Deadline: {deadline}", deadline_style)]],
            colWidths=[180*mm], rowHeights=[5*mm]
        )
        deadline_table.setStyle(TableStyle([
            ('TEXTCOLOR', (0,0), (-1,-1), colors.white),
            ('FONT', (0,0), (-1,-1), 'Helvetica-Bold'),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('TOPPADDING', (0, 0), (-1, -1), 0.5*mm),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 1*mm),
        ]))
        flow.append(deadline_table)

        # Footers
        footers = write_footers(group)
        footer_table = Table(
            [footers],
            colWidths=[90*mm, 90*mm], rowHeights=[5*mm]
        )
        footer_table.setStyle(TableStyle([
						('LINEBEFORE', (0, 0), (-1, 1), 1, colors.black),
						('LINEAFTER', (0, 0), (-1, 1), 1, colors.black),
						('LINEABOVE', (0, 0), (-1, 1), 1, colors.black),
						# ('LINEBELOW', (0, 0), (-1, 1), 1, colors.black),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('BACKGROUND', (0,0), (-1,-1), colors.whitesmoke),
            ('TOPPADDING', (0, 0), (-1, -1), 0.5*mm),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 1*mm),
        ]))

        # Images
        processed_images = process_and_insert_images(group, image_cache, 75*mm, 50*mm)
        img_table = Table(
            [processed_images],
            colWidths=[90*mm, 90*mm], rowHeights=[50*mm]
        )
        img_table.setStyle(TableStyle([
						('LINEBEFORE', (0, 0), (-1, 1), 1, colors.black),
						('LINEAFTER', (0, 0), (-1, 1), 1, colors.black),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ]))

        # Padding
        padding_table = Table(
            [["", ""]],
            colWidths=[90*mm, 90*mm], rowHeights=[2*mm]
        )
        padding_table.setStyle(TableStyle([
						('LINEBEFORE', (0, 0), (-1, 1), 1, colors.black),
						('LINEAFTER', (0, 0), (-1, 1), 1, colors.black),
						# ('LINEABOVE', (0, 0), (-1, 1), 1, colors.black),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('BACKGROUND', (0,0), (-1,-1), colors.whitesmoke),
        ]))

        # Correction labels
        correction_table = Table(
            [["Before Correction", "After Correction"]],
            colWidths=[90*mm, 90*mm], rowHeights=[4*mm]
        )
        correction_table.setStyle(TableStyle([
						('GRID', (0,0), (-1,-1), 1, colors.black),	
            ('TEXTCOLOR', (0,0), (-1,-1), colors.black),
            ('FONT', (0,0), (-1,-1), 'Helvetica-Bold'),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
						('FONTSIZE', (0, 0), (-1, -1), 8),
            ('TOPPADDING', (0, 0), (-1, -1), 1*mm),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 0.5*mm),
        ]))

        # Assemble block
        block = [footer_table, img_table, padding_table, correction_table]
        flow.append(KeepTogether(block))
        block_count += 1

    doc.build(flow)