from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Image, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm, inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from datetime import datetime
import os
from pathlib import Path

# Helpers
from .pr_pdf_helpers import write_currency

# Get the path to the folder where THIS script is sitting
BASE_DIR = Path(__file__).resolve().parents[3]

# Build the path to the font file inside your project
font_arial_path = BASE_DIR / "pr_pdf" / "assets" / "fonts" / "ARIAL.TTF"
font_arial_narrow_path = BASE_DIR / "pr_pdf" / "assets" / "fonts" / "ARIALN.TTF"
font_arial_black_path = BASE_DIR / "pr_pdf" / "assets" / "fonts" / "ARIBLK.TTF"
font_arial_bold_path = BASE_DIR / "pr_pdf" / "assets" / "fonts" / "ARIALBD.TTF"
font_arial_narrow_bold_path = BASE_DIR / "pr_pdf" / "assets" / "fonts" / "ARIALNB.TTF"
font_dejavusans_path = BASE_DIR / "pr_pdf" / "assets" / "fonts" / "DEJAVUSANS.TTF"

# Register using the dynamic path
pdfmetrics.registerFont(TTFont('Arial', str(font_arial_path)))
pdfmetrics.registerFont(TTFont('Arial Narrow', str(font_arial_narrow_path)))
pdfmetrics.registerFont(TTFont('Arial Black', str(font_arial_black_path)))
pdfmetrics.registerFont(TTFont('Arial Bold', str(font_arial_bold_path)))
pdfmetrics.registerFont(TTFont('Arial Narrow Bold', str(font_arial_narrow_bold_path)))
pdfmetrics.registerFont(TTFont('DejaVu Sans', str(font_dejavusans_path)))

styles = getSampleStyleSheet()

# Custom styles matching Excel formatting
title_style = ParagraphStyle(
    'Title',
    parent=styles['Normal'],
    fontSize=11,
    leading=12,
    alignment=1,  # Center
    fontName='Arial Black',
    textColor=colors.HexColor('#595959')
)

label_style = ParagraphStyle(
    'Label',
    parent=styles['Normal'],
    fontSize=7,
    leading=8,
    alignment=0,  # Left
    fontName='Arial Narrow'
)

header_label_style = ParagraphStyle(
    'HeaderLabel',
    parent=styles['Normal'],
    fontSize=7,
    leading=8,
    alignment=0,  # Left
    fontName='Arial Bold',
)

value_style = ParagraphStyle(
    'Value',
    parent=styles['Normal'],
    fontSize=7,
    leading=8,
    alignment=0,  # Left
    fontName='Arial Narrow'
)

cat_label_style = ParagraphStyle(
    'CatLabel',
    parent=styles['Normal'],
    fontSize=7,
    leading=8,
    alignment=0,  # Left
    fontName='Arial'
)

center_value_style = ParagraphStyle(
    'CenterValue',
    parent=styles['Normal'],
    fontSize=7,
    leading=8,
    alignment=1,  # Center
    fontName='Arial'
)

table_header_style = ParagraphStyle(
    'TableHeader',
    parent=styles['Normal'],
    fontSize=7,
    leading=8,
    alignment=1,  # Center
    fontName='Arial Bold'
)

table_cell_style = ParagraphStyle(
    'TableCell',
    parent=styles['Normal'],
    fontSize=9,
    leading=11,
    alignment=0,  # Left
    fontName='Helvetica'
)

center_cell_style = ParagraphStyle(
    'CenterCell',
    parent=styles['Normal'],
    fontSize=9,
    leading=11,
    alignment=1,  # Center
    fontName='Helvetica'
)

price_style = ParagraphStyle(
    'Price',
    parent=styles['Normal'],
    fontSize=9,
    leading=11,
    alignment=2,  # Right
    fontName='Helvetica'
)

approval_label_style = ParagraphStyle(
    'ApprovalLabel',
    parent=styles['Normal'],
    fontSize=11,
    leading=14,
    alignment=1,  # Center
    fontName='Helvetica-Bold'
)

def fill_pr_pdf(output_path, data):
    """
    Generate a Purchase Request PDF matching the Excel layout.
    
    Args:
        output_path: Path or BytesIO to write the PDF to
        data: Dictionary containing PR data
    """
    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        rightMargin=13*mm,
        leftMargin=13*mm,
        topMargin=17*mm,
        bottomMargin=17*mm
    )
    
    elements = []
    
    # Build header section
    elements.extend(build_header(data))
    
    # Build table section
    elements.extend(build_table(data))
    
    # Build approvals section
    elements.extend(build_approvals(data))
    
    doc.build(elements)

def build_header(data):
    """Build the header section with logo, title, and project info."""
    flow = []
    
    # 1. DEFINE CONSTANT WIDTHS
    # Total Width = 173.6mm (to match header_table)
    TOTAL_WIDTH = 173.6 * mm
    HEADER_LEFT_W = 120 * mm
    HEADER_RIGHT_W = 53.6 * mm
    
    # Redefined col_widths to sum to 173.6mm
    # We expand the middle columns so the labels (A-B) stay small
    col_widths = [
        12 * mm,   # A
        25 * mm,   # B
        40 * mm,   # C (Expanded)
        15 * mm,   # D
        15 * mm,   # E
        20 * mm,   # F
        15 * mm,   # G
        15.6 * mm, # H
        16 * mm    # I
    ] # Total = 173.6mm

    project_root = Path(__file__).resolve().parents[3]
    logo_path = project_root / "pr_excel" / "assets" / "cacpm_logo.png"

    # --- TOP HEADER SECTION ---
    logo_img = Image(str(logo_path), width=28.9*mm, height=10.6*mm) if logo_path.exists() else ""
    title_para = Paragraph("PURCHASE REQUEST", title_style)
    
    left_content = Table([[logo_img, title_para]], colWidths=[40*mm, 80*mm])
    left_content.setStyle(TableStyle([
        ('ALIGN', (0,0), (0,0), 'LEFT'),
        ('ALIGN', (1,0), (1,0), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('LEFTPADDING', (0,0), (-1,-1), 1*mm)
    ]))

    right_data = [
        [Paragraph("Code:", header_label_style), Paragraph("ADMIN-PR.03-FO.01", center_value_style)],
        [Paragraph("Revision:", header_label_style), Paragraph("01", center_value_style)],
        [Paragraph("Effective Date:", header_label_style), Paragraph("01/10/2023", center_value_style)]
    ]
    right_table = Table(right_data, colWidths=[25*mm, 28.6*mm], rowHeights=[4.2*mm]*3)
    right_table.setStyle(TableStyle([
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('ALIGN', (0,0), (-1,-1), 'LEFT'),
        ('LEFTPADDING', (0,0), (-1,-1), 0.5*mm),
    ]))

    header_table = Table(
        [[left_content, right_table]], 
        colWidths=[HEADER_LEFT_W, HEADER_RIGHT_W],
        rowHeights=[12.6*mm],
    )
    header_table.setStyle(TableStyle([
        ('LINEBEFORE', (0,0), (0,0), 0.5, colors.black),
        ('LINEABOVE', (0,0), (0,0), 0.5, colors.black),
        ('LINEBELOW', (0,0), (0,0), 0.5, colors.black),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('ALIGN', (1,0), (1,0), 'CENTER'),
        ('ALIGN', (0,0), (0,0), 'LEFT'),
        ('LEFTPADDING', (0,0), (0,0), 0),
    ]))

    flow.append(header_table)
    flow.append(Spacer(1, 5*mm))

    # --- INFO SECTION (Aligned to 173.6mm) ---
    info_data = [
        [Paragraph("Project name", label_style), "", Paragraph(f': {data.get('projectName', '')}', value_style), "", "", Paragraph(data.get('label', ''), value_style), "", "", ""],
        [Paragraph("Purpose of Procurement", label_style), "", Paragraph(f': {data.get('purpose', '')}', value_style), "", "", "", "", "", ""],
        [Paragraph("Request Date", label_style), "", Paragraph(f': {data.get('requestDate', '')}', value_style), "", "", "", "", "", ""],
        [Paragraph("Place to be delivered", label_style), "", Paragraph(f': {data.get('deliveryPlace', '')}', value_style), "", "", "", "", "", ""]
    ]
    
    info_table = Table(info_data, colWidths=col_widths, rowHeights=[4*mm]*4)
    info_table.setStyle(TableStyle([
        ('SPAN', (0, 0), (1, 0)), # Labels A-B
        ('SPAN', (0, 1), (1, 1)),
        ('SPAN', (0, 2), (1, 2)),
        ('SPAN', (0, 3), (1, 3)),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('LEFTPADDING', (0,0), (-1,-1), 0.5*mm),
        ('TOPPADDING', (0,0), (-1,-1), 0),
        ('BOTTOMPADDING', (0,0), (-1,-1), 0),
    ]))
    
    flow.append(info_table)
    flow.append(Spacer(1, 3*mm))

    # --- CATEGORY BOX (Aligned to 173.6mm) ---
    # We apply a box around the entire span to match the Header width
    # Categories section (rows 10-11 equivalent)
    categories = data.get('categories', {})
    categories_key = ['construction', 'admin', 'material', 'services']
    categories_label = ['Construction', 'Admin', 'Materials', 'Services']
    
    cat_row1 = []
    cat_row2 = []
    
    for i, key in enumerate(categories_key):
        checked = categories.get(key, '') == 'true'
        checkbox = "☑" if checked else "☐"
        label = categories_label[i]
        combined = f'<font name="DejaVu Sans">{checkbox}</font> {label}'

        if i < 2:
            cat_row1.append(combined)
        else:
            cat_row2.append(combined)
    
    # Pad rows to have consistent columns
    while len(cat_row1) < 2:
        cat_row1.append("")
    while len(cat_row2) < 2:
        cat_row2.append("")
    
    cat_data = [
        ["", "", Paragraph(cat_row1[0], cat_label_style), "", Paragraph(cat_row1[1], cat_label_style), "", "", "", ""],
        ["", "", Paragraph(f'{cat_row2[0]}', cat_label_style), "", Paragraph(cat_row2[1], cat_label_style), "", "", "", ""]
    ]
    cat_table = Table(cat_data, colWidths=col_widths, rowHeights=[4*mm, 4*mm])
    cat_table.setStyle(TableStyle([
        # Outer border that matches the Header Table width
        ('BOX', (0, 0), (-1, -1), 1.25, colors.black),
        ('ALIGN', (1, 0), (6, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('LEFTPADDING', (0,0), (-1,-1), 0.5*mm),
        ('TOPPADDING', (0,0), (-1,-1), 1*mm),
        ('BOTTOMPADDING', (0,0), (-1,-1), 1.5*mm),
    ]))
    
    flow.append(cat_table)
    flow.append(Spacer(1, 5*mm))
    return flow

def build_table(data):
    """Build the items table section."""
    flow = []
    
    items = data.get('items', [])
    
    # Table headers
    headers = ['No', 'Description', 'Unit', 'Qty', 'Unit price', 'Total price', 'Brand', 'Note']
    
    # Calculate column widths for table (matching Excel layout)
    # A=No, B-C=Description, D=Unit, E=Qty, F=Unit price, G=Total price, H=Brand, I=Note
    table_col_widths = [
        7.8*mm,   # A - No
        59.2*mm,   # B-C - Description (merged)
        9.8*mm,   # D - Unit
        9.8*mm,   # E - Qty
        16.8*mm,   # F - Unit price
        16.8*mm,   # G - Total price
        22.2*mm,   # H - Brand
        32.4*mm    # I - Note
    ]

    amount_col_widths = [
        7.8*mm,
        29.6*mm,
        29.6*mm,
        9.8*mm,
        9.8*mm,
        16.8*mm,
        16.8*mm,
        22.2*mm,
        32.4*mm
    ]

    header_row_height = [11.37*mm, 5.47*mm]

    # Build table data
    header_data = [
        [Paragraph(header, table_header_style) for header in headers],
        ['I', data.get('purpose', ''), '', '', '', '', '', '']
    ]

    table_data = []

    amount_row = [
        ['Amount in words:', '', data.get('amountInWords', ''), '', '', '', '', '', '']
    ]

    # Add item rows
    grand_total = 0
    for i, item in enumerate(items):
        qty = item.get('quantity', 0)
        unit_price = item.get('unitPrice', 0)
        total = qty * unit_price
        grand_total += total
        
        row = [
            str(i + 1),
            item.get('description', ''),
            item.get('unit', ''),
            str(qty),
            write_currency(unit_price),
            write_currency(total),
            item.get('brand', ''),
            item.get('note', '')
        ]
        table_data.append(row)
    
    # Add padding rows to minimum 34 or 30 items
    min_rows = 30 if len(items) <= 30 else 34
    padding_needed = max(0, min_rows - len(items))
    for j in range(padding_needed):
        row_num = len(items) + j + 1
        table_data.append([str(row_num), '', '', '', '', '', '', ''])
    
    # Total row
    table_data.append(['TOTAL', '', '', '', '', write_currency(grand_total), '', ''])
    
    # Create table
    header_cols_table = Table(header_data, colWidths=table_col_widths, rowHeights=header_row_height)
    items_table = Table(table_data, colWidths=table_col_widths, repeatRows=0)
    amount_table = Table(amount_row, colWidths=amount_col_widths)
    
    # Build table style
    table_style = TableStyle([
        # Data rows
        ('FONTNAME', (0, 0), (-1, -2), 'Arial Narrow'),
        ('FONTSIZE', (0, 0), (-1, -2), 7),
        ('ALIGN', (0, 0), (0, -2), 'CENTER'),  # No column center
        ('ALIGN', (1, 0), (1, -2), 'LEFT'),    # Description left
        ('ALIGN', (2, 0), (4, -2), 'CENTER'),  # Unit, Qty, Unit price center
        ('ALIGN', (5, 0), (5, -2), 'CENTER'),   # Total price center
        ('ALIGN', (6, 0), (7, -2), 'CENTER'), # Brand, Note center
        ('VALIGN', (0, 0), (-1, -2), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 1*mm),
        ('BOTTOMPADDING', (0,0), (-1,-1), 0),
        ('LEFTPADDING', (0,0), (-1,-1), 1*mm),
        ('RIGHTPADDING', (0,0), (-1,-1), 1*mm),
        ('GRID', (0, 0), (-1, -2), 0.5, colors.black),
        
        # Total row styling
        ('FONTNAME', (0, -1), (-1, -1), 'Arial Narrow Bold'),
        ('FONTSIZE', (0, -1), (-1, -1), 7),
        ('SPAN', (0, -1), (2, -1)),  # TOTAL spans A-C
        ('ALIGN', (0, -1), (2, -1), 'CENTER'),
        ('ALIGN', (3, -1), (-1, -1), 'RIGHT'),
        ('GRID', (3, -1), (-1, -1), 0.5, colors.black),
    ])

    header_cols_table_style = TableStyle([
        # Header row styling
        ('FONTNAME', (0, 0), (0, 0), 'Arial Bold'),
        ('FONTSIZE', (0, 0), (0, 0), 7),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('VALIGN', (0, 0), (-1, 0), 'MIDDLE'),
        ('GRID', (0, 0), (-1, 0), 0.5, colors.black),
        
        # Purpose row (index 1)
        ('FONTNAME', (0, 1), (-1, 1), 'Arial Narrow Bold'),
        ('FONTSIZE', (0, 1), (-1, 1), 7),
        ('ALIGN', (0, 1), (-1, 1), 'CENTER'),
        ('ALIGN', (1, 1), (1, 1), 'LEFT'),
        ('VALIGN', (0, 1), (-1, 1), 'MIDDLE'),
        ('TOPPADDING', (0,1), (-1,1), 1*mm),
        ('BOTTOMPADDING', (0,1), (-1,1), 0),
        ('LINEAFTER', (0, 1), (0, 1), 0.5, colors.black),
        ('BOX', (0, 1), (-1, 1), 0.5, colors.black),  # Thick border
    ])

    amount_row_style = TableStyle([
        # Amount in words row
        ('FONTNAME', (0, -1), (-1, -1), 'Arial Bold'),
        ('FONTSIZE', (0, -1), (-1, -1), 7),
        ('ALIGN', (0, -1), (-1, -1), 'LEFT'),
        ('BOX', (2, -1), (-1, -1), 1.5, colors.black),  # Thick border
        ('TOPPADDING', (0,0), (-1,-1), 1*mm),
        ('BOTTOMPADDING', (0,0), (-1,-1), 0),
    ])
    
    items_table.setStyle(table_style)
    header_cols_table.setStyle(header_cols_table_style)
    amount_table.setStyle(amount_row_style)
    flow.append(header_cols_table)
    flow.append(items_table)
    flow.append(amount_table)
    flow.append(Spacer(1, 3*mm))
    
    return flow

def build_approvals(data):
    """Build the approvals flow section."""
    flow = []

    # Date row
    request_date = data.get('requestDate', '')
    if request_date:
        try:
            date_obj = datetime.strptime(request_date, "%Y-%m-%d")
            date_str = date_obj.strftime("%d-%b-%Y")
        except:
            date_str = request_date
    else:
        date_str = ""
    
    date_data = [['', '', '', '', '', '', '', 'Date:', date_str]]
    date_table = Table(date_data, colWidths=[7.8*mm, 29.6*mm, 29.6*mm, 9.8*mm, 9.8*mm, 16.8*mm, 16.8*mm, 22.2*mm, 32.4*mm])
    date_table.setStyle(TableStyle([
        ('ALIGN', (7, 0), (7, 0), 'RIGHT'),
        ('ALIGN', (8, 0), (8, 0), 'CENTER'),
        ('FONTNAME', (7, 0), (8, 0), 'Arial Bold'),
        ('FONTSIZE', (7, 0), (8, 0), 7),
        ('TEXTCOLOR', (8, 0), (8, 0), colors.HexColor('#4472C4')),
    ]))
    flow.append(date_table)
    flow.append(Spacer(1, 8*mm))
    
    # Approval roles row
    approval_data = [['Prepared by', '', 'Checked by', '', 'Verified by', '', '', 'Approved by', '']]
    
    # Adjust spans for approval row
    approval_table = Table(approval_data, colWidths=[7.8*mm, 29.6*mm, 29.6*mm, 9.8*mm, 9.8*mm, 16.8*mm, 16.8*mm, 22.2*mm, 32.4*mm])
    approval_table.setStyle(TableStyle([
        ('SPAN', (0, 0), (1, 0)),  # Prepared by spans A-B
        ('SPAN', (4, 0), (5, 0)),  # Verified by spans E-F
        ('ALIGN', (0, 0), (0, 0), 'CENTER'),
        ('ALIGN', (2, 0), (2, 0), 'RIGHT'),
        ('ALIGN', (4, 0), (4, 0), 'RIGHT'),
        ('ALIGN', (7, 0), (7, 0), 'RIGHT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Arial Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 7),
    ]))
    flow.append(approval_table)
    
    return flow
