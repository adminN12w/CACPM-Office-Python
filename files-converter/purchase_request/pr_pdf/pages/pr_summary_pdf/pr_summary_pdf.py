from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

FONT      = "Times-Roman"
FONT_BOLD = "Times-Bold"

THIN  = 0.5   # normal border
THICK = 1.8   # xlsxwriter border style 6 equivalent

WHITE = colors.white
BLACK = colors.black

# Excel column widths A–I (in character units)
RAW_WIDTHS = [16.14, 20.14, 19.86, 13.43, 14.0, 14.71, 18.0, 19.71, 19.71]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _col_widths(available_width: float) -> list:
    total = sum(RAW_WIDTHS)
    return [w / total * available_width for w in RAW_WIDTHS]


def _money(value) -> str:
    """Accounting-style dollar format."""
    if value is None or value == "":
        return "-"
    try:
        v = float(value)
    except (ValueError, TypeError):
        return str(value)
    if v < 0:
        return f"(${abs(v):,.2f})"
    return f"${v:,.2f}"


def _pct(value) -> str:
    try:
        return f"{float(value) * 100:.2f}%"
    except (ValueError, TypeError):
        return "-"


def _p(text, font=FONT, size=11, align=TA_CENTER, bold=False, leading=None):
    return Paragraph(
        str(text) if text is not None else "",
        ParagraphStyle(
            "tmp",
            fontName=FONT_BOLD if bold else font,
            fontSize=size,
            textColor=BLACK,
            alignment=align,
            leading=leading if leading is not None else size * 1.3,
            wordWrap="CJK",
        ),
    )


# ---------------------------------------------------------------------------
# Summary Table
# ---------------------------------------------------------------------------
def _summary_table(data: dict, col_w: list) -> list:
    flowables = []

    reports    = data.get("reports", [])
    summary    = data.get("summary", {})
    grand_total = f'{summary.get("totalSpend", 0):,.2f}'

    # "SUMMARY" label above the table
    flowables.append(
        Paragraph(
            "SUMMARY",
            ParagraphStyle("lbl", fontName=FONT_BOLD, fontSize=8.91,
                        leading=9, alignment=TA_LEFT, leftIndent=-6),
        )
    )
    flowables.append(Spacer(1, 2))

    # ---- Build rows ----
    # Row 0 : Title (spans all 9 cols)=
    inner_title_table = Table(
        [[_p("MATERIAL - ACTUAL COST", bold=True, size=8.91)]],
        colWidths=[sum(col_w)] # Spans the full width of the main table
    )
    inner_title_table.setStyle(TableStyle([
        ('LINEBELOW', (0, 0), (-1, -1), 0.5, BLACK), # The Inner Line
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ("TOPPADDING",    (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))

    title_row = [inner_title_table] + [""] * 8

    # Row 1 : Sub-headers
    hdr_row = [
        _p("MR #", size=8.91, leading=9),
        _p("Category", size=8.91, leading=9),
        _p("Description", size=8.91, leading=9),
        "", "", "",
        _p("Total", size=8.91, leading=9),
        _p("Remark", size=8.91, leading=9),
        ""
    ]

    table_data = [title_row, hdr_row]
    for mr in reports:
        money_val = f'{mr.get("grandTotal", 0):,.2f}'
        money_inner = Table(
                [['$', money_val]], 
                colWidths=[15, col_w[6] - 20] # Subtract padding
            )
            
        money_inner.setStyle(TableStyle([
            ('ALIGN', (0, 0), (0, 0), 'LEFT'),
            ('ALIGN', (1, 0), (1, 0), 'RIGHT'),
            ('LEFTPADDING', (0, 0), (-1, -1), 0),
            ('RIGHTPADDING', (0, 0), (-1, -1), 2),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
            ('TOPPADDING', (0, 0), (-1, -1), 0),
            ('FONTNAME', (0, 0), (-1, -1), FONT),
            ('FONTSIZE', (0, 0), (-1, -1), 8.91),
        ]))
        table_data.append([
            _p(mr.get("label", ""),              size=8.91, align=TA_CENTER),
            _p(mr.get("purpose", ""),            size=8.91, align=TA_LEFT),
            _p(mr.get("requestDescription", ""), size=8.91, align=TA_LEFT),
            "", "", "",
            money_inner,
            _p(mr.get("requestRemarks", ""),     size=8.91, align=TA_CENTER),
            "",
        ])

    total_inner = Table(
            [['$', grand_total]], 
            colWidths=[15, col_w[6] - 20] # Subtract padding
        )
        
    total_inner.setStyle(TableStyle([
        ('ALIGN', (0, 0), (0, 0), 'LEFT'),
        ('ALIGN', (1, 0), (1, 0), 'RIGHT'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('FONTNAME', (0, 0), (-1, -1), FONT),
        ('FONTSIZE', (0, 0), (-1, -1), 8.91),
    ]))
    total_row_idx = 2 + len(reports)
    table_data.append(["", "", "", "", "", "", total_inner, "", ""])

    # ---- Style ----
    cmds = [
        # Defaults
        ("FONTNAME",      (0, 0), (-1, -1), FONT),
        ("FONTSIZE",      (0, 0), (-1, -1), 11),
        ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND",    (0, 0), (-1, -1), WHITE),
        ("TOPPADDING",    (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("LEFTPADDING",   (0, 0), (-1, -1), 4),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 4),

        # Title row
        ("SPAN",      (0, 0), (8, 0)),
        ("ALIGN",     (0, 0), (8, 0), "CENTER"),
        ("VALIGN",     (0, 0), (8, 0), "MIDDLE"),
        ("FONTNAME",  (0, 0), (8, 0), FONT_BOLD),
        ("BOX",       (0, 0), (8, 0), 0.5, BLACK),
        ("ROWHEIGHT", (0, 0), (0, 0), 12),
        ("TOPPADDING",    (0, 0), (8, 0), 3),
        ("BOTTOMPADDING", (0, 0), (8, 0), 2),

        # Sub-header row
        ("SPAN",         (2, 1), (5, 1)),
        ("SPAN",         (7, 1), (8, 1)),
        ("LINEABOVE",    (0, 1), (-1, 1), 0.5, BLACK),
        ("LINEBEFORE",   (0, 1), (0,  1), 0.5, BLACK),
        ("LINEAFTER",    (-1, 1), (-1, 1), 0.5, BLACK),
        ("INNERGRID",    (0, 1), (-1, 1), 0.5,  BLACK),
        ("ROWHEIGHT",    (1, 1), (1, 1), 12),
        ("TOPPADDING",    (0, 1), (8, 1), 0),
        ("BOTTOMPADDING", (0, 1), (8, 1), 1.5),

        # Total row outer borders
        ("SPAN",       (0, total_row_idx), (5, total_row_idx)),
        ("SPAN",       (7, total_row_idx), (8, total_row_idx)),
        ("LINEABOVE",  (0, total_row_idx), (-1, total_row_idx), 0.5, BLACK),
        ("LINEBELOW",  (0, total_row_idx), (-1, total_row_idx), 0.5, BLACK),
        ("LINEBEFORE", (0, total_row_idx), (0,  total_row_idx), 0.5, BLACK),
        ("LINEAFTER",  (-1, total_row_idx), (-1, total_row_idx), 0.5, BLACK),
        ("INNERGRID",  (0, total_row_idx), (-1, total_row_idx), 0.5,  BLACK),
    ]

    # Data rows
    for i in range(2, total_row_idx):
        cmds += [
            ("SPAN",       (2, i), (5, i)),
            ("SPAN",       (7, i), (8, i)),
            ("INNERGRID",  (0, i), (-1, i), THIN,  BLACK),
            ("LINEABOVE", (0, i), (8, i), 0.5, BLACK),
            ("LINEBEFORE", (0, i), (0,  i), THIN, BLACK),
            ("LINEAFTER",  (0, i), (8, i), THIN, BLACK),
            ("ROWHEIGHT",  (i, i), (i, i), 14),
            ("TOPPADDING",    (0, i), (8, i), 1),
            ("BOTTOMPADDING", (0, i), (8, i), 1.5),
        ]

    t = Table(table_data, colWidths=col_w, repeatRows=2)
    t.setStyle(TableStyle(cmds))

    # --- THE DOUBLE BORDER WRAPPER ---
    # Put the main table inside a 1x1 container table
    outer_wrapper = Table([[t]], colWidths=[sum(col_w) + 4]) 
    
    outer_wrapper.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.5, BLACK),  # The "Outer" Line
        ('LEFTPADDING', (0, 0), (-1, -1), 2),   # The Gap
        ('RIGHTPADDING', (0, 0), (-1, -1), 2),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
    ]))

    flowables.append(outer_wrapper)
    return flowables


# ---------------------------------------------------------------------------
# Budget Table
# ---------------------------------------------------------------------------

def _budget_table(data: dict, col_w: list) -> list:
    flowables = []
    flowables.append(Spacer(1, 16))

    budget_table_cols_w = [
        col_w[0],
        col_w[1],
        col_w[2] + col_w[3],
        col_w[4] + col_w[5],
        col_w[6],
        col_w[7],
        col_w[8]
    ]

    summary         = data.get("summary", {})
    project         = summary.get("project", {})
    budget_settings = project.get("budgetSettings", {})
    percentage      = str(round(budget_settings.get("percentage", 0), 2))
    purposes        = project.get("purposes", [])
    materials_actual = summary.get("materialsActual", [])

    actual_lookup = {item["purpose"]: item["actualTotal"] for item in materials_actual}

    hdr_titles = [
        "Contract Material BOQ",
        f"Direct Material BOQ (-{percentage}%)",
        "Material Actual",
        "Remaining Budget",
        "Remaining %",
    ]

    # Header row
    hdr = []
    for i in range(len(hdr_titles)):
        inner_table = [[_p(hdr_titles[i], size=8.91)]]
        hdr.append(inner_table)

    inner_hdr_table = Table([hdr], colWidths=budget_table_cols_w[2:7])
    inner_hdr_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, 0), 0.5, BLACK),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ("TOPPADDING",    (0, 0), (-1, 0), 1),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 1),
        ("LEFTPADDING",   (0, 0), (-1, -1), 2),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 2),
        ("ROWHEIGHT", (0, 0), (0, 0), 28),
        ("LINEAFTER", (0, 0), (0, 0), 0.5, BLACK),
        ("LINEAFTER", (1, 0), (3, 0), 0.5, BLACK),
        ("LINEBEFORE", (1, 0), (3, 0), 0.5, BLACK),
        ("LINEBEFORE", (-1, 0), (-1, 0), 0.5, BLACK),
    ]))
    outer_hdr_table = Table([["", "", inner_hdr_table]], colWidths=[col_w[0], col_w[1], sum(budget_table_cols_w[2:7]) + 4])
    outer_hdr_table.setStyle(TableStyle([
        ('GRID', (2, 0), (2, 0), 0.5, BLACK),
        ('LEFTPADDING', (0, 0), (-1, -1), 2),
        ('RIGHTPADDING', (0, 0), (-1, -1), 2),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
    ]))
    flowables.append(outer_hdr_table)
    flowables.append(Spacer(1, 0.5))

    table_data = []

    for purpose in purposes:
        name      = purpose.get("name", "")
        mboq      = purpose.get("MBOQBudget", 0)
        dmboq     = purpose.get("DMBOQBudget", 0)
        actual    = actual_lookup.get(name, 0)
        remaining = dmboq - actual
        pct       = (remaining / dmboq) if dmboq else 0

        table_data.append([
            "",
            _p(name,           align=TA_LEFT,  size=8.91),
            _p(_money(mboq),   align=TA_RIGHT, size=8.91),
            _p(_money(dmboq),  align=TA_RIGHT, size=8.91),
            _p(_money(actual),    align=TA_RIGHT, size=8.91),
            _p(_money(remaining), align=TA_RIGHT, size=8.91),
            _p(_pct(pct),         align=TA_RIGHT, size=8.91),
        ])

    # Grand total row
    total_mboq      = budget_settings.get("MBOQ", 0)
    total_dmboq     = budget_settings.get("DMBOQ", 0)
    total_actual    = summary.get("totalSpend", 0)
    total_remaining = total_dmboq - total_actual
    total_pct       = (total_remaining / total_dmboq) if total_dmboq else 0

    total_row_idx = 1 + len(purposes)
    table_data.append([
        "",
        _p("Total Amount",           align=TA_LEFT,  size=8.91),
        _p(_money(total_mboq),       align=TA_RIGHT, size=8.91),
        _p(_money(total_dmboq),      align=TA_RIGHT, size=8.91),
        _p(_money(total_actual),     align=TA_RIGHT, size=8.91),
        _p(_money(total_remaining),  align=TA_RIGHT, size=8.91),
        _p(_pct(total_pct),          align=TA_RIGHT, size=8.91),
    ])

    cmds = [
        ("FONTNAME",      (0, 0), (-1, -1), FONT),
        ("FONTSIZE",      (0, 0), (-1, -1), 8.91),
        ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND",    (0, 0), (-1, -1), WHITE),
        ("TOPPADDING",    (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING",    (0, 0), (-1, 0), 1),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 1),
        ("LEFTPADDING",   (0, 0), (-1, -1), 2),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 2),
    ]

    for i in range(0, total_row_idx + 1):
        cmds += [
            ("ROWHEIGHT",    (i, i), (i, i), 22),
            ("LINEBELOW", (0, i), (-1, i), THIN, BLACK),
        ]

    t = Table(table_data, colWidths=budget_table_cols_w)
    t.setStyle(TableStyle(cmds))
    flowables.append(t)
    return flowables


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def fill_pr_summary_pdf(data: dict, output_path: str):
    """
    Generate a landscape A4 PDF mirroring the Excel PR Summary sheet.

    Args:
        data:        Same dict structure consumed by write_pr_summary().
        output_path: Destination file path.
    """
    if data is None:
        data = {}

    page_w, page_h = landscape(A4)

    # Match Excel margins (Excel values in inches)
    left_margin   = 0.748 * inch
    right_margin  = 0.630 * inch
    top_margin    = 0.591 * inch
    bottom_margin = 0.394 * inch

    doc = SimpleDocTemplate(
        output_path,
        pagesize=landscape(A4),
        leftMargin=left_margin,
        rightMargin=right_margin,
        topMargin=top_margin,
        bottomMargin=bottom_margin,
    )

    available_width = page_w - left_margin - right_margin
    col_w = _col_widths(available_width)

    flow = []
    flow.extend(_summary_table(data, col_w))
    flow.extend(_budget_table(data, col_w))

    doc.build(flow)