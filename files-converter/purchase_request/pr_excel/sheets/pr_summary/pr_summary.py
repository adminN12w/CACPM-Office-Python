import xlsxwriter

def write_summary_table(data: dict, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet):
    """Write the summary table for the PR Summary sheet."""

    # --- Formats ---
    summary_label = workbook.add_format({
        'valign': 'vcenter',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'bold': True,
    })

    summary_title = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'bold': True,
        'top': 6,
        'bottom': 6,
        'left': 6,
        'right': 6,
    })

    cols_subheaders_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'top': 6,
        'left': 1,
        'right': 1,
    })

    cols_subheaders_left_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'top': 6,
        'left': 6,
        'right': 1,
    })

    cols_subheaders_right_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'top': 6,
        'left': 1,
        'right': 6,
    })

    mr_col_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'top': 1,
        'bottom': 1,
        'left': 6,
        'right': 1,
    })

    remark_col_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'top': 1,
        'bottom': 1,
        'left': 1,
        'right': 6,
    })

    text_left = workbook.add_format({
        'align': 'left',
        'valign': 'vcenter',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'border': 1,
    })

    price_format = workbook.add_format({
        'align': 'right',
        'valign': 'vcenter',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'num_format': '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
        'border': 1,
    })

    total_row_left_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 12,
        'bold': True,
        'top': 6,
        'bottom': 6,
        'left': 6,
        'right': 1,
    })

    total_row_price_format = workbook.add_format({
        'align': 'right',
        'valign': 'vcenter',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'num_format': '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
        'top': 6,
        'bottom': 6,
        'left': 1,
        'right': 1,
    })

    total_row_right_format = workbook.add_format({
        'valign': 'vcenter',
        'font_name': 'Times New Roman',
        'font_size': 12,
        'bold': True,
        'top': 6,
        'bottom': 6,
        'left': 1,
        'right': 6,
    })

    # Define column widths
    column_widths = {
      'A': 16.14,
      'B': 20.14,
      'C': 19.86,
      'D': 13.43,
      'E': 14,
      'F': 14.71,
      'G': 18,
      'H': 19.71,
      'I': 19.71,
    }

    # --- Column widths (A–I = 0–8) ---
    # Apply column widths
    for col, width in column_widths.items():
      worksheet.set_column(f"{col}:{col}", width)

    # --- Row 0: Label "SUMMARY" ---
    worksheet.set_row(0, 20.25)
    worksheet.write(0, 0, "SUMMARY", summary_label)

    # --- Row 1: Title ---
    worksheet.set_row(1, 20)
    worksheet.merge_range(1, 0, 1, 8, "MATERIAL - ACTUAL COST", summary_title)

    # --- Row 2: Column subheaders ---
    worksheet.set_row(2, 18)
    worksheet.write(2, 0, "MR #",        cols_subheaders_left_format)
    worksheet.write(2, 1, "Category",    cols_subheaders_format)
    worksheet.merge_range(2, 2, 2, 5, "Description", cols_subheaders_format)
    worksheet.write(2, 6, "Total",       cols_subheaders_format)
    worksheet.merge_range(2, 7, 2, 8, "Remark", cols_subheaders_right_format)

    # --- Data rows ---
    reports = data.get("reports", [])
    for i, mr in enumerate(reports):
        current_row = 3 + i
        worksheet.set_row(current_row, 18)
        worksheet.write(current_row, 0, mr.get("label", ""), mr_col_format)
        worksheet.write(current_row, 1, mr.get("purpose", ""), text_left)
        worksheet.merge_range(current_row, 2, current_row, 5, mr.get("requestDescription", ""), text_left)
        worksheet.write(current_row, 6, mr.get("grandTotal", 0), price_format)
        worksheet.merge_range(current_row, 7, current_row, 8, mr.get("requestRemarks", ""), remark_col_format)

    # --- Total row ---
    total_row = 3 + len(reports)
    summary = data.get("summary", {})
    grand_total = summary.get("totalSpend", 0)

    worksheet.set_row(total_row, 18)
    worksheet.merge_range(total_row, 0, total_row, 5, "", workbook.add_format({
        'top': 6, 'bottom': 6, 'left': 6, 'right': 1,
    }))
    worksheet.write(total_row, 6, grand_total, total_row_price_format)
    worksheet.merge_range(total_row, 7, total_row, 8, "", total_row_right_format)

    # Return the next available row so write_budget_table can position itself
    return total_row + 1


def write_budget_table(data: dict, workbook: xlsxwriter.Workbook,
                       worksheet: xlsxwriter.worksheet, start_row: int):
    """
    Write the budget comparison table starting at start_row + 1 (one blank gap).

    Columns layout (A=0 … I=8):
      A–B  : blank gap / label
      C–D  : Contract Material BOQ (MBOQ)
      E–F  : Direct Material BOQ  (DMBOQ, -10%)
      G    : Material Actual
      H    : Remaining Budget
      I    : Remaining %
    """

    # --- Formats ---
    budget_header_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'top': 6,
        'bottom': 6,
        'left': 6,
        'right': 6,
    })

    budget_label_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'left',
        'font_name': 'Times New Roman',
        'font_size': 12,
        'top': 1,
        'bottom': 1,
    })

    budget_value_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'num_format': '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
        'top': 1,
        'bottom': 1,
    })

    budget_pct_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'right',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'num_format': '0.00%',
        'top': 1,
        'bottom': 1,
    })

    total_label_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'left',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'top': 1,
        'bottom': 1,
    })

    total_value_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'center',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'num_format': '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
        'top': 1,
        'bottom': 1,
    })

    total_pct_format = workbook.add_format({
        'valign': 'vcenter',
        'align': 'right',
        'font_name': 'Times New Roman',
        'font_size': 11,
        'num_format': '0.00%',
        'top': 1,
        'bottom': 1
    })

    # --- Pull data ---
    summary = data.get("summary", {})
    project = summary.get("project", {})
    budget_settings = project.get("budgetSettings", {})
    percentage = str(round(budget_settings.get("percentage", 0), 2))
    purposes = project.get("purposes", [])
    materials_actual = summary.get("materialsActual", [])

    # Build a lookup: purpose name → actualTotal
    actual_lookup = {
        item["purpose"]: item["actualTotal"]
        for item in materials_actual
    }

    # --- Header row ---
    header_row = start_row + 1          # leave one blank row as gap
    worksheet.set_row(header_row, 30)

    worksheet.merge_range(header_row, 2, header_row, 3, "Contract Material BOQ",  budget_header_format)
    worksheet.merge_range(header_row, 4, header_row, 5, f'Direct Material BOQ (-{percentage}%)', budget_header_format)
    worksheet.write(header_row, 6, "Material Actual",   budget_header_format)
    worksheet.write(header_row, 7, "Remaining Budget",  budget_header_format)
    worksheet.write(header_row, 8, "Remaining %",       budget_header_format)

    # --- Purpose rows ---
    for j, purpose in enumerate(purposes):
        row = header_row + 1 + j
        worksheet.set_row(row, 20)

        name       = purpose.get("name", "")
        mboq       = purpose.get("MBOQBudget", 0)
        dmboq      = purpose.get("DMBOQBudget", 0)
        actual     = actual_lookup.get(name, 0)
        remaining  = dmboq - actual
        pct        = (remaining / dmboq) if dmboq else 0

        worksheet.write(row, 0, "",       budget_label_format)
        worksheet.write(row, 1, name,       budget_label_format)
        worksheet.merge_range(row, 2, row, 3, mboq,      budget_value_format)
        worksheet.merge_range(row, 4, row, 5, dmboq,     budget_value_format)
        worksheet.write(row, 6, actual,     budget_value_format)
        worksheet.write(row, 7, remaining,  budget_value_format)
        worksheet.write(row, 8, pct,        budget_pct_format)

    # --- Grand total row ---
    total_row = header_row + 1 + len(purposes)
    worksheet.set_row(total_row, 25)

    total_mboq      = budget_settings.get("MBOQ", 0)
    total_dmboq     = budget_settings.get("DMBOQ", 0)
    total_actual    = summary.get("totalSpend", 0)
    total_remaining = total_dmboq - total_actual
    total_pct       = (total_remaining / total_dmboq) if total_dmboq else 0

    worksheet.write(total_row, 0, "",       total_label_format)
    worksheet.write(total_row, 1, "Total Amount",       total_label_format)
    worksheet.merge_range(total_row, 2, total_row, 3, total_mboq,       total_value_format)
    worksheet.merge_range(total_row, 4, total_row, 5, total_dmboq,      total_value_format)
    worksheet.write(total_row, 6, total_actual,         total_value_format)
    worksheet.write(total_row, 7, total_remaining,      total_value_format)
    worksheet.write(total_row, 8, total_pct,            total_pct_format)


def write_pr_summary(data: dict, workbook: xlsxwriter.Workbook,
                     worksheet: xlsxwriter.worksheet):
    """
    Create a PR Summary Excel sheet with summary table and budget table.

    Args:
        data: Dictionary matching the frontend data structure.
        workbook: Active xlsxwriter Workbook.
        worksheet: Target worksheet to write into.
    """
    if data is None:
        data = {}

    next_row = write_summary_table(data, workbook, worksheet)
    write_budget_table(data, workbook, worksheet, start_row=next_row)

    worksheet.set_paper(9)
    worksheet.set_page_view(2)
    worksheet.set_print_scale(81)
    worksheet.fit_to_pages(1, 0)
    worksheet.set_v_pagebreaks([8])
    worksheet.set_landscape()
    worksheet.center_horizontally()
    worksheet.set_margins(
        0.748031496062992,
        0.62992125984252,
        0.590551181102362,
        0.393700787401575,
    )
    worksheet.margin_header = 0.31496062992126
    worksheet.margin_footer = 0.31496062992126