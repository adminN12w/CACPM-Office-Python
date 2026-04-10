import xlsxwriter

def write_summary_table (data: dict, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet):
  """
  Write the summary table for the PR Summary sheet.
  """
  summary_label = workbook.add_format({
    'valign': 'bottom',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'bold': True,
  })

  summary_title = workbook.add_format({
    'valign': 'vcenter',
    'align': 'center',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'bold': True,
    'top': 1
  })

  cols_subheaders_format = workbook.add_format({
    'valign': 'vcenter',
    'align': 'center',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'bold': True,
    'top': 6, # Two thin parallel lines
    'bottom': 6, # Two thin parallel lines
    'left': 1, # Thin line
    'right': 1, # Thin line
  })
  
  cols_subheaders_left_format = workbook.add_format({
    'valign': 'vcenter',
    'align': 'center',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'bold': True,
    'top': 6, # Two thin parallel lines
    'bottom': 6, # Two thin parallel lines
    'left': 6, # Two thin parallel lines
    'right': 1, # Thin line
  })

  cols_subheaders_right_format = workbook.add_format({
    'valign': 'vcenter',
    'align': 'center',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'bold': True,
    'top': 6, # Two thin parallel lines
    'bottom': 6, # Two thin parallel lines
    'left': 1, # Thin line
    'right': 6, # Two thin parallel lines
  })

  mr_col_format = workbook.add_format({
    'valign': 'vcenter',
    'align': 'center',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'top': 1, # Thin line
    'bottom': 1, # Thin line
    'left': 6, # Two thin parallel lines
    'right': 1, # Thin line
  })

  remark_col_format = workbook.add_format({
    'valign': 'vcenter',
    'align': 'center',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'top': 1, # Thin line
    'bottom': 1, # Thin line
    'left': 1, # Thin line
    'right': 6, # Two thin parallel lines
  })

  text_center = workbook.add_format({
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'border': 1
  })

  text_left = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'border': 1
  })

  price_format = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Times New Roman',
    'font_size': 12,
    'num_format': '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
    'border': 1
  })

  column_widths = 15

  # Apply column widths
  for i in range(9):
    worksheet.set_column(i, i, column_widths)

  worksheet.set_row(0, 25)
  worksheet.write(0, 0, "SUMMARY", summary_label)

  worksheet.set_row(1, 25)
  worksheet.merge_range(1, 0, 1, 8, "MATERIAL - ACTUAL COST", summary_title)

  worksheet.set_row(2, 30)
  cols_subheaders = ["MR #", "Category", "Total", "Remark"]
  cols_subheaders_idx = ['A', 'B', 'H', 'I']
  worksheet.merge_range(2, 2, 2, 6, "Description", cols_subheaders_format)
  for col, value in zip(cols_subheaders_idx, cols_subheaders):
    if col == 'A':
      worksheet.write(f'{col}3', value, cols_subheaders_left_format)
    elif col == 'I':
      worksheet.write(f'{col}3', value, cols_subheaders_right_format)
    else:
      worksheet.write(f'{col}3', value, cols_subheaders_format)

  mr_data = data.get("reports", [])

  for i, mr in enumerate(mr_data):
    current_row = 3 + i
    worksheet.set_row(current_row, 21)
    worksheet.write(current_row, 0, mr.get('label', ''), mr_col_format)
    worksheet.write(current_row, 1, mr.get('purpose', ''), text_center)
    worksheet.merge_range(current_row, 2, current_row, 6, mr.get('requestDescription', ''), text_left)
    worksheet.write(current_row, 7, mr.get('grandTotal', 0), price_format)
    worksheet.write(current_row, 8, mr.get('requestRemarks', ''), remark_col_format)

def write_budget_table (data: dict, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet):
  """
  Write the budget table for the PR Summary sheet.
  """
  pass

def write_pr_summary (data: dict, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet):
  """
  Create a PR Summary Excel file with header section.

  Args:
      data: Dictionary containing PR data. If None, empty strings are used.

  Returns:
      None
  """
  if data is None:
      data = {}

  write_summary_table(data, workbook, worksheet)
  write_budget_table(data, workbook, worksheet)

  worksheet.set_paper(9) # Set to be A4
  worksheet.set_page_view(2)
  worksheet.set_v_pagebreaks([8]) # Set page break vertically at col I
  worksheet.set_h_pagebreaks([26]) # Set page break horizontally at row 26
  worksheet.set_landscape() # Set landscape orientation
  worksheet.center_horizontally() # Set center horizontally
  worksheet.set_margins(0.393700787401575, 0.393700787401575, 0.590551181102362, 0.393700787401575) # Set margins
  worksheet.margin_header = 0.31496062992126 # Set header margin
  worksheet.margin_footer = 0.31496062992126 # Set footer margin