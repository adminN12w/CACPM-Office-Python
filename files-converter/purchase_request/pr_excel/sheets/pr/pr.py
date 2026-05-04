import xlsxwriter
from io import BytesIO
import os
from datetime import datetime

# Create a global or class-level cache
format_cache = {}

def text_format(align: str, workbook: xlsxwriter.Workbook, num_format: str = 'normal'):
  # Create a unique key for this specific combination
  key = f"{align}_{num_format}"
  
  # If we already made this format, just return it!
  if key in format_cache:
    return format_cache[key]
  
  # Otherwise, create it and save it in the cache
  fmt_props = {
    'align': align,
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12,
  }
  
  if num_format != 'normal':
    fmt_props['num_format'] = num_format
      
  new_format = workbook.add_format(fmt_props)
  format_cache[key] = new_format
  return new_format

def write_pr_header(data: dict, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet):
  """
  Write PR header section to worksheet.

  Args:
    data: Dictionary containing PR data (projectName, label, purpose, etc.)
    workbook: The xlsxwriter Workbook object
    worksheet: The xlsxwriter Worksheet object to write to
  """
  # Define column widths
  column_widths = {
    'A': 5.29,
    'B': 20,
    'C': 25.86,
    'D': 7,
    'E': 7,
    'F': 13,
    'G': 13,
    'H': 17.71,
    'I': 22.14,
  }

  # Apply column widths
  for col, width in column_widths.items():
    worksheet.set_column(f"{col}:{col}", width)

  # Set row heights for first 3 rows
  for row in range(12):
    worksheet.set_row(row, 20)

  # Insert logo at far left of merged cell A1:G3
  logo_path = os.path.join(os.path.dirname(__file__), '..', '..', 'assets', 'cacpm_logo.png')
  worksheet.insert_image('A1', logo_path, {
    'x_offset': 5,      # 5px padding from left
    'y_offset': 5,      # 5px padding from top
    'x_scale': 0.3,     # Adjust these to reach your target size
    'y_scale': 0.3,     # (e.g., 0.5 = 50% of original size)
    'object_position': 1 # 1 = Move and size with cells, 2 = Move but don't size
  })

  # Create formats
  merge_format = workbook.add_format({
    'border': 1,
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial Black',
    'font_size': 18,
    'bold': True,
    'font_color': '#595959'
  })

  border_format_left = workbook.add_format({
    'border': 1,
    'align': 'left',
    'valign': 'vcenter',
    'bold': True,
    'font_name': 'Arial',
    'font_size': 12
  })

  border_format_center = workbook.add_format({
    'border': 1,
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 12
  })

  border_top = workbook.add_format({
    'bottom': 0,      # No border (default)
    'right': 0,       # No border (default)
    'left': 0,        # No border (default)
    'top': 2,         # Thin solid line
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 11,
    'indent': 1
  })

  border_top_left = workbook.add_format({
    'bottom': 0,      # No border (default)
    'right': 0,       # No border (default)
    'left': 2,        # Thin solid line
    'top': 2,         # Thin solid line
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 12
  })

  border_top_right = workbook.add_format({
    'bottom': 0,      # No border (default)
    'right': 2,       # Thin solid line
    'left': 0,        # No border (default)
    'top': 2,         # Thin solid line
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 12
  })

  border_bottom = workbook.add_format({
    'bottom': 2,      # Thin solid line
    'right': 0,       # No border (default)
    'left': 0,        # No border (default)
    'top': 0,         # No border (default)
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 11,
    'indent': 1
  })
  
  border_bottom_left = workbook.add_format({
    'bottom': 2,      # Thin solid line
    'right': 0,       # No border (default)
    'left': 2,        # Thin solid line
    'top': 0,         # No border (default)
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 12
  })

  border_bottom_right = workbook.add_format({
    'bottom': 2,      # Thin solid line
    'right': 2,       # Thin solid line
    'left': 0,        # No border (default)
    'top': 0,         # No border (default)
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 12
  })

  label_left_format = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12
  })

  label_center_format = workbook.add_format({
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12
  })

  value_left_format = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12,
    'num_format': '":" @'
  })

  value_left_format_date = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12,
    'num_format': '":" [$-en-US]mmmm d, yyyy;@'
  })

  size9 = workbook.add_format({'font_size': 9, 'font_name': 'Arial'})

  # Merge cells A1:G3 and write "Purchase Request"
  worksheet.merge_range('A1:G3', '                 PURCHASE REQUEST', merge_format)

  # Write pre-defined labels to cells H1-H3 and I1-I3 with borders
  worksheet.write('H1', 'Code:', border_format_left)
  worksheet.write('H2', 'Revision:', border_format_left)
  worksheet.write('H3', 'Effective Date:', border_format_left)
  worksheet.write('I1', 'ADMIN-PR.03-FO.01', border_format_center)
  worksheet.write('I2', '01', border_format_center)
  worksheet.write('I3', '01/10/2023', border_format_center)

  labels = ['Project name', 'Purpose of Procurement', 'Request Date', 'Place to be delivered']

  for row in range(5, 9):
    worksheet.merge_range(f'A{row}:B{row}', labels[row-5], label_left_format)

  # Convert requestDate string to date object
  request_date = datetime.strptime(data.get('requestDate', ''), "%Y-%m-%d")

  headers_list = [
    (data.get('projectName', ''), value_left_format),
    (data.get('purpose', ''), value_left_format),
    (request_date, value_left_format_date),
    (data.get('deliveryPlace', ''), value_left_format)
  ]

  # Loop through the headers_list
  for i, (value, fmt) in enumerate(headers_list):
    row_num = 4 + i  # Starts at 5, then 6, etc.
    worksheet.write(row_num, 2, value, fmt)  # Column 2 is 'C'

  # Write actual data to cols
  worksheet.write('G5', data.get('label', ''), label_center_format)

  # Categories parts
  category_cols = ['A', 'B', 'E', 'H', 'I']
  for col in category_cols:
    if col == 'A':
      worksheet.write(f'{col}10', '', border_top_left)
      worksheet.write(f'{col}11', '', border_bottom_left)
    elif col == 'I':
      worksheet.write(f'{col}10', '', border_top_right)
      worksheet.write(f'{col}11', '', border_bottom_right)
    else:
      worksheet.write(f'{col}10', '', border_top)
      worksheet.write(f'{col}11', '', border_bottom)

  categories = data.get('categories', {})
  categories_key = ['construction', 'admin', 'materials', 'services']
  categories_label = ['Construction', 'Admin', 'Materials', 'Services']
  categories_selected = []
  # for key in categories_key:
  for i in range(len(categories_key)):
    if categories.get(categories_key[i], '') == 'true':
      categories_selected.append(f' ☑ {categories_label[i]}')
    else:
      categories_selected.append(f' ☐ {categories_label[i]}')

  worksheet.merge_range('C10:D10', categories_selected[0], border_top)
  worksheet.merge_range('C11:D11', categories_selected[1], border_bottom)
  worksheet.merge_range('F10:G10', categories_selected[2], border_top)
  worksheet.merge_range('F11:G11', categories_selected[3], border_bottom)

def write_pr_table(data: dict, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet):
  row_height = 52
  worksheet.set_row(12, row_height) # Zero based Index, set row 13 height
  worksheet.set_row(13, 25) # Zero based Index, set row 14 height

  border_center = workbook.add_format({
    'border': 1,
    'align': 'center',
    'valign': 'vcenter',
    'bold': True,
    'font_name': 'Arial',
    'font_size': 12
  })

  border_left = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'bold': True,
    'font_name': 'Arial Narrow',
    'font_size': 12,
    'indent': 1
  })

  text_center = workbook.add_format({
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12,
    'border': 1
  })

  total_format = workbook.add_format({
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 12,
    'bold': True
  })

  total_text_format = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12,
    'num_format': '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
    'border': 1,
    'bold': True
  })

  amount_words_format = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 12,
    'bold': True
  })

  amount_words_text_format = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 11,
    'bold': True,
    'border': 2,
    'indent': 0.5
  })

  text_left = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12,
    'border': 1
  })

  price_format = workbook.add_format({
    'align': 'left',
    'valign': 'vcenter',
    'font_name': 'Arial Narrow',
    'font_size': 12,
    'num_format': '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
    'border': 1
  })

  worksheet.merge_range('B13:C13', 'Description', border_center)

  cols_subheaders = ['A', 'D', 'E', 'F', 'G', 'H', 'I']
  cols_subheader_values = ['No', 'Unit', 'Qty', 'Unit price', 'Total price', 'Brand', 'Note']
  for col, value in zip(cols_subheaders, cols_subheader_values):
    worksheet.write(f'{col}13', value, border_center)

  worksheet.write('A14', 'I', border_center)
  worksheet.write('B14', data.get('purpose', ''), border_left)

  start_row = 14
  items = data.get('items', [])
  
  # 1. Calculate how many items we have vs how many we want for a "full" look
  num_items = len(items)
  min_required_rows = 30 if num_items <= 30 else 34
  # If num_items is 30 or less, we want 30 rows. If num_items is more than 30, we want 34 rows.
  padding_rows = max(0, min_required_rows - num_items)
  python_grand_total = 0

  # 2. Iterate through ACTUAL items
  for i, item in enumerate(items):
    current_row = start_row + i
    worksheet.set_row(current_row, 25)
    
    worksheet.write(current_row, 0, i + 1, text_center)
    worksheet.merge_range(current_row, 1, current_row, 2, item.get('description', ''), text_left)
    worksheet.write(current_row, 3, item.get('unit', ''), text_center)
    worksheet.write(current_row, 4, item.get('quantity', 0), text_center)
    worksheet.write(current_row, 5, item.get('unitPrice', 0), price_format)
    
    total = item.get('quantity', 0) * item.get('unitPrice', 0)
    python_grand_total += total
    worksheet.write(current_row, 6, total, price_format)
    worksheet.write(current_row, 7, item.get('brand', ''), text_center)
    worksheet.write(current_row, 8, item.get('note', ''), text_center)

  # 3. Insert EMPTY rows for padding
  for j in range(padding_rows):
    # current_row starts after the last real item
    row_idx = start_row + num_items + j
    worksheet.set_row(row_idx, 25)
    
    # Write empty cells with borders to maintain the table structure
    worksheet.write(row_idx, 0, num_items + j + 1, text_center) # Continue No.
    worksheet.merge_range(row_idx, 1, row_idx, 2, '', text_left) # Empty Desc
    
    # Fill remaining columns with empty strings but keeping the border format
    for col in range(3, 9):
      fmt = price_format if col in [5, 6] else text_center
      worksheet.write(row_idx, col, '', fmt)

  # 4. Update the Total Row calculation
  # It should now be based on the TOTAL rows (items + padding)
  total_row = start_row + num_items + padding_rows
  accum_up_to = start_row + num_items
  amount_words_row = total_row + 1

  worksheet.set_row(total_row, 25)
  worksheet.set_row(amount_words_row, 25)
  worksheet.merge_range(total_row, 0, total_row, 2, 'TOTAL', total_format)

  empty_cols = [3, 4, 5, 7, 8]
  for col in empty_cols:
    worksheet.write(total_row, col, '', border_center)

  worksheet.write_formula(total_row, 6, f'=SUM(G15:G{accum_up_to})', total_text_format, python_grand_total)

  worksheet.merge_range(amount_words_row, 0, amount_words_row, 1, 'Amount in words :', amount_words_format)
  worksheet.merge_range(amount_words_row, 2, amount_words_row, 8, data.get('amountInWords', ''), amount_words_text_format)

  return amount_words_row

def write_pr_approvalsflow(data: dict, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet, last_row: int):
  date_row = last_row + 2
  approvals_row = date_row + 2

  for row in range(last_row, approvals_row + 1):
    worksheet.set_row(row, 25)

  right_align_format = workbook.add_format({
    'align': 'right',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 11,
    'bold': True
  })

  date_value_format = workbook.add_format({
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 11,
    'font_color': '#4472C4',
    'bold': True,
    'num_format': '[$-en-US]d"-"mmm"-"yyyy;@'
  })

  prepared_by_format = workbook.add_format({
    'align': 'center',
    'valign': 'vcenter',
    'font_name': 'Arial',
    'font_size': 12,
    'bold': True
  })

  request_date = datetime.strptime(data.get('requestDate', ''), "%Y-%m-%d")

  worksheet.write(date_row, 7, 'Date: ', right_align_format)
  worksheet.write(date_row, 8, request_date, date_value_format)

  worksheet.merge_range(approvals_row, 0, approvals_row, 1, 'Prepared by', prepared_by_format)
  worksheet.write(approvals_row, 2, 'Checked by', right_align_format)
  worksheet.merge_range(approvals_row, 4, approvals_row, 5, 'Verified by', right_align_format)
  worksheet.write(approvals_row, 7, 'Approved by', right_align_format)

def write_pr_excel(data: dict, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet):
  """
  Create a PR Excel file with header section.

  Args:
    data: Dictionary containing PR data. If None, empty strings are used.

  Returns:
    BytesIO: Excel file as bytes buffer
  """
  if data is None:
    data = {}

  write_pr_header(data, workbook, worksheet)
  last_row = write_pr_table(data, workbook, worksheet)
  write_pr_approvalsflow(data, workbook, worksheet, last_row)

  worksheet.set_paper(9)
  # worksheet.fit_to_pages(1, 0)
  worksheet.set_print_scale(62)
  worksheet.set_page_view(2)
  worksheet.center_horizontally()

  # 1. Figure out how many rows you actually have
  last_row = 14 + len(data.get('items', []))

  # 2. Create the list of breaks (50, 100, 150...)
  # range(start, stop, step)
  breaks = list(range(50, last_row, 50))

  # 3. Apply them to the sheet
  worksheet.set_h_pagebreaks(breaks)