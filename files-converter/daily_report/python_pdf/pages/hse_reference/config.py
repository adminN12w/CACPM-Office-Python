# HSE PDF Reference Configuration
# Similar to excel/generators/common/config.py but adapted for PDF

# PDF Layout Constants
PDF_IMAGE_HEIGHT = 267  # Points (from Excel config)
PDF_FOOTER_HEIGHT = 20   # Points  
PDF_PADDING_HEIGHT = 15  # Points

# Two-column layout (similar to Excel's DATA_COLUMNS = [2, 4])
PDF_IMAGE_COLUMNS = [0, 1]  # 0-based indices for ReportLab
PDF_FOOTER_COLUMNS = [0, 1]

# Entry block structure
ENTRY_BLOCK_ROWS = 4  # padding, image, padding, footer
ENTRIES_PER_PAGE = 4   # Same as Excel

# Page dimensions
PAGE_WIDTH = 841.89    # A4 landscape width in points
PAGE_HEIGHT = 595.27   # A4 landscape height in points
PAGE_MARGIN = 50       # Points

# Image dimensions matching Excel (inches to points conversion)
EXCEL_IMAGE_HEIGHT_INCHES = 3.7
EXCEL_IMAGE_WIDTH_INCHES = 4.93
EXCEL_IMAGE_HEIGHT_POINTS = EXCEL_IMAGE_HEIGHT_INCHES * 72  # 72 points per inch
EXCEL_IMAGE_WIDTH_POINTS = EXCEL_IMAGE_WIDTH_INCHES * 72

# Column widths (adjust for two-column layout)
# Update column width to match image dimensions
COLUMN_WIDTH = EXCEL_IMAGE_WIDTH_POINTS  # Use the same width as images
COLUMN_GAP = 50  # Points between columns