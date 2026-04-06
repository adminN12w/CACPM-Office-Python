from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Image
import io
import base64
import requests
from PIL import Image as PILImage
from .config import *
import hashlib

DPI = 96
MM_TO_PX = DPI / 25.4  # 1mm in pixels at 96dpi

# Get standard styles
styles = getSampleStyleSheet()

# Custom styles for HSE reference
hse_title_style = styles['Heading1']
hse_title_style.fontSize = 14
hse_title_style.leading = 16
hse_title_style.spaceAfter = 12

section_header_style = styles['Heading2']
section_header_style.fontSize = 8
section_header_style.leading = 8
section_header_style.alignment = 1

footer_style = styles['Normal'].clone('footer_style')
footer_style.fontSize = 8
footer_style.leading = 8
footer_style.alignment = 1  # Center

na_style = styles['Normal'].clone('na_style')
na_style.fontSize = 12
na_style.leading = 12
na_style.alignment = 1  # Center
na_style.textColor = colors.black

# Define the Image Table Style
image_table_style = TableStyle([
    ('GRID', (0, 0), (-1, -1), 1, colors.black),
    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
    ('LEFTPADDING', (0, 0), (-1, -1), 5),
    ('RIGHTPADDING', (0, 0), (-1, -1), 5),
    ('TOPPADDING', (0, 0), (-1, -1), 5),
    ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
])

# Define the Footer Table Style
footer_table_style = TableStyle([
    ('GRID', (0, 0), (-1, -1), 1, colors.black),
    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ('BACKGROUND', (0, 0), (-1, -1), colors.whitesmoke), # Optional: light gray for footers
    ('LEFTPADDING', (0, 0), (-1, -1), 5),
    ('RIGHTPADDING', (0, 0), (-1, -1), 5),
    ('TOPPADDING', (0, 0), (-1, -1), 0.5*mm),
    ('BOTTOMPADDING', (0, 0), (-1, -1), 1*mm),
])

def prepare_entry_block():
    """
    Creates a 4-row entry block structure for PDF.
    Returns a list of 4 Table objects: padding, image, padding, footer
    """
    block = []
    
    # Row 1: Top padding
    padding_table = Table([["", ""]], colWidths=[COLUMN_WIDTH, COLUMN_WIDTH])
    padding_table.setStyle(TableStyle([
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    block.append(padding_table)
    
    # Row 2: Image row (main content)
    image_table = Table([["", ""]], colWidths=[COLUMN_WIDTH, COLUMN_WIDTH], rowHeights=[PDF_IMAGE_HEIGHT])
    image_table.setStyle(TableStyle([
        ('LEFTPADDING', (0, 0), (-1, -1), 5),
        ('RIGHTPADDING', (0, 0), (-1, -1), 5),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
    ]))
    block.append(image_table)
    
    # Row 3: Bottom padding
    padding_table2 = Table([["", ""]], colWidths=[COLUMN_WIDTH, COLUMN_WIDTH])
    padding_table2.setStyle(TableStyle([
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    block.append(padding_table2)
    
    # Row 4: Footer row
    footer_table = Table([["", ""]], colWidths=[COLUMN_WIDTH, COLUMN_WIDTH], rowHeights=[PDF_FOOTER_HEIGHT])
    footer_table.setStyle(TableStyle([
        ('LEFTPADDING', (0, 0), (-1, -1), 5),
        ('RIGHTPADDING', (0, 0), (-1, -1), 5),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
    ]))
    block.append(footer_table)
    
    return block

def write_footers(entry): # Removed the 'footer_table' argument
    footers = entry.get("footers", [])
    footer_content = []
    
    for text in footers[:2]:
        # Wrap in Paragraph for wrapping
        footer_content.append(Paragraph(text, footer_style))
        
    while len(footer_content) < 2:
        footer_content.append(Paragraph("", footer_style))
        
    return footer_content # Just return the list!

def process_and_insert_images(entry, image_cache=None, img_width=75*mm, img_height=53*mm):
    if image_cache is None:
        image_cache = {}

    images = entry.get("images", [])
    image_content = []

    target_width_px  = int((img_width  / mm) * MM_TO_PX)
    target_height_px = int((img_height / mm) * MM_TO_PX)

    for img_source in images[:2]:
        if not img_source:
            image_content.append(Paragraph("N/A", na_style))
            continue

        try:
            cache_key = _make_cache_key(img_source, target_width_px, target_height_px)

            if cache_key in image_cache:
                # Cache hit — already resized JPEG bytes, skip all processing
                jpeg_bytes = image_cache[cache_key]
            else:
                # Cache miss — full pipeline
                raw_bytes = get_image_bytes(img_source)
                if not raw_bytes:
                    image_content.append(Paragraph("N/A", na_style))
                    continue

                pil_img = PILImage.open(io.BytesIO(raw_bytes))

                if pil_img.mode in ("RGBA", "P"):
                    pil_img = pil_img.convert("RGB")

                resized = pil_img.resize((target_width_px, target_height_px), PILImage.Resampling.LANCZOS)

                img_buffer = io.BytesIO()
                resized.save(img_buffer, format='JPEG', quality=75, optimize=True)
                jpeg_bytes = img_buffer.getvalue()

                # Cache the final JPEG bytes — not the raw source
                image_cache[cache_key] = jpeg_bytes

            img_buffer = io.BytesIO(jpeg_bytes)
            reportlab_img = Image(img_buffer, width=img_width, height=img_height)
            reportlab_img.hAlign = 'CENTER'
            image_content.append(reportlab_img)

        except Exception as e:
            app.logger.error(f"Image processing error: {e}", exc_info=True)
            image_content.append(Paragraph("N/A", na_style))

    while len(image_content) < 2:
        image_content.append(Paragraph("N/A", na_style))

    return image_content[:2]

def get_image_bytes(img_source):
    """
    Retrieves raw image bytes from base64, file path, or HTTP/HTTPS URL.
    No caching here — caller handles cache after processing.
    """
    if not img_source:
        return None

    # Handle HTTP/HTTPS URLs (e.g., Supabase public URLs)
    if isinstance(img_source, str) and (img_source.startswith("http://") or img_source.startswith("https://")):
        try:
            response = requests.get(img_source, timeout=10)
            response.raise_for_status()
            return response.content
        except Exception:
            return None

    # Handle base64
    if isinstance(img_source, str) and img_source.startswith("data:image/"):
        try:
            _, encoded = img_source.split(",", 1)
            return base64.b64decode(encoded)
        except Exception:
            return None

    # Handle file paths
    try:
        with open(img_source, 'rb') as f:
            return f.read()
    except Exception:
        return None

def _make_cache_key(img_source: str, width_px: int, height_px: int) -> str:
    """Small hash key — avoids storing huge base64 strings as dict keys."""
    if img_source.startswith("data:image/"):
        # Hash the base64 content, not the full string
        _, encoded = img_source.split(",", 1)
        content_hash = hashlib.md5(encoded.encode()).hexdigest()
    else:
        content_hash = img_source  # file path is already short
    return f"{content_hash}_{width_px}_{height_px}"

def create_section_header(title, background_color=None, is_continued=False, col_width=190*mm, row_height=6*mm):
    """
    Creates a section header table.
    """
    if is_continued:
        title = f"{title} (Continued)"
    
    header_table = Table([[Paragraph(f"{title}", section_header_style)]], 
                        colWidths=[col_width], rowHeights=[row_height])
    header_table.setStyle(TableStyle([
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0.5*mm),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 1*mm),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (0, 0), 0.5, colors.black),
        ('BACKGROUND', (0, 0), (0, 0), colors.HexColor(background_color))
    ]))
    
    return header_table