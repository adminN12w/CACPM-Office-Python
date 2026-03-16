from reportlab.platypus import SimpleDocTemplate, Spacer, PageBreak, Table, Image, Paragraph, KeepTogether, TableStyle
from reportlab.lib.pagesizes import landscape, A4
from reportlab.lib.units import mm
from reportlab.lib import colors
from .config import *
# Note: I'm assuming you moved styles to config or hse_helpers
from .hse_helpers import (
    write_footers, 
    process_and_insert_images,
    create_section_header,
    image_table_style,  # Ensure these are exported/accessible
    footer_table_style
)

def fill_hse_pdf(output_path, reference_entries, hse_title="PHOTO REFERENCE"):
    doc = SimpleDocTemplate(
        output_path,
        pagesize=(A4),
        rightMargin=20*mm,
        leftMargin=20*mm,
        topMargin=16*mm,
        bottomMargin=10*mm
    )
    
    flow = []
    image_cache = {}
    
    # 1. Main title header
    header_table = create_section_header(hse_title, '#BFBFBF')
    flow.append(header_table)

    current_section = None
    entries_on_current_page = 0
    
    for entry in reference_entries:
        entry_section = entry.get("section_title")
        section_changed = (entry_section and entry_section != current_section)
        
        # Check if we need a page break
        if entries_on_current_page >= ENTRIES_PER_PAGE:
            flow.append(PageBreak())
            entries_on_current_page = 0
            
            if not section_changed and current_section is not None:
                continued_header = create_section_header(current_section, '#8194AD', is_continued=True)
                flow.append(continued_header)
        
        # Handle section change
        if section_changed:
            
            section_header = create_section_header(entry_section, '#8194AD', is_continued=False)
            flow.append(section_header)
            current_section = entry_section
        
        # --- THE FIX STARTS HERE ---

        # 1. Get the list of flowables [Image/Para, Image/Para]
        # Note: We now only pass 'entry' and 'image_cache'
        processed_images = process_and_insert_images(entry, image_cache)
        footer_content = write_footers(entry)

        # 2. Create the Image Table
        img_table = Table(
            [processed_images], 
            colWidths=[95*mm, 95*mm], 
            rowHeights=[57*mm]
        )
        img_table.setStyle(image_table_style)

        # 3. Create the Footer Table
        foot_table = Table(
            [footer_content], 
            colWidths=[95*mm, 95*mm], 
            rowHeights=[5*mm]
        )
        foot_table.setStyle(footer_table_style)

        # 4. Use KeepTogether and add to flow
        flow.append(KeepTogether([img_table, foot_table]))
        
        entries_on_current_page += 1

    doc.build(flow)
    print(f"HSE Reference PDF generated: {output_path}")