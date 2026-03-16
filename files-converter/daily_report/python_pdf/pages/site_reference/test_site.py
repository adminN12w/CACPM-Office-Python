#!/usr/bin/env python3
"""
Standalone test script for Site Reference PDF generation
Run this from project root directory
"""

import os
import sys
from pathlib import Path

def test_site_pdf():
    """Test Site PDF generation with data from improv.md"""
    
    print("Testing Site PDF Generation with improv.md data...")
    
    try:
        # Import HSE module
        from .site import fill_site_pdf
        from .mock_site import create_mock_site_data, get_site_title
        
        # Create output directory
        output_dir = Path("test_output")
        output_dir.mkdir(exist_ok=True)
        
        # Generate test PDF
        output_path = output_dir / "test_site_reference.pdf"
        mock_data = create_mock_site_data()
        hse_title = get_site_title()
        
        print(f"Generating PDF with {len(mock_data)} entries...")
        print("Entries by section:")

        for entry in mock_data:
            for img in entry.get("images", []):
                if img and not os.path.exists(img):
                    print(f"⚠️ WARNING: Image file not found: {img}")

        sections = {}
        for i, entry in enumerate(mock_data):
            section = entry.get("section_title", "Unknown")
            sections[section] = sections.get(section, 0) + 1
            image_count = len([img for img in entry.get("images", []) if img is not None and img != ""])
            print(f"  {i+1}. {section}: {image_count} images, {len(entry.get('footers', []))} footers")
        
        # Generate PDF
        fill_site_pdf(str(output_path), mock_data, hse_title)
        
        if output_path.exists():
            file_size = output_path.stat().st_size
            print(f"✅ SUCCESS: PDF generated at {output_path}")
            print(f"   File size: {file_size:,} bytes")
            
            # Verify PDF header
            with open(output_path, 'rb') as f:
                header = f.read(5)
                if header == b'%PDF-':
                    print("✅ PDF header verified")
                else:
                    print("❌ Invalid PDF header")
        else:
            print("❌ FAILED: PDF file not created")
            
    except ImportError as e:
        print(f"❌ Import error: {e}")
        print("Make sure you're running this from project root directory")
    except Exception as e:
        print(f"❌ ERROR: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    print("=" * 60)
    print("Site PDF Reference Standalone Test")
    print("=" * 60)
    
    test_site_pdf()
    
    print("\n" + "=" * 60)
    print("Test completed")
    print("=" * 60)