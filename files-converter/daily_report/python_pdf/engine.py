#!/usr/bin/env python3
"""
PDF Generation Engine
Core functions for generating and merging Daily Report and HSE Reference PDFs
"""

import os
import tempfile
from pathlib import Path
from datetime import datetime
from pypdf import PdfWriter, PdfReader  # Changed from PdfMerger to PdfWriter
import shutil

def generate_report_pdf(report_data: dict, output_path: str = None) -> str:
    """Generate Daily Report PDF from provided data"""
    try:
        from .pages.report.report import fill_report_pdf
        
        # Set default output path if not provided
        if output_path is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_dir = Path("output")
            output_dir.mkdir(exist_ok=True)
            output_path = str(output_dir / f"daily_report_{timestamp}.pdf")
        
        fill_report_pdf(output_path, report_data)
        # print(f"✅ Daily Report PDF generated: {output_path}")
        return output_path
        
    except Exception as e:
        print(f"❌ Error generating Daily Report PDF: {e}")
        import traceback
        traceback.print_exc()
        return None

def generate_hse_pdf(hse_data: dict, output_path: str = None) -> str:
    """Generate HSE Reference PDF from provided data"""
    try:
        from .pages.hse_reference.hse import fill_hse_pdf
        
        # Set default output path if not provided
        if output_path is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_dir = Path("output")
            output_dir.mkdir(exist_ok=True)
            output_path = str(output_dir / f"hse_reference_{timestamp}.pdf")
        
        fill_hse_pdf(output_path, hse_data["hse"], hse_data.get("hse_title"))
        # print(f"✅ HSE Reference PDF generated: {output_path}")
        return output_path
        
    except Exception as e:
        print(f"❌ Error generating HSE Reference PDF: {e}")
        import traceback
        traceback.print_exc()
        return None

def generate_site_pdf(site_data: dict, output_path: str = None) -> str:
    """Generate Site Reference PDF from provided data"""
    try:
        from .pages.site_reference.site import fill_site_pdf
        
        # Set default output path if not provided
        if output_path is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_dir = Path("output")
            output_dir.mkdir(exist_ok=True)
            output_path = str(output_dir / f"site_reference_{timestamp}.pdf")
        
        fill_site_pdf(output_path, site_data["site_ref"], site_data.get("site_title"))
        # print(f"✅ Site Reference PDF generated: {output_path}")
        return output_path
        
    except Exception as e:
        print(f"❌ Error generating Site Reference PDF: {e}")
        import traceback
        traceback.print_exc()
        return None

def generate_car_pdf(car_data: dict, output_path: str = None) -> str:
    """Generate Car PDF from provided data"""
    try:
        from .pages.car.car import fill_car_pdf
        
        # Set default output path if not provided
        if output_path is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_dir = Path("output")
            output_dir.mkdir(exist_ok=True)
            output_path = str(output_dir / f"car_{timestamp}.pdf")
        
        fill_car_pdf(output_path, car_data["photo_groups"])
        # print(f"✅ CAR PDF generated: {output_path}")
        return output_path
        
    except Exception as e:
        print(f"❌ Error generating CAR PDF: {e}")
        import traceback
        traceback.print_exc()
        return None

def merge_pdfs(pdf_paths: list, output_path: str) -> str:
    """Merge multiple PDFs into one using PdfWriter"""
    try:
        writer = PdfWriter()
        
        # Add each PDF to writer
        for pdf_path in pdf_paths:
            if os.path.exists(pdf_path):
                reader = PdfReader(pdf_path)  # Need PdfReader to read existing PDFs
                for page in reader.pages:
                    writer.add_page(page)
                # print(f"📄 Added to merge: {pdf_path}")
            else:
                print(f"⚠️ PDF not found: {pdf_path}")
        
        # Write merged PDF
        with open(output_path, "wb") as output_file:
            writer.write(output_file)
        
        print(f"✅ Merged PDF created: {output_path}")
        return output_path
        
    except Exception as e:
        print(f"❌ Error merging PDFs: {e}")
        import traceback
        traceback.print_exc()
        return None

def generate_merged_pdf(report_data: dict, hse_data: dict, site_data: dict, car_data: dict, output_path: str = None) -> str:
    """
    Generate both Daily Report and HSE Reference PDFs and merge them into one
    
    Args:
        report_data: Dictionary containing daily report data
        hse_data: Dictionary containing HSE reference data with 'entries' and 'title'
        output_path: Optional output path for merged PDF
    
    Returns:
        Path to the merged PDF file
    """
    try:
        # Create temporary directory for individual PDFs
        with tempfile.TemporaryDirectory() as temp_dir:
            # print("🔄 Generating individual PDFs...")
            
            # Generate individual PDFs
            report_pdf = generate_report_pdf(report_data, os.path.join(temp_dir, "report.pdf"))
            hse_pdf = generate_hse_pdf(hse_data, os.path.join(temp_dir, "hse.pdf"))
            site_pdf = generate_site_pdf(site_data, os.path.join(temp_dir, "site.pdf"))
            car_pdf = generate_car_pdf(car_data, os.path.join(temp_dir, "car.pdf"))
            
            if not report_pdf or not hse_pdf or not site_pdf or not car_pdf:
                print("❌ Failed to generate individual PDFs")
                return None
            
            # Set output path for merged PDF
            if output_path is None:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                output_dir = Path("output")
                output_dir.mkdir(exist_ok=True)
                output_path = str(output_dir / f"merged_report_{timestamp}.pdf")
            
            # Merge PDFs
            # print("🔄 Merging PDFs...")
            merged_pdf = merge_pdfs([report_pdf, hse_pdf, site_pdf, car_pdf], output_path)
            
            if merged_pdf:
                print(f"🎉 Successfully created merged PDF: {merged_pdf}")
                return merged_pdf
            else:
                print("❌ Failed to merge PDFs")
                return None
                
    except Exception as e:
        print(f"❌ Error in generate_merged_pdf: {e}")
        import traceback
        traceback.print_exc()
        return None

def generate_separate_pdfs(report_data: dict, hse_data: dict, site_data: dict, output_dir: Path = None) -> tuple:
    """Generate both PDFs separately and return their paths"""
    if output_dir is None:
        output_dir = Path("output")
    output_dir.mkdir(exist_ok=True)
    
    # Generate paths with timestamps
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_path = str(output_dir / f"daily_report_{timestamp}.pdf")
    hse_path = str(output_dir / f"hse_reference_{timestamp}.pdf")
    site_path - str(output_dir / f"site_reference_{timestamp}.pdf")
    car_path - str(output_dir / f"car_{timestamp}.pdf")
    
    # Generate PDFs
    report_result = generate_report_pdf(report_data, report_path)
    hse_result = generate_hse_pdf(hse_data, hse_path)
    site_result = generate_site_pdf(site_data, site_path)
    car_result = generate_car_pdf(car_data, car_path)
    
    return report_result, hse_path, site_path, car_path