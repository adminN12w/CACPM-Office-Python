#!/usr/bin/env python3
"""
Full Test Suite
Orchestrates PDF generation using engine and mock data
"""

import argparse
from pathlib import Path
from engine import generate_merged_pdf, generate_separate_pdfs
from main_mock_data import mock_data

def test_merged_pdf():
    """Test merged PDF generation"""
    print("🔄 Testing merged PDF generation...")
    
    # Get data
    report_data = mock_data
    hse_data = mock_data
    site_data = mock_data
    car_data = mock_data
    
    # Generate merged PDF
    merged_path = generate_merged_pdf(report_data, hse_data, site_data, car_data)
    
    if merged_path:
        print(f"✅ Merged PDF created: {merged_path}")
        
        # Verify file exists and has content
        if Path(merged_path).exists():
            file_size = Path(merged_path).stat().st_size
            print(f"   File size: {file_size:,} bytes")
            return True
        else:
            print("❌ Merged PDF file not found")
            return False
    else:
        print("❌ Failed to create merged PDF")
        return False

def test_separate_pdfs():
    """Test separate PDF generation"""
    print("🔄 Testing separate PDF generation...")
    
    # Get data
    report_data = get_report_data()
    hse_data = get_hse_data()
    
    # Generate separate PDFs
    report_path, hse_path = generate_separate_pdfs(report_data, hse_data)
    
    success = True
    
    if report_path and Path(report_path).exists():
        print(f"✅ Daily Report PDF: {report_path}")
        file_size = Path(report_path).stat().st_size
        print(f"   File size: {file_size:,} bytes")
    else:
        print("❌ Daily Report PDF failed")
        success = False
    
    if hse_path and Path(hse_path).exists():
        print(f"✅ HSE Reference PDF: {hse_path}")
        file_size = Path(hse_path).stat().st_size
        print(f"   File size: {file_size:,} bytes")
    else:
        print("❌ HSE Reference PDF failed")
        success = False
    
    return success

def test_data_loading():
    """Test data loading from improv.md"""
    print("🔄 Testing data loading...")
    
    try:
        # Test report data
        report_data = get_report_data()
        print(f"✅ Report data loaded: {len(report_data)} fields")
        
        # Test HSE data
        hse_data = get_hse_data()
        print(f"✅ HSE data loaded: {len(hse_data.get('entries', []))} entries")
        
        # Test all data
        all_data = get_all_data()
        print(f"✅ All data loaded successfully")
        
        return True
        
    except Exception as e:
        print(f"❌ Data loading failed: {e}")
        import traceback
        traceback.print_exc()
        return False

def test_custom_output():
    """Test with custom output directory"""
    print("🔄 Testing custom output directory...")
    
    # Create custom output directory
    custom_output = Path("test_output")
    custom_output.mkdir(exist_ok=True)
    
    # Get data
    report_data = get_report_data()
    hse_data = get_hse_data()
    
    # Generate merged PDF with custom path
    custom_path = str(custom_output / "custom_merged.pdf")
    merged_path = generate_merged_pdf(report_data, hse_data, custom_path)
    
    if merged_path and Path(merged_path).exists():
        print(f"✅ Custom merged PDF: {merged_path}")
        return True
    else:
        print("❌ Custom merged PDF failed")
        return False

def main():
    """Main test orchestrator"""
    parser = argparse.ArgumentParser(description="Full PDF Generation Test Suite")
    parser.add_argument("--merged", action="store_true", help="Test merged PDF only")
    parser.add_argument("--separate", action="store_true", help="Test separate PDFs only")
    parser.add_argument("--data", action="store_true", help="Test data loading only")
    parser.add_argument("--custom", action="store_true", help="Test custom output directory")
    parser.add_argument("--all", action="store_true", help="Run all tests")
    parser.add_argument("--output", "-o", type=str, default="output", help="Output directory")
    
    args = parser.parse_args()
    
    print("=" * 60)
    print("PDF Generation Test Suite")
    print("=" * 60)
    
    success_count = 0
    total_tests = 0
    
    # Run tests based on arguments
    if args.data or args.all:
        total_tests += 1
        if test_data_loading():
            success_count += 1
        print()
    
    if args.merged or args.all:
        total_tests += 1
        if test_merged_pdf():
            success_count += 1
        print()
    
    if args.separate or args.all:
        total_tests += 1
        if test_separate_pdfs():
            success_count += 1
        print()
    
    if args.custom or args.all:
        total_tests += 1
        if test_custom_output():
            success_count += 1
        print()
    
    # Default: run merged test if no specific test selected
    if total_tests == 0:
        total_tests = 1
        if test_merged_pdf():
            success_count += 1
    
    # Summary
    print("=" * 60)
    print("Test Summary:")
    print(f"✅ Passed: {success_count}/{total_tests}")
    
    if success_count == total_tests:
        print("🎉 All tests passed!")
    else:
        print(f"⚠️ {total_tests - success_count} test(s) failed")
    
    print("=" * 60)

if __name__ == "__main__":
    main()