from io import BytesIO
from .sheets.pr.pr import write_pr_excel
from .sheets.pr_summary.pr_summary import write_pr_summary
import xlsxwriter

def generate_pr_excel(data: dict) -> BytesIO:
    """
    Generate a Purchase Request Excel file.
    
    Args:
        data: Dictionary containing PR data
        
    Returns:
        BytesIO: Excel file as bytes buffer
    """

    output = BytesIO()

    file_name = "Purchase Request.xlsx"
    workbook = xlsxwriter.Workbook(output)

    sheet1 = workbook.add_worksheet("MR")
    write_pr_excel(data, workbook, sheet1)

    sheet2 = workbook.add_worksheet("Summary")
    write_pr_summary(data, workbook, sheet2)

    workbook.close()

    output.seek(0)
    return output


# Keep for testing
def test_export():
    """Test the PR Excel export with mock data."""
    from .mock_data import mock_data
    
    output = generate_pr_excel(mock_data)

    # Save to a file for testing
    import os
    output_path = os.path.join(os.path.dirname(__file__), 'test_pr_output.xlsx')
    with open(output_path, 'wb') as f:
        f.write(output.getvalue())

    print(f"Test Excel file created successfully at: {output_path}")
    return output_path


if __name__ == "__main__":
    test_export()