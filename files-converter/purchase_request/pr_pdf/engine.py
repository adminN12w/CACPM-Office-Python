from io import BytesIO
from .pages.pr_pdf.pr_pdf import fill_pr_pdf

def generate_pr_pdf(data: dict) -> BytesIO:
    """
    Generate a Purchase Request PDF file.

    Args:
        data: Dictionary containing PR data (projectName, label, purpose, 
              requestDate, dueDate, deliveryPlace, categories, items)

    Returns:
        BytesIO: PDF file as bytes buffer
    """
    output = BytesIO()
    fill_pr_pdf(output, data)
    output.seek(0)
    return output


# Keep for testing
def test_export():
    """Test the PR PDF export with mock data."""
    from .mock_data import mock_data

    output = generate_pr_pdf(mock_data)

    # Save to a file for testing
    import os
    output_path = os.path.join(os.path.dirname(__file__), 'test_pr_output.pdf')
    with open(output_path, 'wb') as f:
        f.write(output.getvalue())

    print(f"Test PDF file created successfully at: {output_path}")
    return output_path


if __name__ == "__main__":
    test_export()
