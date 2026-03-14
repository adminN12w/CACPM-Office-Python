import os
from report import fill_report_pdf
from mock_data import mock_report_data

def main():
	output_path = os.path.join(os.path.dirname(__file__), 'sample_report.pdf')
	fill_report_pdf(output_path, mock_report_data)
	print(f"PDF report generated at: {output_path}")

if __name__ == '__main__':
	main()
