# Test script to generate CAR PDF from mock data
import os
from .car import fill_car_pdf
from .mock_car import mock_data

def main():
	output_path = os.path.join(os.path.dirname(__file__), 'sample_car_report.pdf')
	fill_car_pdf(output_path, mock_data)
	print(f"CAR PDF report generated at: {output_path}")

if __name__ == '__main__':
	main()
