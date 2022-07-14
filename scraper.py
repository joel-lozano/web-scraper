import openpyxl
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Color

# Helper function to expedite writing headers to excel sheet
#	sheet:		Sheet to write to
# 	headers: 	Array of strings to write
def write_headers(sheet, headers):
	for x in range(len(headers)):
		cell = sheet.cell(row = 1, column = x + 1)
		cell.value = headers[x]
		cell.font = Font(bold=True)
		cell.fill = PatternFill(patternType='solid',
								fgColor=Color(rgb='808080'))

if __name__ == '__main__':

	url = ("https://google.com")

	page = requests.get(url)
	soup = BeautifulSoup(page.text, 'html.parser')

	# Create excel workbook
	wb = openpyxl.Workbook()
	ws = wb.active

	# Write header row
	column_headers = [
		'Company Name',
		'Phone Number',
		'Email Address',
		'State',
		'Service Type',
		'Priority',
		'Date Scraped'
	]

	write_headers(ws, column_headers)

	# Adjust column width according to longest element
	dims = {}
	for row in ws.rows:
		for cell in row:
			if cell.value:
				dims[cell.column_letter] = max(
					(dims.get(cell.column_letter, 0),
					len(str(cell.value))))

	for column, value in dims.items():
		ws.column_dimensions[column].width = value + 2

	try:
		wb.save('/mnt/e/fancy/Desktop/scrape results.xlsx')

	except:
		print('Error: Excel sheet is already open. Close it and try again.')
