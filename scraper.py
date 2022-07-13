from bs4 import BeautifulSoup
import urllib.request
import openpyxl
from openpyxl.styles import Font, PatternFill, Color
from googlesearch import search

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

	# Fetch html from url and create BeautifulSoup object
	# user_agent = 'Mozilla/5.0 (Windows; U; Windows NT 5.1; en-US; rv:1.9.0.7) Gecko/2009021910 Firefox/3.0.7'
	url = 'https://stackoverflow.com/questions/42339876/error-unicodedecodeerror-utf-8-codec-cant-decode-byte-0xff-in-position-0-in'
	# headers = {'User-Agent':user_agent}
	# request = urllib.request.Request(url, None, headers)

	page = urllib.request.urlopen(url)
	html = page.read().decode('utf-8')
	soup = BeautifulSoup(html, 'html.parser')

	# Create excel workbook
	wb = openpyxl.Workbook()
	ws = wb.active

	# Write header row
	column_headers = [
		'Date Scraped',
		'First Name',
		'Last Name',
		'Company Name',
		'Service Type',
		'City',
		'State',
		'Phone Number',
		'Email Address'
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
