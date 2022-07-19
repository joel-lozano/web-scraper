import openpyxl
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Color

# Search for a query online using BingSearch API
#	subscription_key:	Obtained from Microsoft Azure BingSearch service
#	query:				Search query
def bing_web_search(subscription_key, query):
	search_url = 'https://api.bing.microsoft.com/v7.0/search'
	h = {'Ocp-Apim-Subscription-Key': subscription_key}
	p = {
		'q': query,
		'textDecorations': True,
		'textFormat': 'HTML'
	}

	response = requests.get(search_url, headers=h, params=p)
	response.raise_for_status()
	return response.json()

# Write row to Excel sheet - new rows inserted at top of sheet
#	sheet:				Excel sheet to write to
# 	content: 			Array of strings to write
#	headers:			Flag adding extra formatting for headers
def write_row(sheet, content, header_row=False):
	dest_row = 1

	if not header_row:
		sheet.insert_rows(2)
		dest_row = 2

	for x in range(len(content)):
		cell = sheet.cell(row = dest_row, column = x + 1)
		cell.value = content[x]
		if header_row:
			cell.font = Font(bold=True)
			cell.fill = PatternFill(patternType='solid',
									fgColor=Color(rgb='808080'))

# Adjust column width according to longest element
#	sheet:				Excel sheet to write to
def resize_columns(sheet):
	dims = {}
	for row in sheet.rows:
		for cell in row:
			if cell.value:
				dims[cell.column_letter] = max(
                    	dims.get(cell.column_letter, 0),
                		len(str(cell.value))
					)

	for column, value in dims.items():
		sheet.column_dimensions[column].width = value + 2

if __name__ == '__main__':

	bing_sub_key = '01f95d0d6cc2463c81afbff36bc09c24'
	column_headers = [
		'Company Name',
		'Phone Number',
		'Email Address',
		'State',
		'Service Type',
		'Date Scraped'
	]
	search_terms = [
		'fireplace',
		'masonry',
		'insulation',
		'moving hauling',
		'pest control',
		'roofing',
		'gutter',
		'solar',
		'testing abatement'
	]

	# Create excel workbook
	wb = openpyxl.Workbook()
	ws = wb.active

	# Write headers
	write_row(ws, column_headers, True)

	# Search on Bing
	for term in search_terms:
		search_query = 'wix.com + "' + term

		if term == 'moving hauling':
			search_query += ' company"'

		elif term == 'testing abatement':
			search_query += '"'

		else:
			search_query += ' contractor"'

		search_results = bing_web_search(
			bing_sub_key, search_query
		)

		# Create BeautifulSoup object for each search result
		for current_page in search_results['webPages']['value']:
			url = current_page['url']
			sp_webpage = requests.get(url)
			soup = BeautifulSoup(sp_webpage.text, 'html.parser')

	resize_columns(ws)

	try:
		wb.save('/mnt/e/fancy/Desktop/scrape results.xlsx')

	except:
		print('Error: Excel sheet is already open. Close it and try again.')
