import re
import openpyxl
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Color

def bing_web_search(sub_key, query):
	"""
	Search for a query online using BingSearch API.

	Parameters:
		sub_key (string): Obtained from Microsoft Azure BingSearch service.
		query (string): Requested search term.

	"""

	search_url = 'https://api.bing.microsoft.com/v7.0/search'
	h = {'Ocp-Apim-Subscription-Key': sub_key}
	p = {
		'q': query,
		'textDecorations': True,
		'textFormat': 'HTML'
	}

	response = requests.get(search_url, headers=h, params=p)
	response.raise_for_status()
	return response.json()

def scrape(text):
	"""
	Search webpage for company name, phone number, email address, and zip code.

	Parameters:
		text (string): Webpage text obtained from BeautifulSoup object.

	Returns:
		list: List of strings found in above order.
	"""

	m = re.search(r'^Contracting|Remodeling|Renovation|Company|LLC|Corp|Inc|INC')

	# TODO: Add service types to above regex

	return None

def write_row(sheet, content, headers=False):
	"""
	Write row to Excel sheet - new rows inserted at top of sheet.

	Parameters:
		sheet (Worksheet): Excel sheet to write to.
		content (list): List of strings to write.
		headers (Boolean): Flag adding extra formatting for headers.
	"""

	dest_row = 1

	if not headers:
		sheet.insert_rows(2)
		dest_row = 2

	for x in range(len(content)):
		cell = sheet.cell(row = dest_row, column = x + 1)
		cell.value = content[x]
		if headers:
			cell.font = Font(bold=True)
			cell.fill = PatternFill(patternType='solid',
									fgColor=Color(rgb='808080'))

def resize_columns(sheet):
	"""
	Adjust column width according to longest element.

	Parameters:
		sheet (Worksheet): Excel sheet to adjust.
	"""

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

	# Create excel workbook and write headers
	wb = openpyxl.Workbook()
	ws = wb.active
	write_row(ws, [
		'Company Name',
		'Phone Number',
		'Email Address',
		'Zip Code',
		'Service Type',
		'Date Scraped'
	], True)

	# Search on Bing -- queries are customized for optimal results
	for term in search_terms:
		search_query = 'wix.com + "' + term

		if term == 'moving hauling':
			search_query += ' company"'

		elif term == 'testing abatement':
			search_query += '"'

		else:
			search_query += ' contractor"'

		search_results = bing_web_search(bing_sub_key, search_query)

		# for current_page in search_results['webPages']['value'][:2]:
		# 	webpage = requests.get(current_page['url'])
		# 	scrape(BeautifulSoup((webpage.text), 'html.parser'))

		url = search_results['webPages']['value'][3]['url']
		webpage = requests.get(url)
		scrape(BeautifulSoup((webpage.text), 'html.parser').get_text())

		break

	resize_columns(ws)

	try:
		wb.save('/mnt/e/fancy/Desktop/scrape results.xlsx')

	except:
		print('Error: Excel sheet is already open. Close it and try again.')
