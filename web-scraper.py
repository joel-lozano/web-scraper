import re
import time
import openpyxl
import requests
from datetime import date
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill, Color

def bing_web_search(sub_key, query):
	"""
	Searches for a query online using BingSearch API.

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

def scrape(soup):
	"""
	Searches webpage for relevant data.

	Uses regex to find company name, phone number, email address, and zip code.
	Company name is found using a list of common words associated with the names
	of businesses. If a match is not found with this approach, grabs the first
	line with any text.

	Parameters:
		soup (BeautifulSoup): HTML parser.

	Returns:
		results: List of strings found in above order.

	"""

	text = soup.get_text()
	results = []

	# TODO: Add company name words from search terms

	company_name = re.search(
		r'[^\n]*(Contractors|Contracting|Remodeling|Renovation|Company|LLC|Corp|Inc)(?!\w)',
		text, flags=re.IGNORECASE)

	if not company_name:
		company_name = re.search(r'^.+$', text)

	results = append_match(company_name, results)

	phone_number = re.search(
		r'(\(\s*)?\d{3}\s*\)?(\s|-)*\d{3}(\s|-)*\d{4}', text)

	results = append_match(phone_number, results)

	email_address = re.search(
		r'\w+([.-]?\w+)*@\w+([.-]?\w+)*(\.\w{2,3})+',
		text, flags=re.IGNORECASE)

	results = append_match(email_address, results)

	zip_code = re.search(
		r'(?:^|\D)(\d{5})(?!\d)', text)

	results = append_match(zip_code, results, True)

	return results

def append_match(match, list, zip=False):
	"""
	Helper function to reduce code repetition.

	Checks if a re.Match object exists. If so, appends to provided list.
	If not, appends empty string to list -- these cells should be empty in
	the resulting Excel sheet. If the match being searched for is a zip code,
	removes extra first character if present (due to limitation of regex).

	Parameters:
		match (Match): Result of re.search()
		list (List): List to add matches to.
		zip (bool): Flag indicating if searching for zip code.

	Returns:
		list (List): Modified list.
	"""
	if match:
		match_string = match.group(0)

		if zip:
			if not match_string.isdigit():
				match_string = match_string[1:]

		list.append(match_string)

	else:
		list.append('')

	return list

def write_row(sheet, content, headers=False):
	"""
	Writes new row to top of Excel sheet.

	Parameters:
		sheet (Worksheet): Excel sheet to write to.
		content (List): List of strings to write.
		headers (bool): Flag adding extra formatting for headers.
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
	Adjusts column width according to longest element.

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
		sheet.column_dimensions[column].width = value + 1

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
		search_results = None
		webpage = None

		search_query = 'wix.com + "' + term

		if term == 'moving hauling':
			search_query += ' company"'

		elif term == 'testing abatement':
			search_query += '"'

		else:
			search_query += ' contractor"'

		search_results = bing_web_search(bing_sub_key, search_query)
		time.sleep(1)

		for current_page in search_results['webPages']['value'][:3]:
			webpage = requests.get(current_page['url'])
			scrape_results = scrape(BeautifulSoup((webpage.text), 'html.parser'))

		# Add service type and scrape date to results and write to Excel sheet
		scrape_results.append(term.capitalize())
		scrape_results.append(date.today())

		write_row(ws, scrape_results)

		break

	resize_columns(ws)

	try:
		wb.save('/mnt/e/fancy/Desktop/scrape results.xlsx')

	except:
		print('Error: Excel sheet is already open. Close it and try again.')
