import re
import time
import openpyxl
import requests
from datetime import date
from bs4 import BeautifulSoup
from urllib.parse import urlparse
from openpyxl.styles import Font, PatternFill, Color

def bing_web_search(sub_key, query):
	"""
	Searches for a query online using BingSearch API.

	Parameters:
		sub_key (string): Obtained from Microsoft Azure BingSearch service.
		query (string): Requested search term.

	"""
	# TODO: Set search results to last 24 hours

	search_url = 'https://api.bing.microsoft.com/v7.0/search'
	h = {'Ocp-Apim-Subscription-Key': sub_key}
	p = {
		'q': query,
		'textDecorations': True,
		'textFormat': 'HTML',
		'freshness': 'Day'
	}

	response = requests.get(search_url, headers=h, params=p)
	response.raise_for_status()
	return response.json()

def scrape(soup):
	"""
	Searches webpage for relevant data.

	Uses regex to find company name, phone number, email address, and zip code.
	Company name is found using a list of common words associated with the names
	of businesses. If a match is not found with this approach, searches for lines
	terminating with the search term used to find the webpage. If a match is still
	not found, grabs the first line with any text.

	Parameters:
		soup (BeautifulSoup): HTML parser.

	Returns:
		results: List of strings found in above order.

	"""

	text = soup.get_text()
	results = []

	print('Searching for first line')

	first_line = re.search(r'\w+[ \t\w.-]*', text)
	results = append_match(first_line, results)

	print('Searching for phone number')

	phone_number = re.search(
		r'(\(\s*)?\d{3}\s*\)?(\s|-)*\d{3}(\s|-)*\d{4}', text)
	results = append_match(phone_number, results)

	print('Searching for email address')

	email_address = re.search(r'[\w.-]*@[\w.-]*', text)
	results = append_match(email_address, results)

	print('Searching for zip code\n')

	zip_code = re.search(r'\d{5}', text)
	results = append_match(zip_code, results)

	return results

def append_match(match, list):
	"""
	Helper function to reduce code repetition.

	Checks if a re.Match object exists. If so, appends to provided list.
	If not, appends empty string to list -- these cells should be empty in
	the resulting Excel sheet. If the match being searched for is a zip code,
	removes extra first character if present (due to limitation of regex).

	Parameters:
		match (Match): Result of re.search().
		list (List): List to add matches to.

	Returns:
		list (List): Modified list.
	"""
	if match:
		list.append(match.group(0))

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
	blacklist = [
		'www.truteam.com',
		'www.houzz.com',
		'www.yellowpages.com',
		'nibbler.insites.com'
	]

	# Fetch excel workbook if it exists
	wb = openpyxl.load_workbook('/mnt/e/fancy/Desktop/scrape results.xlsx')

	# Otherwise, create workbook and write headers
	if not wb:
		wb = openpyxl.Workbook()

	ws = wb.active
	write_row(ws, [
		'Company Name (First Line of Text)',
		'Phone Number',
		'Email Address',
		'Zip Code',
		'Service Type',
		'Date Scraped',
		'Website url'
	], True)

	print('Begin the scrape!\n')

	# Search on Bing -- queries are customized for optimal results
	for term in search_terms:
		search_results = None

		search_query = 'wix.com + "' + term

		if term == 'moving hauling':
			search_query += ' company"'

		elif term == 'testing abatement':
			search_query += '"'

		else:
			search_query += ' contractor"'

		search_results = bing_web_search(bing_sub_key, search_query)

		time.sleep(0.34)

		if not 'webPages' in search_results:
			print('No results found for term: ' + term + '\n')
			continue

		for current_page in search_results['webPages']['value']:
			url = current_page['url']

			parse_result = urlparse(url)

			if parse_result.hostname in blacklist:
				print('Found hostname in blacklist, skipping website.')
				print('URL: ' + url + '\n')
				continue

			if 'nearme' in url or 'near-me' in url:
				print('Found directory web listing, skipping website.')
				print('URL: ' + url + '\n')
				continue

			webpage = requests.get(url)

			if webpage.status_code != 200:
				print('Error: GET request for ' + url + ' failed.\n')
				continue

			print('Scraping ' + url)

			scrape_results = scrape(
				BeautifulSoup((webpage.text), 'html.parser'))
			scrape_results.append(term.capitalize())
			scrape_results.append(date.today())
			scrape_results.append(url)

			write_row(ws, scrape_results)

	resize_columns(ws)

	print('Scrape complete!')

	try:
		wb.save('/mnt/e/fancy/Desktop/scrape results.xlsx')

	except:
		print('Error: Excel sheet is already open. Close it and try again.')