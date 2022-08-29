"""Contractor web scraper script.

This program automates web searches and pulls contact information from
service providers' webpages. After running the Python script, a pre-formatted
Excel sheet will appear in the same directory containing all of the data the
scraper was able to pull. Uses Microsoft Azure Bing Web Search API for searches
and regex matching for webpage scrapes.

Arguments:
	Flag: Changes recency of search results.
		Possible values:
			-d:	Top results from the last 24 hours (to be run daily).
			-a: Top results of all time (to be run weekly).

Example:
	$ python3 web_scraper.py -d

"""
import re
import sys
import time
import pdfkit
import signal
import openpyxl
import requests
import pandas as pd
from mailer import Mailer
from datetime import date
from bs4 import BeautifulSoup
from urllib.parse import urlparse
from openpyxl.styles import Font, PatternFill, Color

def handler(signum, frame):
	"""
	Signal handler for alarm signal.

	Does practically nothing -- only used to continue execution where the
	program would otherwise crash.

	Parameters:
		Boilerplate signal handler parameters.
	"""

	raise Exception()

def bing_web_search(sub_key, query, freshResults):
	"""
	Searches for a query online using BingSearch API.

	Parameters:
		sub_key (string): Obtained from Microsoft Azure BingSearch service.
		query (string): Requested search term.

	"""

	search_url = 'https://api.bing.microsoft.com/v7.0/search'
	h = {'Ocp-Apim-Subscription-Key': sub_key}
	p = {
		'q': query
	}

	if freshResults:
		p['freshness'] = 'Day'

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
		results (List): List of strings found in above order.

	"""

	text = soup.get_text()
	results = []

	print('Searching for first line.')

	first_line = re.search(r'\w+[ \t\w.-]*', text)
	append_match(first_line, results)

	print('Searching for phone number.')

	phone_number = re.search(
		r'(\(\s*)?\d{3}\s*\)?(\s|-)*\d{3}(\s|-)*\d{4}', text)
	append_match(phone_number, results)

	print('Searching for email address.')

	email_address = re.search(r'[\w.-]*@[\w.-]*', text)
	append_match(email_address, results)

	print('Searching for zip code.')

	zip_code = re.search(r'\d{5}', text)
	append_match(zip_code, results)

	print('Finished scraping page.\n')

	return results

def append_match(match, list):
	"""
	Helper function to reduce code repetition.

	Checks if a re.Match object exists. If so, truncates to 50 characters
	and appends to provided list. If not, appends empty string to list --
	these cells should be empty in the resulting Excel sheet.

	Parameters:
		match (Match): Result of re.search().
		list (List): List to add matches to.

	Returns:
		list (List): Modified list.
	"""
	if match:
		list.append(match.group(0)[:50])

	else:
		list.append('')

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

	# First line and email address columns are liable to end up
	# too long - shorten
	sheet.column_dimensions['A'].width /= 2
	sheet.column_dimensions['C'].width /= 2

def url_is_duplicate(sheet, query_url):
	"""
	Checks if a url has already been visited by the scraper
	(i.e. if it is already in the specified Excel sheet).

	Parameters:
		sheet (Worksheet): Excel sheet to check for provided url.
		query_url (string): The url in question.

	Returns:
		True if the url exists in the sheet, false otherwise.
	"""
	url_column = sheet['G']

	for cell in range(1, len(url_column)):
		if url_column[cell].value == query_url:
			return True

	return False

def is_1800_number(number):
	"""
	Iterates through a phone number checking if it starts in
	800 or 1800.

	Parameters:
		number (int): The phone number in question.

	Returns:
		True if the phone number starts in one of these prefixes,
		false otherwise.
	"""
	place = 0
	prefix = ''
	max_prefix_length = 4

	for current_char in number:
		if place == max_prefix_length:
			break

		if current_char.isdigit():
			prefix += current_char
			place += 1

		if prefix == '800' or prefix == '1800':
			return True

	return False

def send_email(address, list):
	"""
	Converts list of phone numbers and company names
	to string and sends over email to specified address.

	Parameters:
		address (string): Email address to send to.
		list (List): Pre-formatted list of phone numbers and company names.
	"""
	email_export_string = ''

	for entry in list:
		email_export_string += entry

	mail = Mailer(email='lozano.joel.a@gmail.com',
			  password='balrqolassvrzrel')

	mail.send(receiver=address,
		  subject='Scrape Results ' + str(date.today()),
		  message=email_export_string,
		  file='scrape results.pdf')

def xlsx_to_pdf(filename):
	"""
	Converts an Excel sheet to a pdf. Method sourced from
	StackOverflow.

	Parameters:
		filename (string): Name of file to convert.
	"""
	html_filename = 'converted_xlsx.html'

	df = pd.read_excel(filename)
	df.to_html(html_filename)
	pdfkit.from_file(html_filename, 'scrape results.pdf')

if __name__ == '__main__':

	if len(sys.argv) != 2:
		print('Usage: python3 web_scraper.py <flag>\n'	\
			  'Flag options:\n'							\
			  '-a = all time results\n'					\
			  '-d = last day results')
		sys.exit(1)

	argFlag = sys.argv[1]

	if argFlag != '-a' and argFlag != '-d':
		print('Error: Invalid flag argument.\n'			\
			  'Use -a or -d and try again.')
		sys.exit(1)

	bing_sub_key = '01f95d0d6cc2463c81afbff36bc09c24'
	search_websites = [
		'wix.com',
		'jimdo.com',
		'godaddy.com',
		'squarespace.com',
		'zyro.com',
		'wordpress.com'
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
	blacklist = [
		'www.truteam.com',
		'www.houzz.com',
		'www.yellowpages.com',
		'nibbler.insites.com'
	]
	email_export_list = []

	# Register signal function handler for timing out webpage scrapes
	signal.signal(signal.SIGALRM, handler)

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
	], headers=True)

	print('Begin the scrape!\n')

	# Search on Bing -- queries are customized for optimal results
	for website in search_websites:
		for term in search_terms:
			search_query = website + ' + "' + term

			if term == 'moving hauling':
				search_query += ' company"'

			elif term == 'testing abatement':
				search_query += '"'

			else:
				search_query += ' contractor"'

			# Bing Web Search API allows 3 searches per second
			time.sleep(0.34)

			recentResults = False

			if argFlag == '-d':
				recentResults = True

			try:
				search_results = bing_web_search(
					bing_sub_key, search_query, recentResults)

			except:
				print('Invalid API key. Check your Microsoft Azure subscription and try again.')
				sys.exit(1)

			if not 'webPages' in search_results:
				print('No results found for query: ' + search_query + '\n')
				continue

			for current_page in search_results['webPages']['value']:
				webpage = None
				url = current_page['url']

				# Pre-scrape url checking. If the url is in the blacklist,
				# it looks like a directory web listing, or it's already in
				# the Excel sheet, skip it
				if urlparse(url).hostname in blacklist:
					print('Found hostname in blacklist, skipping website.')
					print('URL: ' + url + '\n')
					continue

				if 'nearme' in url or 'near-me' in url:
					print('Found directory web listing, skipping website.')
					print('URL: ' + url + '\n')
					continue

				if url_is_duplicate(ws, url):
					print('Found url present in Excel sheet, skipping website.')
					print('URL: ' + url + '\n')
					continue

				# We have a valid and fresh url -- send a GET request
				# Set alarm so we don't wait too long for failed
				# requests.get() calls
				signal.alarm(5)

				try:
					webpage = requests.get(url)

				except Exception:
					print('Error: requests.get() timed out.')
					print('URL: ' + url + '\n')
					continue

				signal.alarm(0)

				if webpage.status_code != 200:
					print('Error: Non-200 response.')
					print('URL: ' + url + '\n')
					continue

				print('Scraping ' + url)

				scrape_results = scrape(
								BeautifulSoup((webpage.text), 'html.parser'))

				# We're not interested in results without phone numbers
				phone_number = scrape_results[1]

				if phone_number == '':
					print('No phone number found, skipping website')
					print('URL: ' + url + '\n')
					continue

				if is_1800_number(phone_number):
					print('1-800 number found, skipping website')
					print('URL: ' + url + '\n')
					continue

				scrape_results.append(term.capitalize())
				scrape_results.append(date.today())
				scrape_results.append(url)

				write_row(ws, scrape_results)

				company_name = scrape_results[0]
				email_address = scrape_results[2]
				email_export_list.append(phone_number + '<br>' + \
										'Possible Company Name: ' + company_name + '<br>' + \
										'Email Address: ' + email_address + '<br>' + \
										'URL: ' + url + '<br><br>')

	resize_columns(ws)

	print('Scrape complete!')

	try:
		wb.save('scrape results.xlsx')

	except:
		print('Error: Excel sheet is already open. Close it and try again.')

	xlsx_to_pdf('scrape results.xlsx')

	send_email('lozano.joel.a@gmail.com', email_export_list)
