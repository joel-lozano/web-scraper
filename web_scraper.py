"""Contractor web scraper script.

This program automates web searches and pulls contact information from
service providers' webpages. Formatted results from the scrape will be
sent to the email address provided on the command line. Uses Microsoft
Azure Bing Web Search API for searches, regex for webpage scrapes, and
sqlite3 for storing records.

Arguments:
	Flag: Changes recency of search results.
		Possible values:
			-w:	Top results from the last week.
			-a: Top results of all time.

	Email address: Destination address to send results to.

Example:
	$ python3 web_scraper.py -w

"""
import re
import sys
import time
import signal
import sqlite3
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
		p['freshness'] = 'week'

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

	email_address = re.search(r'[\w.-]+@[\w.-]+', text)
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
	and appends to provided list. If not, appends empty string to list as
	a placeholder.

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
	if number[:3] == '800' or number[:4] =='1800':
		return True

	return False

def send_email(address, msg):
	"""
	Converts list of phone numbers and company names
	to string and sends over email to specified address.

	Parameters:
		address (string): Email address to send to.
		msg (string): Pre-formatted list of results.
	"""

	mail = Mailer(email='lozano.joel.a@gmail.com',
			  password='balrqolassvrzrel')

	mail.send(receiver=address,
		  subject='Scrape Results ' + str(date.today()),
		  message=msg)

def homogenize(number):
	"""
	Removes all nondigit characters from a phone number.
	Allows accurate comparison of phone numbers regardless
	of format.

	Parameters:
		number (string): Phone number to format.
	"""
	ret = ''

	for current_char in number:
		if current_char.isdigit():
			ret += current_char

	return ret

def initialize_cursor(conn):
	"""
	Initializes cursor and creates table if it does not already exist.

	Parameters:
		conn: sqlite3 database connection.

	Returns:
		c: sqlite3 cursor.
	"""
	c = conn.cursor()
	c.execute('CREATE TABLE IF NOT EXISTS numbers (number TEXT)')

	return c

def value_in_db(cursor, value):
	"""
	Wrapper for SQL command. Checks if a given value exists in a database.

	Parameters:
		cursor: sqlite3 cursor.
		value (string): Value to search for.
	"""
	rows = cursor.execute("SELECT number FROM numbers WHERE number = ?",
						  (value,)
						  ).fetchall()

	if len(rows) > 0:
		return True

	return False

def insert_value(cursor, value):
	"""
	Wrapper for SQL command. Inserts value into database.

	Parameters:
		cursor: sqlite3 cursor.
		value (string): Value to insert.
	"""
	cursor.execute("INSERT INTO numbers (number) VALUES (?)",
				   (value,)
				   )

if __name__ == '__main__':

	if len(sys.argv) != 3:
		print('Usage: python3 web_scraper.py <flag> <email address>\n'	\
			  'Flag options:\n'							\
			  '-a = all time results\n'					\
			  '-w = last week results')
		sys.exit(1)

	argFlag = sys.argv[1]

	if argFlag != '-a' and argFlag != '-w':
		print('Error: Invalid flag argument.\n'	\
			  'Use -a or -w and try again.')
		sys.exit(1)

	export_email_address = sys.argv[2]

	if '@' not in export_email_address:
		print('Error: Invalid email address.\n'	\
			  'Check destination address and try again.')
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
	export_email_string = ''

	# Register signal function handler for timing out webpage scrapes
	signal.signal(signal.SIGALRM, handler)

	connection = sqlite3.connect('records.db')
	cursor = initialize_cursor(connection)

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

			recentResults = False

			if argFlag == '-w':
				recentResults = True

			try:
				search_results = bing_web_search(bing_sub_key,
												 search_query,
												 recentResults
												 )

			except:
				print('API key rejected. Check your Microsoft Azure subscription and try again.')
				sys.exit(1)

			# Restrict search frequency for Bing Web Search API
			time.sleep(0.01)

			if not 'webPages' in search_results:
				print('No results found for query: ' + search_query + '\n')
				continue

			for current_page in search_results['webPages']['value']:
				webpage = None
				url = current_page['url']

				# Pre-scrape url checking. If the url is in the blacklist
				# or it looks like a directory web listing, skip it
				if urlparse(url).hostname in blacklist:
					print('Found hostname in blacklist, skipping website.')
					print('URL: ' + url + '\n')
					continue

				if 'nearme' in url or 'near-me' in url:
					print('Found directory web listing, skipping website.')
					print('URL: ' + url + '\n')
					continue

				# Set alarm to avoid waiting too long on failed GET requests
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

				scrape_results = scrape(BeautifulSoup((webpage.text),
								 		'html.parser')
										)

				phone_number = scrape_results[1]

				# If no number is found, the number is a 1800, or it's a duplicate,
				# skip the website
				if phone_number == '':
					print('No phone number found, skipping website')
					print('URL: ' + url + '\n')
					continue

				homogenized_number = homogenize(phone_number)

				if is_1800_number(homogenized_number):
					print('1-800 number found, skipping website')
					print('URL: ' + url + '\n')
					continue

				if value_in_db(cursor, homogenized_number):
					print('Found phone number present in database, skipping website.')
					print('URL: ' + url + '\n')
					continue

				insert_value(cursor, homogenized_number)

				company_name = scrape_results[0]
				email_address = scrape_results[2]
				export_email_string += phone_number + '<br>' + \
									   'Possible Company Name: ' + company_name + '<br>' + \
									   'Email Address: ' + email_address + '<br>' + \
									   'URL: ' + url + '<br><br>'

	print('Scrape complete!')

	connection.commit()
	connection.close()

	try:
		send_email(export_email_address, export_email_string)

	except:
		print("mail.send() failed. Check destination email address and try again.")
