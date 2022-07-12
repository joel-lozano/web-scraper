from bs4 import BeautifulSoup
import urllib.request
import openpyxl
from openpyxl.styles import Font

# Helper function to expedite writing headers to excel sheet
#	sheet:		Sheet to write to
# 	headers: 	Array of strings to write

def write_headers(sheet, headers):
	for x in range(len(headers)):
		cell = sheet.cell(row = 1, column = x + 1)
		cell.value = headers[x]
		cell.font = Font(bold=True)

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
		'Service Type',
		'Phone Number',
		'Email'
	]

	write_headers(ws, column_headers)

	wb.save('/mnt/e/fancy/Desktop/scrape results.xlsx')