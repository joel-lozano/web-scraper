from ctypes import resize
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

# Write and automatically format Excel sheet headers
#	sheet:				Sheet to write to
# 	headers: 			Array of strings to write
def write_headers(sheet, headers):
	for x in range(len(headers)):
		cell = sheet.cell(row = 1, column = x + 1)
		cell.value = headers[x]
		cell.font = Font(bold=True)
		cell.fill = PatternFill(patternType='solid',
								fgColor=Color(rgb='808080'))

# Adjust column width according to longest element
#	sheet:				Sheet to write to
def resize_columns(sheet):
	dims = {}
	for row in ws.rows:
		for cell in row:
			if cell.value:
				dims[cell.column_letter] = max(
                    	(dims.get(cell.column_letter, 0),
                		len(str(cell.value)))
					)

	for column, value in dims.items():
		ws.column_dimensions[column].width = value + 2

if __name__ == '__main__':

	bing_sub_key = '01f95d0d6cc2463c81afbff36bc09c24'
	column_headers = [
		'Company Name',
		'Phone Number',
		'Email Address',
		'State',
		'Service Type',
		'Priority',
		'Date Scraped'
	]

	# Create excel workbook
	wb = openpyxl.Workbook()
	ws = wb.active

	write_headers(ws, column_headers)

	# Search on Bing
	search_results = bing_web_search(
		bing_sub_key,
		query='wix.com + "concrete contractor"'
	)

	print(search_results)

	resize_columns(ws)

	try:
		wb.save('/mnt/e/fancy/Desktop/scrape results.xlsx')

	except:
		print('Error: Excel sheet is already open. Close it and try again.')
