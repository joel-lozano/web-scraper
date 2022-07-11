from bs4 import BeautifulSoup
import urllib.request
import xlwt

# Helper function to expedite writing to excel sheet
#	sheet:		Sheet to write to
# 	y: 			Row number in sheet
# 	content: 	Array of strings to write
#	style:		xlwt style parameter

def write_row(sheet, y, row_contents, style):
	for x in range(len(row_contents)):
		sheet.write(y, x, row_contents[x], style)

if __name__ == '__main__':

	# Fetch html from url and create BeautifulSoup object

	# user_agent = 'Mozilla/5.0 (Windows; U; Windows NT 5.1; en-US; rv:1.9.0.7) Gecko/2009021910 Firefox/3.0.7'
	url = "https://stackoverflow.com/questions/42339876/error-unicodedecodeerror-utf-8-codec-cant-decode-byte-0xff-in-position-0-in"
	# headers = {'User-Agent':user_agent}

	# request = urllib.request.Request(url, None, headers)
	page = urllib.request.urlopen(url)
	html = page.read().decode("utf-8")
	soup = BeautifulSoup(html, "html.parser")

	# Create workbook
	wb = xlwt.Workbook()
	sheet1 = wb.add_sheet('Sheet 1')

	# Write header row
	column_headers = [
		'Date Scraped',
		'First Name',
		'Last Name',
		'Service Type',
		'Phone Number',
		'Email'
	]

	header_style = xlwt.easyxf('font: bold 1')
	write_row(sheet1, 0, column_headers, header_style)

	wb.save('/mnt/e/fancy/Desktop/results.xls')