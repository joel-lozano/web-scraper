from bs4 import BeautifulSoup
import urllib.request

if __name__ == '__main__':

	# user_agent = 'Mozilla/5.0 (Windows; U; Windows NT 5.1; en-US; rv:1.9.0.7) Gecko/2009021910 Firefox/3.0.7'
	url = "https://stackoverflow.com/questions/42339876/error-unicodedecodeerror-utf-8-codec-cant-decode-byte-0xff-in-position-0-in"
	# headers = {'User-Agent':user_agent}

	# request = urllib.request.Request(url, None, headers)
	page = urllib.request.urlopen(url)
	html = page.read().decode("utf-8")
	soup = BeautifulSoup(html, "html.parser")