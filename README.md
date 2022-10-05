Web Scraper
===========

Contractor web scraper script.

This program automates web searches and pulls contact
information from service providers' webpages. It
searches for relevant keywords (fireplace, masonry, pest
control, etc.) in conjunction with a number of webpage
construction services (wix.com, jimdo.com, godaddy.com,
etc.) to find independent business websites. Scrape results
are sent to the email address provided on the command line.

	Arguments:
		Flag: Changes recency of search results.
			Possible values:
				-a: Top results of all time.
				-w:	Top results from the last week.

		Email address: Destination address for sending results.

	Example:
		$ python3 web_scraper.py -a address@gmail.com
