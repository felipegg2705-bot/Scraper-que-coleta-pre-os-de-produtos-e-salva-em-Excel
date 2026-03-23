Price Scraper — Automated Product Price Collector
Automatically collects product prices from websites and saves them to a formatted Excel spreadsheet.
What it does

Visits product pages and extracts: name, price, availability and rating
Saves everything to a clean, formatted Excel file with color coding
Adds a summary section (average price, cheapest, most expensive)
Runs automatically — just set the URLs and execute

Technologies used

Python 3.10+
requests — HTTP requests
BeautifulSoup4 — HTML parsing
openpyxl — Excel file generation
lxml — HTML parser

How to run
1. Clone the repository
bashgit clone https://github.com/your-username/price-scraper.git
cd price-scraper
2. Install dependencies
bashpip install -r requirements.txt
3. Add your product URLs
Open scraper.py and edit the URLS_PARA_MONITORAR list:
pythonURLS_PARA_MONITORAR = [
    "https://your-store.com/product-1",
    "https://your-store.com/product-2",
]
4. Run
bashpython scraper.py
The file precos_produtos.xlsx will be generated in the same folder.
Excel output
ColumnDescriptionProductFull product namePricePrice in original currencyAvailabilityIn stock / Out of stockRatingStar rating (1–5)URLOriginal product pageDateDate and time of collection
Use cases

Monitor competitor prices daily
Track price changes over time
Generate reports for purchasing decisions
E-commerce price intelligence

License
MIT — free to use and modify.
