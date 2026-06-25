# Price Tracker Automation with Python

Automated price tracking tool that scrapes product prices from the web, stores price history in Excel, and generates a color-coded report showing price changes.

## Features

- Scrapes product prices automatically from the web
- Saves price history in Excel with date and time
- Detects price changes between runs
- Generates a color-coded report (red = price up, green = price down, white = no change)
- Avoids duplicate entries in the report

## Tech Stack

- Python 3
- requests — HTTP requests
- BeautifulSoup4 — web scraping
- openpyxl — Excel reading and writing

## Installation

```bash
pip install -r requirements.txt
```

## Usage

1. Run the script:

```bash
python scraper.py
```

2. Open `historial_precios.xlsx` to see the full price history and the color-coded report.

## Notes

Built with [Books to Scrape](https://books.toscrape.com) — a sandbox site designed for scraping practice. Adaptable to any e-commerce platform.

## Author

Miguel Cuellar — Python Developer based in Canada  
[Fiverr Profile](https://www.fiverr.com/miguelcuellar24)

## License

MIT