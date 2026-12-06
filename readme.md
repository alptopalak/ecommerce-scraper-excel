# E-Commerce Product Scraper & Excel Report Generator

A Python automation tool that extracts structured product data (titles, prices, ratings, and stock availability) from e-commerce catalog pages, cleans currency/text formats, and exports an auto-formatted Excel (`.xlsx`) report.

## Features
- **Multi-Page Scraping:** Automatically iterates through catalog pagination.
- **Data Cleaning:** Converts raw currency strings into numeric values and maps text ratings into integer scores (`1–5`).
- **Auto-Formatted Excel Output:** Generates a timestamped `.xlsx` file with adjusted column widths ready for business analysis.

## Tech Stack
- **Python 3**
- **Requests & BeautifulSoup4** (HTML parsing)
- **Pandas & OpenPyXL** (Data structuring and Excel export)

## Installation & Usage

1. Clone the repository:
   ```bash
git clone https://github.com/alptopalak/ecommerce-scraper-excel.git