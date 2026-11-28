# Book Catalog Scraper

A sample Python project that scrapes the public practice site [books.toscrape.com](https://books.toscrape.com), follows catalogue pagination, retries failed requests with exponential backoff, and writes the results to CSV, Excel, and a self-contained HTML report.

This is a demo built for a freelance portfolio. It is not a client project and does not report anyone else's results.

## Run it

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python scraper.py --max-pages 5 --out-dir output
```

Then open `output/report.html`.

## What it writes

- `output/books.csv` — every listing row
- `output/books.xlsx` — the same data, with a frozen header, filter, and currency format
- `output/report.html` — a readable table of the output next to an excerpt of the scraper source

Each listing includes title, price in GBP, star rating, availability text, product URL, and catalogue page number. The default run fetches five pages (up to 100 books) and waits briefly between requests so the practice site is not hammered. Pass a higher `--max-pages` value to go further; the site has 50 pages.

## Layout

- `scraper.py` — fetch, parse, retry, and export
- `requirements.txt` — requests, Beautiful Soup, lxml, openpyxl, tenacity
- `screenshots/` — rendered views of the report
