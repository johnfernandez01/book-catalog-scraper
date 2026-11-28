#!/usr/bin/env python3
"""Book catalog scraper — sample / demo project.

Pulls book listings from https://books.toscrape.com, a public site
built for practicing web scraping. Supports pagination, retries with
backoff, and writes CSV, Excel, and a self-contained HTML report.

This is a portfolio sample, not a client project.
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import time
from datetime import datetime, timezone
from html import escape
from pathlib import Path

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from tenacity import retry, retry_if_exception_type, stop_after_attempt, wait_exponential

BASE_URL = "https://books.toscrape.com"
CATALOGUE_URL = f"{BASE_URL}/catalogue/page-{{page}}.html"
RATING_MAP = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

HEADERS = {
    "User-Agent": (
        "JohnF-PortfolioScraper/1.0 (sample project; "
        "+https://books.toscrape.com is a public practice site)"
    ),
    "Accept": "text/html,application/xhtml+xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}


class FetchError(Exception):
    """Raised when a page cannot be fetched after retries."""


@retry(
    reraise=True,
    stop=stop_after_attempt(4),
    wait=wait_exponential(multiplier=1, min=1, max=8),
    retry=retry_if_exception_type((requests.RequestException, FetchError)),
)
def fetch_html(session: requests.Session, url: str, timeout: int = 20) -> str:
    """GET a URL with retries. Raises FetchError on non-200 responses."""
    response = session.get(url, timeout=timeout)
    # The practice site sends UTF-8 (£) but may be labelled Latin-1.
    response.encoding = "utf-8"
    if response.status_code == 404:
        # 404 is a clean "no more pages" signal, not retried.
        raise FileNotFoundError(url)
    if response.status_code >= 400:
        raise FetchError(f"HTTP {response.status_code} for {url}")
    response.raise_for_status()
    return response.text


def parse_listing(html: str, page_number: int) -> list[dict]:
    """Parse a catalogue listing page into row dictionaries."""
    soup = BeautifulSoup(html, "lxml")
    rows: list[dict] = []
    for article in soup.select("article.product_pod"):
        anchor = article.select_one("h3 a")
        title = (anchor.get("title") or anchor.get_text(strip=True) if anchor else "").strip()
        href = anchor.get("href", "") if anchor else ""
        product_url = requests.compat.urljoin(f"{BASE_URL}/catalogue/", href)

        price_el = article.select_one("p.price_color")
        price_text = price_el.get_text(strip=True) if price_el else ""
        price_match = re.search(r"(\d+(?:\.\d+)?)", price_text.replace(",", ""))
        price = float(price_match.group(1)) if price_match else None

        rating_el = article.select_one("p.star-rating")
        rating_word = ""
        if rating_el:
            classes = [c for c in rating_el.get("class", []) if c != "star-rating"]
            rating_word = classes[0] if classes else ""
        rating = RATING_MAP.get(rating_word)

        avail_el = article.select_one("p.instock.availability")
        availability = " ".join(avail_el.get_text().split()) if avail_el else ""

        rows.append(
            {
                "title": title,
                "price_gbp": price,
                "rating": rating,
                "rating_label": rating_word,
                "availability": availability,
                "product_url": product_url,
                "page": page_number,
            }
        )
    return rows


def scrape(max_pages: int, delay: float, out_dir: Path) -> dict:
    """Scrape up to max_pages of the catalogue and write outputs."""
    out_dir.mkdir(parents=True, exist_ok=True)
    session = requests.Session()
    session.headers.update(HEADERS)

    started = time.perf_counter()
    books: list[dict] = []
    pages_fetched = 0
    errors: list[str] = []

    for page in range(1, max_pages + 1):
        url = CATALOGUE_URL.format(page=page)
        try:
            html = fetch_html(session, url)
        except FileNotFoundError:
            break
        except Exception as exc:  # noqa: BLE001 — surface and continue for a demo run
            errors.append(f"page {page}: {exc}")
            continue

        page_rows = parse_listing(html, page)
        if not page_rows:
            break
        books.extend(page_rows)
        pages_fetched += 1
        if delay:
            time.sleep(delay)

    elapsed = time.perf_counter() - started
    generated_at = datetime.now(timezone.utc).astimezone().strftime("%Y-%m-%d %H:%M %Z")

    csv_path = out_dir / "books.csv"
    xlsx_path = out_dir / "books.xlsx"
    report_path = out_dir / "report.html"

    write_csv(books, csv_path)
    write_xlsx(books, xlsx_path)
    write_report(
        books,
        report_path,
        pages_fetched=pages_fetched,
        elapsed=elapsed,
        generated_at=generated_at,
        errors=errors,
        source_path=Path(__file__),
    )

    return {
        "books": len(books),
        "pages": pages_fetched,
        "elapsed": elapsed,
        "csv": csv_path,
        "xlsx": xlsx_path,
        "report": report_path,
        "errors": errors,
    }


def write_csv(books: list[dict], path: Path) -> None:
    fieldnames = [
        "title",
        "price_gbp",
        "rating",
        "rating_label",
        "availability",
        "product_url",
        "page",
    ]
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(books)


def write_xlsx(books: list[dict], path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Books"

    headers = [
        "Title",
        "Price (GBP)",
        "Rating",
        "Rating label",
        "Availability",
        "Product URL",
        "Catalogue page",
    ]
    header_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="0F2C4C")
    header_align = Alignment(horizontal="left", vertical="center")
    thin = Border(
        left=Side(style="thin", color="D0D7DE"),
        right=Side(style="thin", color="D0D7DE"),
        top=Side(style="thin", color="D0D7DE"),
        bottom=Side(style="thin", color="D0D7DE"),
    )
    alt_fill = PatternFill("solid", fgColor="F4F7FA")
    money_format = "£#,##0.00"

    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:G{max(len(books) + 1, 1)}"

    for index, book in enumerate(books, start=2):
        sheet.append(
            [
                book["title"],
                book["price_gbp"],
                book["rating"],
                book["rating_label"],
                book["availability"],
                book["product_url"],
                book["page"],
            ]
        )
        for cell in sheet[index]:
            cell.border = thin
            cell.alignment = Alignment(vertical="center")
            if index % 2 == 0:
                cell.fill = alt_fill
        sheet[f"B{index}"].number_format = money_format

    widths = [48, 14, 10, 14, 18, 56, 16]
    for idx, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(idx)].width = width
    sheet.row_dimensions[1].height = 22

    workbook.save(path)


def write_report(
    books: list[dict],
    path: Path,
    *,
    pages_fetched: int,
    elapsed: float,
    generated_at: str,
    errors: list[str],
    source_path: Path,
) -> None:
    prices = [b["price_gbp"] for b in books if isinstance(b["price_gbp"], float)]
    avg_price = (sum(prices) / len(prices)) if prices else 0
    ratings = [b["rating"] for b in books if isinstance(b["rating"], int)]
    avg_rating = (sum(ratings) / len(ratings)) if ratings else 0

    # Show a viewport-friendly slice so a 1600x1200 screenshot includes the table footer.
    preview = books[:22]
    more = max(len(books) - len(preview), 0)

    try:
        source = source_path.read_text(encoding="utf-8")
    except OSError:
        source = "# source unavailable"
    # Keep a representative slice of the scraper for the report sidebar.
    excerpt = "\n".join(source.splitlines()[0:120])

    def stars(rating: int | None) -> str:
        if not rating:
            return "—"
        return "★" * rating + "☆" * (5 - rating)

    rows_html = []
    for book in preview:
        price = f"£{book['price_gbp']:.2f}" if book["price_gbp"] is not None else "—"
        rows_html.append(
            "<tr>"
            f"<td>{escape(book['title'])}</td>"
            f"<td class='num'>{price}</td>"
            f"<td class='stars' title='{book['rating'] or 0} of 5'>{stars(book['rating'])}</td>"
            f"<td>{escape(book['availability'])}</td>"
            f"<td class='num'>{book['page']}</td>"
            "</tr>"
        )

    errors_html = (
        "<p class='errors'>Fetch notes: " + escape("; ".join(errors)) + "</p>"
        if errors
        else ""
    )
    more_html = (
        f"<p class='more'>Showing {len(preview)} of {len(books)} rows. "
        "The full dataset is in books.csv and books.xlsx.</p>"
        if more
        else ""
    )

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Book Catalog Scraper — sample output</title>
  <style>
    :root {{
      --ink: #102033;
      --muted: #5b6b7c;
      --line: #d7dee6;
      --bg: #f3f6f9;
      --paper: #ffffff;
      --navy: #0f2c4c;
      --teal: #1f7a6c;
      --gold: #c9a227;
    }}
    * {{ box-sizing: border-box; }}
    html, body {{ margin: 0; padding: 0; background: var(--bg); color: var(--ink);
      font: 15px/1.5 "Liberation Sans", "Nimbus Sans", "Helvetica Neue", Arial, sans-serif; }}
    .page {{ max-width: 1520px; margin: 0 auto; padding: 28px 32px 40px; }}
    header.hero {{
      background: var(--navy); color: #fff; border-radius: 16px; padding: 28px 32px 24px;
      display: grid; grid-template-columns: 1.4fr auto; gap: 24px; align-items: end;
    }}
    .eyebrow {{ letter-spacing: 0.12em; text-transform: uppercase; font-size: 11px;
      color: #9ec9c2; margin: 0 0 8px; }}
    h1 {{ font-size: 32px; line-height: 1.15; margin: 0 0 8px; font-weight: 650; }}
    .sub {{ margin: 0; color: #d5dde6; max-width: 46rem; }}
    .stats {{ display: flex; gap: 18px; }}
    .stat {{ background: rgba(255,255,255,0.07); border: 1px solid rgba(255,255,255,0.1);
      border-radius: 12px; min-width: 120px; padding: 12px 16px; }}
    .stat b {{ display: block; font-size: 22px; font-variant-numeric: tabular-nums; }}
    .stat span {{ color: #b7c3cf; font-size: 12px; }}
    .layout {{ display: grid; grid-template-columns: 1.7fr 1fr; gap: 22px; margin-top: 22px; }}
    .card {{ background: var(--paper); border: 1px solid var(--line); border-radius: 14px;
      box-shadow: 0 1px 2px rgba(16,32,51,0.04); overflow: hidden; }}
    .card h2 {{ margin: 0; font-size: 15px; padding: 14px 18px; border-bottom: 1px solid var(--line);
      letter-spacing: 0.02em; }}
    table {{ width: 100%; border-collapse: collapse; }}
    th, td {{ text-align: left; padding: 8px 14px; border-bottom: 1px solid var(--line);
      vertical-align: top; }}
    th {{ font-size: 11px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--muted);
      background: #f7f9fb; }}
    td {{ font-size: 13.5px; }}
    tr:last-child td {{ border-bottom: 0; }}
    .num {{ font-variant-numeric: tabular-nums; white-space: nowrap; }}
    .stars {{ color: var(--gold); letter-spacing: 0.05em; white-space: nowrap; }}
    .more, .errors {{ margin: 0; padding: 12px 18px; color: var(--muted); font-size: 13px;
      border-top: 1px solid var(--line); }}
    pre {{ margin: 0; padding: 16px 18px 20px; overflow: auto; max-height: 980px;
      font: 12px/1.55 "Liberation Mono", "DejaVu Sans Mono", "Nimbus Mono", monospace;
      background: #0d1b2a; color: #d6e0ea; }}
    .note {{ color: var(--muted); font-size: 13px; margin: 16px 2px 0; }}
  </style>
</head>
<body>
  <div class="page">
    <header class="hero">
      <div>
        <p class="eyebrow">Sample / demo project</p>
        <h1>Book catalog scraper</h1>
        <p class="sub">Live output from a Python scraper that paginates
        <strong>books.toscrape.com</strong>, retries failed requests, and writes CSV and Excel.
        This is a portfolio sample, not a client engagement.</p>
      </div>
      <div class="stats">
        <div class="stat"><b>{len(books)}</b><span>books scraped</span></div>
        <div class="stat"><b>{pages_fetched}</b><span>catalogue pages</span></div>
        <div class="stat"><b>£{avg_price:.2f}</b><span>average price</span></div>
        <div class="stat"><b>{avg_rating:.1f}</b><span>average rating</span></div>
      </div>
    </header>
    <div class="layout">
      <section class="card">
        <h2>Scraped listings — generated {escape(generated_at)} in {elapsed:.1f}s</h2>
        <table>
          <thead>
            <tr>
              <th>Title</th>
              <th>Price</th>
              <th>Rating</th>
              <th>Availability</th>
              <th>Page</th>
            </tr>
          </thead>
          <tbody>
            {''.join(rows_html)}
          </tbody>
        </table>
        {more_html}
        {errors_html}
      </section>
      <aside class="card">
        <h2>scraper.py (excerpt)</h2>
        <pre>{escape(excerpt)}</pre>
      </aside>
    </div>
    <p class="note">Source: books.toscrape.com, a public practice site. Full source is in scraper.py.</p>
  </div>
</body>
</html>
"""
    path.write_text(html, encoding="utf-8")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Scrape books.toscrape.com into CSV, Excel, and HTML.")
    parser.add_argument("--max-pages", type=int, default=5, help="Maximum catalogue pages to fetch (20 books each).")
    parser.add_argument("--delay", type=float, default=0.25, help="Seconds to wait between page requests.")
    parser.add_argument("--out-dir", type=Path, default=Path(__file__).parent / "output")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    result = scrape(max_pages=args.max_pages, delay=args.delay, out_dir=args.out_dir)
    print(f"Scraped {result['books']} books from {result['pages']} pages in {result['elapsed']:.1f}s")
    print(f"CSV:    {result['csv']}")
    print(f"Excel:  {result['xlsx']}")
    print(f"Report: {result['report']}")
    if result["errors"]:
        print("Notes:", *result["errors"], sep="\n  ")
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
