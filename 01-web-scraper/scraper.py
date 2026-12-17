"""Catalog scraper for books.toscrape.com (a sandbox site built for scraping practice).

Walks every category, follows pagination, and exports one row per book to CSV.
Optionally pushes the result to a Google Sheet and reports price changes since
the previous run.

Usage:
    python scraper.py                        # scrape everything -> output/books.csv
    python scraper.py --categories Travel Poetry
    python scraper.py --sheet "Book prices"  # also upload to Google Sheets
"""

from __future__ import annotations

import argparse
import csv
import logging
import time
from dataclasses import asdict, dataclass, fields
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://books.toscrape.com/"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
OUTPUT_DIR = Path(__file__).parent / "output"

log = logging.getLogger("scraper")


@dataclass
class Book:
    title: str
    category: str
    price_gbp: float
    in_stock: bool
    rating: int
    url: str
    scraped_at: str


def make_session() -> requests.Session:
    """HTTP session that retries on network errors and 429/5xx with backoff."""
    retry = Retry(
        total=5,
        backoff_factor=1.0,  # 1s, 2s, 4s, 8s...
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET",),
        respect_retry_after_header=True,
    )
    session = requests.Session()
    session.mount("https://", HTTPAdapter(max_retries=retry))
    session.headers["User-Agent"] = "automation-portfolio-demo/1.0"
    return session


class Scraper:
    def __init__(self, session: requests.Session, delay: float = 0.3):
        self.session = session
        self.delay = delay  # be polite: pause between requests

    def get_soup(self, url: str) -> BeautifulSoup:
        time.sleep(self.delay)
        resp = self.session.get(url, timeout=20)
        resp.raise_for_status()
        resp.encoding = "utf-8"
        return BeautifulSoup(resp.text, "html.parser")

    def categories(self) -> dict[str, str]:
        soup = self.get_soup(BASE_URL)
        links = soup.select("div.side_categories ul li ul li a")
        return {a.get_text(strip=True): urljoin(BASE_URL, a["href"]) for a in links}

    def scrape_category(self, name: str, url: str) -> list[Book]:
        books: list[Book] = []
        page = 1
        while url:
            log.info("%s - page %d", name, page)
            soup = self.get_soup(url)
            now = datetime.now(timezone.utc).isoformat(timespec="seconds")
            for card in soup.select("article.product_pod"):
                try:
                    books.append(self.parse_card(card, name, url, now))
                except (KeyError, ValueError, AttributeError) as exc:
                    # One malformed card must not kill the whole run.
                    log.warning("Skipped a card on %s: %s", url, exc)
            next_link = soup.select_one("li.next a")
            url = urljoin(url, next_link["href"]) if next_link else None
            page += 1
        return books

    @staticmethod
    def parse_card(card, category: str, page_url: str, now: str) -> Book:
        link = card.select_one("h3 a")
        price_text = card.select_one("p.price_color").get_text(strip=True)
        rating_class = card.select_one("p.star-rating")["class"]
        rating = next(RATINGS[c] for c in rating_class if c in RATINGS)
        stock_text = card.select_one("p.instock.availability").get_text(strip=True)
        return Book(
            title=link["title"],
            category=category,
            price_gbp=float(price_text.lstrip("£Â")),
            in_stock="In stock" in stock_text,
            rating=rating,
            url=urljoin(page_url, link["href"]),
            scraped_at=now,
        )


def read_previous(path: Path) -> dict[str, float]:
    if not path.exists():
        return {}
    with path.open(newline="", encoding="utf-8") as f:
        return {row["url"]: float(row["price_gbp"]) for row in csv.DictReader(f)}


def write_csv(books: list[Book], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=[fl.name for fl in fields(Book)])
        writer.writeheader()
        writer.writerows(asdict(b) for b in books)


def price_changes(books: list[Book], previous: dict[str, float]) -> list[str]:
    changes = []
    for b in books:
        old = previous.get(b.url)
        if old is not None and old != b.price_gbp:
            changes.append(f"{b.title}: £{old:.2f} -> £{b.price_gbp:.2f}")
    return changes


def upload_to_sheet(books: list[Book], sheet_name: str, credentials: str) -> None:
    """Replace the first worksheet of `sheet_name` with the scraped rows.

    Needs a Google service account JSON key; share the sheet with the
    service account's email first.
    """
    import gspread  # optional dependency, only needed for this step

    client = gspread.service_account(filename=credentials)
    ws = client.open(sheet_name).sheet1
    header = [fl.name for fl in fields(Book)]
    rows = [[getattr(b, h) for h in header] for b in books]
    ws.clear()
    ws.update([header] + rows, "A1")
    log.info("Uploaded %d rows to Google Sheet '%s'", len(rows), sheet_name)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--categories", nargs="*", help="only scrape these categories")
    parser.add_argument("--out", type=Path, default=OUTPUT_DIR / "books.csv")
    parser.add_argument("--sheet", help="Google Sheet name to upload to")
    parser.add_argument("--credentials", default="service_account.json")
    parser.add_argument("--delay", type=float, default=0.3)
    args = parser.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    scraper = Scraper(make_session(), delay=args.delay)

    cats = scraper.categories()
    if args.categories:
        wanted = {c.lower() for c in args.categories}
        cats = {k: v for k, v in cats.items() if k.lower() in wanted}
    log.info("Scraping %d categories", len(cats))

    books: list[Book] = []
    for name, url in cats.items():
        try:
            books.extend(scraper.scrape_category(name, url))
        except requests.RequestException as exc:
            log.error("Category %s failed after retries: %s", name, exc)

    previous = read_previous(args.out)
    write_csv(books, args.out)
    log.info("Wrote %d books to %s", len(books), args.out)

    for line in price_changes(books, previous):
        log.info("PRICE CHANGE %s", line)

    if args.sheet:
        upload_to_sheet(books, args.sheet, args.credentials)


if __name__ == "__main__":
    main()
