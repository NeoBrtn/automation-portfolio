# 01 · Web scraper → CSV / Google Sheets

![Preview](preview.png)

## The problem
A client wants the full product catalog of a website (title, category, price, stock, rating) in a spreadsheet, kept up to date automatically, and wants to know when prices change.

## The solution
`scraper.py` crawls [books.toscrape.com](https://books.toscrape.com), a sandbox site made for scraping practice:

- **Every category, every page.** Reads the category list, then follows the "next" link until the last page.
- **Robust.** Retries with exponential backoff on network errors, 429 and 5xx responses, and respects `Retry-After`. A malformed product is logged and skipped without stopping the run. A failing category is logged and the run continues.
- **Polite.** A fixed delay between requests and an identifying User-Agent.
- **Clean output.** Typed rows: price as a number, stock as a boolean, rating as 1–5, and absolute URLs.
- **Change detection.** Compares with the previous CSV and logs every price change.
- **Google Sheets export (optional).** `--sheet "My sheet"` replaces the sheet's content through a service account.
- **Scheduled.** The GitHub Actions workflow in [`.github/workflows/scraper.yml`](../.github/workflows/scraper.yml) runs every Monday and commits the new CSV. A cron line works the same on a server.

**Result:** 1,000 books across 50 categories in about 40 seconds → [`output/books.csv`](output/books.csv)

| title | category | price_gbp | in_stock | rating |
|---|---|---|---|---|
| It's Only the Himalayas | Travel | 45.17 | True | 2 |
| Full Moon over Noah’s Ark | Travel | 49.43 | True | 4 |
| See America: A Celebration of Our National Parks | Travel | 48.87 | True | 3 |

## How to run
```bash
pip install -r requirements.txt
python scraper.py                          # everything -> output/books.csv
python scraper.py --categories Travel Poetry
python scraper.py --sheet "Book prices" --credentials service_account.json
```

Run it daily with cron:
```
0 7 * * * cd /path/to/01-web-scraper && python3 scraper.py >> scrape.log 2>&1
```

## Adapting it to another site
Change `categories()` and `parse_card()` to match the new site's HTML. Retries, pagination, export and scheduling stay the same.
