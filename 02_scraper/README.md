# Sample 2: Polite, resumable catalog scraper -> CSV / JSON / Excel

**Gig it shows:** "Scrape this site into a spreadsheet" ($30-$250 jobs).
Demo target: books.toscrape.com, a public sandbox made for scraping practice.

```bash
python3 scrape.py --max-pages 3 --out books
```

What a client gets:
- **List + detail pages:** title, price, rating from the listing, then UPC, category, stock count and description from each product page.
- **Typed, de-duplicated output** in three formats (`books.csv`, `books.json`, `books.xlsx`).
- **Polite by default:** a named User-Agent, 0.5 s between requests, exponential backoff on errors.
- **Resumable:** saves a checkpoint after every page. This was tested for real: the sandbox site went down after 40 items. The scraper saved the partial results and stopped cleanly, and the next run resumed and finished all 100 items without re-scraping any.
- **Run summary:** row count, categories, average price, runtime.

Demo output: 100 books across 29 categories, each with its UPC, stock count and description (`--max-pages 5`; the full catalog is 50 pages).

For JavaScript-heavy sites, swap `requests` for Playwright and keep the same structure. Only public pages are scraped, in line with each site's terms.
