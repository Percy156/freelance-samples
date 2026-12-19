"""Polite, resumable catalog scraper -> CSV + JSON + Excel.

Demo target: books.toscrape.com, a public sandbox built for scraping practice.
Usage: python3 scrape.py [--max-pages N] [--out books]

Features clients ask for: pagination, detail-page enrichment, retries with backoff,
rate limiting, a resume checkpoint, de-duplication, typed fields, run summary.
"""
import argparse, csv, json, os, time
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup

BASE = "https://books.toscrape.com/"
RATING = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
S = requests.Session()
S.headers["User-Agent"] = "portfolio-demo-scraper/1.0 (+polite, 1 req/0.5s)"


def get(url, tries=6, delay=0.5):
    for i in range(tries):
        try:
            r = S.get(url, timeout=30)
            if r.status_code == 200:
                time.sleep(delay)  # rate limit
                r.encoding = "utf-8"
                return BeautifulSoup(r.text, "html.parser")
            if r.status_code == 404:
                return None
        except requests.RequestException:
            pass
        time.sleep(2 ** i)  # backoff
    raise RuntimeError(f"failed after {tries} tries: {url}")


def parse_detail(url):
    soup = get(url)
    table = {r.th.text: r.td.text for r in soup.select("table.table tr")}
    desc = soup.select_one("#product_description + p")
    stock = table.get("Availability", "")
    return {
        "upc": table.get("UPC"),
        "category": soup.select("ul.breadcrumb li a")[-1].text.strip(),
        "in_stock": int("".join(c for c in stock if c.isdigit()) or 0),
        "description": desc.text.strip()[:300] if desc else "",
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--max-pages", type=int, default=3)
    ap.add_argument("--out", default="books")
    a = ap.parse_args()
    ckpt = f"{a.out}.checkpoint.json"
    rows = json.load(open(ckpt)) if os.path.exists(ckpt) else []
    seen = {r["url"] for r in rows}
    url, page = urljoin(BASE, "catalogue/page-1.html"), 1
    t0 = time.time()
    failed = None
    while url and page <= a.max_pages:
        try:
            soup = get(url)
        except RuntimeError as e:
            failed = str(e); break
        for card in soup.select("article.product_pod"):
            link = urljoin(url, card.h3.a["href"])
            if link in seen:
                continue
            row = {
                "title": card.h3.a["title"],
                "price_gbp": float(card.select_one(".price_color").text.lstrip("£Â")),
                "rating": RATING[card.select_one("p.star-rating")["class"][1]],
                "url": link,
            }
            try:
                row.update(parse_detail(link))
            except RuntimeError as e:
                failed = str(e); break
            rows.append(row); seen.add(link)
        json.dump(rows, open(ckpt, "w"))  # resume point after every page
        if failed:
            break
        nxt = soup.select_one("li.next a")
        url = urljoin(url, nxt["href"]) if nxt else None
        print(f"page {page}: {len(rows)} items so far")
        page += 1

    df = pd.DataFrame(rows)
    df.to_csv(f"{a.out}.csv", index=False, quoting=csv.QUOTE_NONNUMERIC)
    df.to_json(f"{a.out}.json", orient="records", indent=1, force_ascii=False)
    df.to_excel(f"{a.out}.xlsx", index=False)
    if failed:
        print(f"STOPPED EARLY ({failed}); partial results saved, rerun to resume from {ckpt}")
    else:
        os.remove(ckpt)
    print(f"done: {len(df)} items, {df['category'].nunique()} categories, "
          f"avg price £{df['price_gbp'].mean():.2f}, {time.time()-t0:.0f}s -> {a.out}.csv/.json/.xlsx")


if __name__ == "__main__":
    main()
