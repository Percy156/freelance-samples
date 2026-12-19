# Sample 1: Messy CSV -> clean, audited Excel workbook

**Gig it shows:** "Clean up my spreadsheet / dedupe my contact list / fix my CRM export" ($30-$150 jobs).

```bash
python3 clean.py messy_contacts.csv clean_contacts.xlsx
```

| Before (`messy_contacts.csv`) | After (`clean_contacts.xlsx`) |
|---|---|
| 280 rows with exact and email duplicates | 239 unique contacts |
| Phones in 4 formats (`215.555.0123`, `+1 215 555 0123`...) | One format: `(215) 555-0123` |
| 11 city spellings (`phila`, `Phila.`, `NYC`...) | 7 canonical values |
| Dates in 4 formats, stored as text | Real Excel dates |
| Money as text (`$1,200.50`, `USD 980`, `n/a`) | Numbers, `$` formatted, summable |
| Nothing flags bad data | **Issues** sheet lists 12 rows a human should check |

The workbook has four sheets: **Clean data** (filters, frozen header), **Summary** (contacts by city x status, $ totals), **Issues** (unparseable phones / unknown cities with source row numbers), **Change log** (every step and how many rows it touched, so the client can trust it).

Data is synthetic (`make_messy.py`). Turnaround on a real file like this: same day.
