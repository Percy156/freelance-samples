"""Clean a messy contacts/orders CSV into a formatted Excel workbook.

Usage: python3 clean.py messy_contacts.csv clean_contacts.xlsx

What it does (each step is logged in the 'Change log' sheet so the client can audit it):
  - trims whitespace, title-cases names, lower-cases emails
  - normalizes US phones to (215) 555-0123, flags ones that can't be parsed
  - maps city spelling variants to one canonical value
  - parses mixed date formats to real Excel dates
  - parses money strings ("$1,200.50", "USD 980", "n/a") to numbers
  - normalizes status values
  - removes exact duplicates and duplicates by email (keeps the most recent signup)
  - writes Clean data, Summary (pivot by city/status), Issues and Change log sheets
"""
import re
import sys

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

CITY_MAP = {
    "philadelphia": "Philadelphia, PA", "phila": "Philadelphia, PA", "phila.": "Philadelphia, PA",
    "philadelphia, pa": "Philadelphia, PA", "camden": "Camden, NJ", "cherry hill": "Cherry Hill, NJ",
    "nyc": "New York, NY", "new york": "New York, NY",
}


def norm_phone(s):
    digits = re.sub(r"\D", "", str(s))
    if len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]
    if len(digits) != 10:
        return None
    return f"({digits[:3]}) {digits[3:6]}-{digits[6:]}"


def norm_money(s):
    s = str(s).strip()
    if s.lower() in ("", "n/a", "nan", "none", "-"):
        return None
    s = re.sub(r"(?i)usd|\$|,|\s", "", s)
    try:
        return round(float(s), 2)
    except ValueError:
        return None


def main(src, dst):
    raw = pd.read_csv(src, dtype=str, keep_default_na=False)
    log, issues = [], []
    df = raw.rename(columns={"Name": "name", "E-mail": "email", "Phone #": "phone", "City": "city",
                             "Signup Date": "signup_date", "Last Order": "last_order_usd", "status": "status"})
    n0 = len(df)

    df["name"] = df["name"].str.strip().str.title()
    df["email"] = df["email"].str.strip().str.lower()
    log.append(("Trim + case", "Names title-cased, emails lower-cased", n0))

    phones = df["phone"].map(norm_phone)
    for i in df.index[phones.isna()]:
        issues.append((i + 2, "phone", df.at[i, "phone"], "Could not parse as US number"))
    df["phone"] = phones
    log.append(("Phones", "Normalized to (XXX) XXX-XXXX", int(phones.notna().sum())))

    city = df["city"].str.strip().str.lower().map(CITY_MAP)
    for i in df.index[city.isna()]:
        issues.append((i + 2, "city", df.at[i, "city"], "Unknown city spelling"))
    df["city"] = city.fillna(df["city"].str.strip())
    log.append(("Cities", f"{raw['City'].str.strip().nunique()} spellings -> {df['city'].nunique()} values", n0))

    df["signup_date"] = pd.to_datetime(df["signup_date"], format="mixed", errors="coerce").dt.date
    log.append(("Dates", "Mixed formats parsed to real dates", int(df["signup_date"].notna().sum())))

    money = df["last_order_usd"].map(norm_money)
    log.append(("Amounts", "Strings like '$1,200.50' / 'USD 980' -> numbers; blanks/n/a -> empty", int(money.notna().sum())))
    df["last_order_usd"] = money

    df["status"] = df["status"].str.strip().str.title().replace("", "Unknown")
    log.append(("Status", "Active/Inactive/Unknown", n0))

    before = len(df)
    df = df.drop_duplicates()
    log.append(("Exact duplicates", "Removed", before - len(df)))
    before = len(df)
    df = df.sort_values("signup_date", ascending=False).drop_duplicates("email", keep="first")
    log.append(("Duplicate emails", "Kept most recent signup", before - len(df)))
    df = df.sort_values(["name", "email"]).reset_index(drop=True)

    summary = (df.pivot_table(index="city", columns="status", values="email", aggfunc="count", fill_value=0)
                 .assign(Total=lambda t: t.sum(axis=1)).sort_values("Total", ascending=False))
    revenue = df.groupby("city")["last_order_usd"].sum().rename("Last-order $ total")
    summary = summary.join(revenue).reset_index()

    with pd.ExcelWriter(dst, engine="openpyxl") as xw:
        df.to_excel(xw, "Clean data", index=False)
        summary.to_excel(xw, "Summary", index=False)
        pd.DataFrame(issues, columns=["source_row", "field", "value", "problem"]).to_excel(xw, "Issues", index=False)
        pd.DataFrame(log, columns=["step", "what", "rows"]).to_excel(xw, "Change log", index=False)
        head = PatternFill("solid", fgColor="1F3A5F")
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for c in ws[1]:
                c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), head, Alignment(horizontal="center")
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col) + 2
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(width, 45)
        ws = xw.book["Clean data"]
        for c in ws["F"][1:]:
            c.number_format = '"$"#,##0.00'
        for c in ws["E"][1:]:
            c.number_format = "yyyy-mm-dd"

    print(f"{n0} raw rows -> {len(df)} clean rows, {len(issues)} issues flagged -> {dst}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "messy_contacts.csv",
         sys.argv[2] if len(sys.argv) > 2 else "clean_contacts.xlsx")
