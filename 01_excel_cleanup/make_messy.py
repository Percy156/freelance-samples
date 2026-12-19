"""Generate a realistic messy CRM/contacts export (fake data) for the demo."""
import random, csv
random.seed(7)
first = ["John","Maria","wei","Aisha","Carlos","Emily","raj","Sofia","DAVID","Linh","Omar","Grace"]
last = ["Smith","Garcia","Chen","Khan","Lopez","Nguyen","Patel","Rossi","Brown","Tran","Ali","Kim"]
cities = ["Philadelphia","phila","Phila.","Philadelphia, PA","Camden","Cherry Hill","NYC","New York"]
date_fmts = ["%Y-%m-%d","%m/%d/%Y","%d-%b-%y","%b %d, %Y"]
import datetime as dt
rows=[]
for i in range(240):
    f,l = random.choice(first), random.choice(last)
    d = dt.date(2025,1,1)+dt.timedelta(days=random.randint(0,700))
    phone = random.choice(["(215) 555-{:04d}","215.555.{:04d}","+1 215 555 {:04d}","2155550{:03d}"]).format(random.randint(0,999))
    email = f"{f}.{l}{random.randint(1,99)}@{random.choice(['example.com','Example.org','example.net','example.com '])}"
    amt = random.choice(["$1,200.50","1200.5","USD 980","  450 ","n/a",""," $75.00"])
    rows.append([f"  {f} {l}", email.upper() if random.random()<.15 else email, phone,
                 random.choice(cities), d.strftime(random.choice(date_fmts)), amt,
                 random.choice(["Active","active ","ACTIVE","Inactive","inactive",""])])
rows += random.sample(rows, 25)  # exact duplicates
for r in random.sample(rows, 10):  # near-dupes: same email, different case/spacing
    rows.append([r[0].strip(), r[1].lower()+" ", r[2], r[3], r[4], r[5], r[6]])
for r in random.sample(rows, 6):  # garbage phones / unknown cities
    rows[rows.index(r)] = [r[0], r[1], random.choice(["555-12","call me","","ext 44"]), random.choice(["Phl","Wilmington"," "]), r[4], r[5], r[6]]
for r in random.sample(rows, 5):  # same person re-signed up later with a new date
    rows.append([r[0], r[1], r[2], r[3], "2026-11-30", "$310.00", "Active"])
random.shuffle(rows)
with open("messy_contacts.csv","w",newline="") as fh:
    w=csv.writer(fh); w.writerow(["Name","E-mail","Phone #","City","Signup Date","Last Order","status"]); w.writerows(rows)
print(len(rows),"rows written")
