import csv, io, sys
from collections import defaultdict

FILE = r"C:\Users\97250\Downloads\transactions.csv"
OUT  = r"C:\Users\97250\Desktop\עסק K defense\תחילת עבודה עם קלוד כללי\riseup_summary.txt"

months_he = {
    "2026-01": "ינואר", "2026-02": "פברואר", "2026-03": "מרץ",
    "2026-04": "אפריל", "2026-05": "מאי"
}

# Read file, strip double BOM
with open(FILE, "rb") as f:
    raw = f.read()
text = raw.decode("utf-8")
while text.startswith("﻿"):
    text = text[1:]

reader = csv.DictReader(io.StringIO(text))
# Detect actual header keys
headers = reader.fieldnames

# Find column names (handle encoding)
col_month = headers[0]   # שייך לתזרים חודש
col_name  = headers[1]   # שם העסק
col_date  = headers[4]   # תאריך התשלום
col_amount= headers[8]   # סכום
col_cat   = headers[12]  # קטגוריה בתזרים
col_excl  = headers[13]  # האם מוחרג מהתזרים?
col_notes = headers[14]  # הערות

by_month_cat = defaultdict(lambda: defaultdict(list))
business_txns = defaultdict(list)
income_txns   = defaultdict(list)

rows = list(reader)
for row in rows:
    month = row[col_month].strip()
    if month not in months_he:
        continue
    excluded = row[col_excl].strip().lower()
    if excluded == "true":
        continue

    name   = row[col_name].strip()
    amount_str = row[col_amount].strip()
    cat    = row[col_cat].strip()
    notes  = row[col_notes].strip()
    date   = row[col_date].strip()

    try:
        amount = float(amount_str)
    except ValueError:
        continue

    by_month_cat[month][cat].append(amount)

    if amount > 0:
        income_txns[month].append((name, amount, cat, date))

    is_business = (cat == "עסק") or ("FACEBK" in name and cat in ("דיגיטל", "הוצאות משתנות"))
    if is_business:
        business_txns[month].append((name, amount, cat, notes, date))

lines = []
lines.append("=" * 70)
lines.append("סיכום הוצאות לפי קטגוריה — לפי חודש")
lines.append("=" * 70)

for mk in sorted(months_he):
    if mk not in by_month_cat:
        continue
    lines.append(f"\n{months_he[mk]} ({mk})")
    lines.append("-" * 50)
    total_out = total_in = 0
    for cat, amounts in sorted(by_month_cat[mk].items()):
        s = sum(amounts)
        arrow = "<<" if s > 0 else ">>"
        lines.append(f"  {arrow}  {cat:25s}  {abs(s):>10,.2f}  ({len(amounts)} פעולות)")
        if s < 0: total_out += s
        else:     total_in  += s
    lines.append(f"  {'':27s}  {'-------':>10}")
    lines.append(f"  {'סהכ הכנסות':27s}  {total_in:>10,.2f}")
    lines.append(f"  {'סהכ הוצאות':27s}  {abs(total_out):>10,.2f}")
    lines.append(f"  {'יתרה':27s}  {total_in+total_out:>10,.2f}")

lines.append("\n" + "=" * 70)
lines.append("פירוט תנועות עסקיות (קטגוריה: עסק + Facebook)")
lines.append("=" * 70)

for mk in sorted(months_he):
    if mk not in business_txns:
        continue
    txns = business_txns[mk]
    lines.append(f"\n{months_he[mk]}")
    fb_total = 0
    others = []
    for name, amount, cat, notes, date in sorted(txns, key=lambda x: x[1]):
        if "FACEBK" in name:
            fb_total += amount
        else:
            others.append((name, amount, notes, date))
    if fb_total:
        lines.append(f"  Meta/Facebook (סהכ חודשי):          {abs(fb_total):>9,.2f}")
    for name, amount, notes, date in others:
        note_str = f" [{notes}]" if notes else ""
        arrow = "  <<" if amount > 0 else "  >>"
        lines.append(f"{arrow}  {date}  {name:35s}  {abs(amount):>9,.2f}{note_str}")

lines.append("\n" + "=" * 70)
lines.append("הכנסות לפי חודש")
lines.append("=" * 70)

for mk in sorted(months_he):
    if mk not in income_txns:
        continue
    txns = income_txns[mk]
    total = sum(a for _, a, _, _ in txns)
    lines.append(f"\n{months_he[mk]} — סהכ: {total:,.2f}")
    for name, amount, cat, date in sorted(txns, key=lambda x: -x[1]):
        lines.append(f"  {date}  {amount:>10,.2f}  {cat:25s}  {name}")

output = "\n".join(lines)
with open(OUT, "w", encoding="utf-8") as f:
    f.write(output)

print(f"Done. Output written to: {OUT}")
print(f"Total rows processed: {len(rows)}")
