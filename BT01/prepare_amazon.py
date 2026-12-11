#!/usr/bin/env python3
"""prepare_amazon.py - Chuyen metadata Amazon (.json.gz) sang CSV phang.
Sinh 2 tep:
  1) amazon_metadata.csv (day du 4 cot, theo dung code muc B Buoi 05)
  2) amazon_metadata_with_nulls.csv (giu cac dong thieu price/salesRank cho BT01 & BT22)
"""
import ast
import csv
import gzip
import json
import re
import sys

src, dst_clean, dst_nulls = sys.argv[1], sys.argv[2], sys.argv[3]


def parse(line):
    try:
        return json.loads(line)
    except json.JSONDecodeError:
        return ast.literal_eval(line)


def to_number(x):
    if x is None or x == "":
        return None
    s = str(x)
    if len(s) > 40 or "<" in s:
        return None
    m = re.search(r"\d+(\.\d+)?", s.replace(",", ""))
    if not m:
        return None
    val = float(m.group())
    return val if val >= 0 else None


kept_clean = kept_nulls = total = 0
with gzip.open(src, "rt", encoding="utf-8", errors="replace") as f, \
        open(dst_clean, "w", newline="", encoding="utf-8") as gc, \
        open(dst_nulls, "w", newline="", encoding="utf-8") as gn:
    wc = csv.writer(gc)
    wn = csv.writer(gn)
    wc.writerow(["price", "salesRank", "brand", "categories"])
    wn.writerow(["price", "salesRank", "brand", "categories"])
    for line in f:
        total += 1
        try:
            d = parse(line)
        except Exception:
            continue
        price = to_number(d.get("price"))
        rank = d.get("salesRank") or d.get("rank")
        if isinstance(rank, dict):
            rank = next(iter(rank.values()), None)
        elif isinstance(rank, list):
            rank = rank[0] if rank else None
        rank = to_number(rank)
        cats = d.get("categories") or d.get("category") or []
        if cats and isinstance(cats[0], list):
            cats = cats[0]
        cat = cats[1] if len(cats) > 1 else (cats[0] if cats else None)
        if cat:
            cat = str(cat).strip()
        brand = (d.get("brand") or "").strip() or None
        if brand and cat:
            wn.writerow([
                "" if price is None else price,
                "" if rank is None else int(rank),
                brand,
                cat,
            ])
            kept_nulls += 1
            if price is not None and rank is not None:
                wc.writerow([price, int(rank), brand, cat])
                kept_clean += 1

print(f"Total JSON records: {total}")
print(f"Clean CSV (4 fields non-null): {kept_clean} -> {dst_clean}")
print(f"With-nulls CSV (kept missing price/rank): {kept_nulls} -> {dst_nulls}")
