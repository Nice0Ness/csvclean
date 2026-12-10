#!/usr/bin/env python3
"""csvclean - tidy a messy CSV and export a clean XLSX.

Handles the everyday problems real business CSVs have:
- mixed encodings (UTF-8 with BOM, cp1252 fallback) and stray null bytes
- delimiter autodetection (, ; | tab) with per-file fallback
- CRLF/CR line endings inside quoted fields
- thousands separators and currency marks around numbers ("1,234.50", "$1,234", "(1,234)" = minus)
- percent columns ("12%" -> 0.12 with a percent cell format)
- leading/trailing spaces, non-breaking spaces, invisible zero-width chars
- fully empty rows and duplicate header rows repeated inside the file
- duplicate column names made unique (Name, Name -> Name, Name_2)
- dates detected and written as real dates when unambiguous

Usage:
  python3 csvclean.py input.csv [-o outdir] [--sep ','] [--sheet NAME]
Output:
  <outdir>/<name>.xlsx  cleaned workbook
  <outdir>/<name>.json  cleaning report
"""
import argparse
import csv
import datetime as dt
import io
import json
import os
import re
import sys

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl is required: pip install openpyxl", file=sys.stderr)
    sys.exit(2)

MAX_COLS = 200
INVISIBLE = {
    " ": " ",  # nbsp
    "​": "",
    "﻿": "",
    "­": "",
    " ": " ",
    " ": " ",
}


def read_text(path):
    """Read a csv file as text, tolerating encodings and null bytes."""
    with open(path, "rb") as f:
        raw = f.read()
    raw = raw.replace(b"\x00", b"")
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")


def clean_cell(s):
    if s is None:
        return ""
    for bad, good in INVISIBLE.items():
        s = s.replace(bad, good)
    return s.strip()


def detect_delimiter(text):
    """Pick the delimiter that yields the most consistent column count."""
    sample = text[:200000]
    best, best_score = ",", -1
    for d in [",", ";", "\t", "|"]:
        counts = []
        try:
            for row in csv.reader(sample.splitlines(), delimiter=d):
                counts.append(len(row))
        except csv.Error:
            continue
        if not counts:
            continue
        common = max(set(counts), key=counts.count)
        score = counts.count(common) * common
        if common >= 2 and score > best_score:
            best, best_score = d, score
    return best


def parse_rows(text, delim, keep_blank=False):
    """Parse csv text. Split on '\n' (keeps terminators) so quoted
    multi-line fields are reassembled by the csv module itself."""
    rows = []
    body = text[:-1] if text.endswith("\n") else text
    rdr = csv.reader(io.StringIO(body, newline=""), delimiter=delim)
    for r in rdr:
        if keep_blank:
            rows.append([clean_cell(c) for c in r] if r else [])
        elif r and not all(c == "" for c in r):
            rows.append([clean_cell(c) for c in r])
    return rows


def drop_empty_and_dup_headers(rows):
    """Remove fully empty rows and rows identical to the header."""
    if not rows:
        return rows
    header = rows[0]
    kept = [header]
    for r in rows[1:]:
        if all(c == "" for c in r):
            continue
        if r[: len(header)] == header[: len(r)] and len(r) == len(header):
            continue  # repeated header line
        kept.append(r)
    return kept


def uniq_headers(header):
    seen = {}
    out = []
    for h in header:
        h = h or "Column"
        n = seen.get(h, 0)
        seen[h] = n + 1
        out.append(f"{h}_{n}" if n else h)
    return out


NUM_RE = re.compile(
    r"^[$€£¥₹]?\s*(-?)\s*\(?\s*"
    r"(\d{1,3}(?:[.,\s]\d{3})*|\d+)"
    r"(?:[.,](\d+))?\s*\)?\s*(%?)\s*$"
)


def parse_number(s):
    """Return (value, kind) or (None, None). kind in {'num','pct'}."""
    if not s or not re.search(r"\d", s):
        return None, None
    m = NUM_RE.match(s)
    if not m:
        return None, None
    neg, int_part, frac, pct = m.groups()
    int_part = re.sub(r"[.,\s]", "", int_part) or "0"
    frac = frac or ""
    if frac and len(frac) > 6:
        return None, None  # not a number, probably a code
    # 1,234.5 vs 1.234,5 style decided by which separator appears once
    body = s.strip().lstrip("$€£¥₹ ").replace(" ", "")
    if body.count(",") == 1 and body.count(".") == 1:
        if body.rfind(",") > body.rfind("."):  # European order 1.234,5
            int_part = re.sub(r"[.]", "", int_part)
    value = float(f"{int_part}.{frac}" if frac else int_part)
    if neg == "-" or "(" in s and ")" in s:
        value = -value
    if pct:
        return value / 100.0, "pct"
    return value, "num"


DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y", "%b %d, %Y")


def parse_date(s):
    if not s or not re.search(r"\d", s) or len(s) > 24:
        return None
    s = s.strip()
    for f in DATE_FORMATS:
        try:
            return dt.datetime.strptime(s, f).date()
        except ValueError:
            continue
    return None


def looks_like_date_column(vals, header=""):
    name_hit = re.search(r"\b(date|day|when)\b", header, re.I)
    hits = sum(1 for v in vals if v and parse_date(v) is not None)
    if name_hit and hits >= max(1, len(vals) // 4):
        return True
    return hits >= max(2, int(len(vals) * 0.6)) if vals else False


def column_kind(vals, header=""):
    nonempty = [v for v in vals if v]
    if not nonempty:
        return "text"
    if looks_like_date_column(nonempty, header):
        return "date"
    nums = pcts = 0
    for v in nonempty:
        _, kind = parse_number(v)
        if kind == "num":
            nums += 1
        elif kind == "pct":
            pcts += 1
        elif parse_date(v):
            pass
    if nums + pcts >= len(nonempty) * 0.85 and nums + pcts >= 1:
        return "pct" if pcts > nums else "num"
    return "text"


def convert_value(v, kind):
    if v == "":
        return None
    if kind == "num":
        val, _ = parse_number(v)
        return val if val is not None else v
    if kind == "pct":
        val, _ = parse_number(v)
        return val if val is not None else v
    if kind == "date":
        d = parse_date(v)
        return d if d else v
    return v


def write_xlsx(rows, out_path, sheet="Data"):
    if not rows:
        raise ValueError("no rows to write")
    header = uniq_headers(rows[0])[:MAX_COLS]
    data = [r[:MAX_COLS] + [""] * (MAX_COLS - len(r)) for r in rows[1:]]
    data = [r[: len(header)] for r in data]
    cols = list(zip(*([c for c in col] for col in zip(*data)))) if data else [[] for _ in header]
    col_vals = []
    for i, name in enumerate(header):
        vals = [row[i] if i < len(row) else "" for row in data]
        col_vals.append((name, vals))
    kinds = [column_kind(vals, name) for name, vals in col_vals]

    wb = Workbook()
    ws = wb.active
    ws.title = sheet[:28] or "Data"
    bold = Font(bold=True, color="FFFFFF")
    fill = PatternFill("solid", fgColor="2F5496")
    thin = Side(style="thin", color="BFBFBF")
    grid = Border(left=thin, right=thin, top=thin, bottom=thin)

    for j, name in enumerate(header, 1):
        c = ws.cell(row=1, column=j, value=name)
        c.font = bold
        c.fill = fill
        c.border = grid
        c.alignment = Alignment(vertical="center")
    for i, row in enumerate(data, 2):
        for j, kind in enumerate(kinds):
            v = row[j] if j < len(row) else ""
            c = ws.cell(row=i, column=j + 1, value=convert_value(v, kind))
            c.border = grid
            if kind == "pct" and isinstance(c.value, (int, float)):
                c.number_format = "0.00%"
            elif kind == "date" and isinstance(c.value, dt.date):
                c.number_format = "yyyy-mm-dd"
    widths = []
    for j in range(len(header)):
        vals = [str(row[j]) if j < len(row) else "" for row in data[:200]]
        w = max([len(str(header[j]))] + [len(v) for v in vals] + [6])
        widths.append(min(w + 2, 40))
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(header))}{len(data) + 1}"
    wb.save(out_path)
    return {
        "sheet": ws.title,
        "header": header,
        "row_count": len(data),
        "column_kinds": {name: k for name, k in zip(header, kinds)},
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input")
    ap.add_argument("-o", "--outdir", default=".")
    ap.add_argument("--sep", default=None, help="force delimiter")
    ap.add_argument("--sheet", default="Data")
    args = ap.parse_args()

    if not os.path.isfile(args.input):
        print(f"input not found: {args.input}", file=sys.stderr)
        return 2
    os.makedirs(args.outdir, exist_ok=True)
    text = read_text(args.input)
    delim = args.sep or detect_delimiter(text)
    all_rows = parse_rows(text, delim, keep_blank=True)
    dropped_empty = sum(1 for r in all_rows[1:] if not r or all(c == "" for c in r))
    rows = [r for r in all_rows if r and not all(c == "" for c in r)]
    dup_headers = sum(
        1
        for r in rows[1:]
        if len(r) == len(rows[0]) and r == rows[0]
    )
    rows = drop_empty_and_dup_headers(rows)
    base = os.path.splitext(os.path.basename(args.input))[0]
    xlsx = os.path.join(args.outdir, f"{base}.xlsx")
    info = write_xlsx(rows, xlsx, args.sheet)
    report = {
        "input": os.path.basename(args.input),
        "delimiter_detected": delim,
        "rows_in": len(rows) + dropped_empty + dup_headers,
        "rows_out": info["row_count"],
        "columns_out": len(info["header"]),
        "empty_rows_dropped": dropped_empty,
        "duplicate_header_rows_dropped": dup_headers,
        "column_types": info["column_kinds"],
        "output": xlsx,
        "delimiter_used": delim,
    }
    rp = os.path.join(args.outdir, f"{base}.json")
    with open(rp, "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2, ensure_ascii=False)
    print(f"OK {xlsx} rows={info['row_count']} cols={len(info['header'])}")
    print(f"report {rp}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
