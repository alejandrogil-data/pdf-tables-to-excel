#!/usr/bin/env python3
"""Command line: python extract.py --in invoices/ --out invoices.xlsx [--pages 1,2] [--fields fields.json]"""
import argparse
import json
import os
import sys

from pdf_tables_to_excel import DEFAULT_FIELDS, extract_folder, extract_pdf, write_workbook


def main(argv=None):
    ap = argparse.ArgumentParser(description="Extract tables and key fields from PDFs into one Excel workbook.")
    ap.add_argument("--in", dest="src", required=True, help="a PDF file or a folder of PDFs")
    ap.add_argument("--out", dest="out", required=True, help="path of the .xlsx to write")
    ap.add_argument("--pages", default="", help="pages to read, e.g. 1,2,3 (default: all)")
    ap.add_argument("--fields", default="", help="JSON file with extra [name, regex, kind] field patterns")
    args = ap.parse_args(argv)

    pages = [int(p) for p in args.pages.split(",") if p.strip()] or None
    patterns = list(DEFAULT_FIELDS)
    if args.fields:
        with open(args.fields, encoding="utf-8") as f:
            patterns = [tuple(x) for x in json.load(f)] + patterns

    if os.path.isdir(args.src):
        result = extract_folder(args.src, patterns, pages)
    else:
        result = extract_pdf(args.src, patterns, pages)
    write_workbook(result, args.out)
    files = len(result.log)
    rows = sum(len(t.rows) for t in result.tables)
    bad = [c for c in result.checks if c["status"] not in ("ok",)]
    print(f"{files} file(s), {len(result.tables)} table(s), {rows} row(s) -> {args.out}")
    for c in bad:
        print(f"  check: {c['file']}: {c['check']} {c['status']} - {c['detail']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
