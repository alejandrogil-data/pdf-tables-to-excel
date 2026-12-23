# pdf-tables-to-excel

Turn a folder of PDFs (invoices, statements, reports, price lists) into **one clean Excel workbook**: every table on one sheet per table type, the key fields of each document on a `Fields` sheet, and a `Checks` sheet that tells you where the numbers do not add up. Built for the recurring brief "I have 200 PDF invoices and need them in Excel by Friday".

```
python extract.py --in invoices/ --out invoices.xlsx
3 file(s), 3 table(s), 15 row(s) -> invoices.xlsx
```

## What you get

![Fields sheet: one row per PDF with invoice number, dates, total, vendor and customer](docs/sheet-1.png)

![Line items from two invoices stacked on one sheet, with source file and page](docs/sheet-2.png)

<sub>Pictures rendered from the sample workbook by the repository's own workflow (`.github/workflows/render-sample.yml`), so they always match the code.</sub>

| Sheet | Content |
|---|---|
| `Fields` | One row per PDF: invoice number, date, due date, total, vendor, customer (patterns you can extend). |
| One sheet per table type | Tables with the same header from different files are stacked on the same sheet, with `Source File` and `Page` columns. Headers are normalised (`unit  price` → `Unit Price`), numbers are real numbers (`1,234.50`, `1.234,50`, `(45.00)`, `$ 1,000`, `12,5 %` all parse), so SUMIFS and pivots work immediately. |
| `Checks` | The printed total of each document compared with the sum of its amount column (`ok` / `MISMATCH`), and scanned PDFs flagged as `needs OCR`. |
| `Log` | Pages, tables, characters and fields found per file, plus any file that could not be opened (one broken file never stops the batch). |

## Install and run

```
pip install -r requirements.txt
python examples/make_samples.py          # three sample PDFs (two invoices, one statement)
python extract.py --in examples/pdfs --out examples/output.xlsx
```

Options: `--pages 1,2` reads only those pages; `--fields my_fields.json` adds your own key fields as a list of `[name, regex_with_one_group, "text"|"number"]`, for example:

```json
[["po_number", "P\\.?O\\.?\\s*(?:no\\.?|#)?\\s*[:#]?\\s*([A-Z0-9-]{4,})", "text"],
 ["vat", "VAT\\s*[:]?\\s*([\\d.,]+)", "number"]]
```

## How it works

1. `pdfplumber` opens each page and extracts the tables it can see: ruled tables first; if the page has no ruling lines, the text-alignment strategy.
2. The first row is treated as the header when it is mostly text; otherwise columns are named `Column 1..n`.
3. Each cell is cleaned and, when it is a number in any common format, converted to a number. Negatives in parentheses become negative numbers.
4. Rows are grouped by the normalised header, which is what puts the same table from many files on one sheet.
5. Key fields come from regular expressions over the page text (`DEFAULT_FIELDS` in `pdf_tables_to_excel/extractor.py`).
6. For every document with a printed total, the amount column whose sum is closest to it is compared, to the cent.

## Limits, said plainly

- **Scanned PDFs** (images of paper) have no text layer. The tool reports them as `needs OCR` instead of producing garbage; run OCR first (for example `ocrmypdf`) and feed the result back in.
- Tables without ruling lines are recovered from text alignment, which is reliable for clean layouts and worse for tables with wrapped cells. The `Checks` sheet is there to catch the misses.
- Key fields depend on labels (`Invoice number:`, `Total due:`); documents with unusual labels need one extra pattern in a JSON file, not a code change.

## Tests

```
python -m unittest discover -s tests -v     # 10 tests: number parsing, headers, fields, grouping, checks, workbook, OCR flag, CLI
```

## License

MIT.
