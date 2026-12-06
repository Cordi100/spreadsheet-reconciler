# Spreadsheet Reconciler

A small Python portfolio project for operations teams that receive overlapping CSV and Excel exports. It converts multiple source files into one auditable workbook rather than silently dropping duplicates or failing on a bad date.

| Workbook tab | What it contains |
|---|---|
| Summary | Input file, record, duplicate and issue counts |
| Source | Each nonblank input record with its source filename and row number |
| Normalized | The same records with consistent column names, typed dates, and numeric amounts where valid |
| Duplicates | Every occurrence of a repeated nonblank key so an operator can decide what to keep |
| Issues | Original records with invalid dates, invalid amounts, or a missing key |

## Run locally

Requires Python 3.10+.

```sh
python -m pip install -r requirements.txt
python reconcile.py examples/warehouse_a.csv examples/warehouse_b.csv --out report.xlsx
python -m unittest discover -s tests -v
```

Expected demo: **6 records**, **2 duplicate records**, **3 records needing review**. All example data are synthetic. This is a portfolio demonstration, not client work.

Optional arguments: `--key order_id,date` for a composite duplicate key; `--date-format %d/%m/%Y` for a known day-first export. Text dates default to ISO format. Supported header aliases include Order ID/Order Number, Order Date/Transaction Date and Total/Total Amount. The script reads the first sheet of each XLSX, and does not copy formulas or formatting. Process only workbooks you are allowed to use. It won't replace an existing output file.

## Dependencies

- [openpyxl](https://openpyxl.readthedocs.io/) reads and writes modern Excel workbooks (`.xlsx`).
- [csvkit](https://github.com/wireservice/csvkit) is optional and used only to import legacy Excel workbooks (`.xls`). Install it with `python -m pip install -r requirements-legacy.txt`, then pass the XLS file alongside your other exports. The project calls csvkit's `in2csv` command as a separate dependency.

The reconciliation logic is implemented in [`reconcile.py`](reconcile.py): it normalizes fields across files, tracks each record's source, and generates separate review tabs for duplicates and invalid values.
