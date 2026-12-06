"""Reconcile spreadsheet exports without dropping source records."""
from __future__ import annotations

import argparse
import csv
import re
import shutil
import subprocess
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ALIASES = {
    "orderid": "order_id", "order_id": "order_id", "order_number": "order_id",
    "order_date": "date", "transaction_date": "date", "total": "amount",
    "total_amount": "amount",
}
META = ("source_file", "source_row")
DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%d/%m/%Y")


def header(value):
    name = re.sub(r"\W+", "_", str(value or "").strip().lower()).strip("_")
    return ALIASES.get(name, name)


def source_rows(path):
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as fh:
            yield from csv.reader(fh)
    elif path.suffix.lower() == ".xlsx":
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            yield from wb.worksheets[0].iter_rows(values_only=True)
        finally:
            wb.close()
    elif path.suffix.lower() == ".xls":
        executable = shutil.which("in2csv")
        if executable is None:
            raise ValueError(f"{path.name}: legacy XLS requires csvkit (pip install -r requirements-legacy.txt)")
        converted = subprocess.run(
            [executable, "-f", "xls", str(path.resolve())],
            capture_output=True, check=False, timeout=60,
        )
        if converted.returncode:
            raise ValueError(f"{path.name}: csvkit could not read this legacy workbook")
        yield from csv.reader(converted.stdout.decode("utf-8-sig").splitlines(keepends=True))
    else:
        raise ValueError(f"{path.name}: expected .csv, .xlsx or .xls")


def read_records(path, required):
    rows = source_rows(path)
    try:
        raw = next(rows, None)
        if not raw:
            raise ValueError(f"{path.name}: missing header")
        fields = [header(x) for x in raw]
        if not all(fields) or len(set(fields)) != len(fields):
            raise ValueError(f"{path.name}: blank or duplicate normalized column names")
        if set(fields) & {*META, "issues"}:
            raise ValueError(f"{path.name}: a column name is reserved")
        absent = [key for key in required if key not in fields]
        if absent:
            raise ValueError(f"{path.name}: missing columns: {', '.join(absent)}")
        records = []
        for n, row in enumerate(rows, start=2):
            if all(x is None or x == "" for x in row):
                continue
            if len(row) > len(fields):
                raise ValueError(f"{path.name}, record {n}: more values than columns")
            padded = list(row) + [None] * (len(fields) - len(row))
            records.append((path.name, n, dict(zip(fields, padded))))
        return fields, records
    finally:
        rows.close()


def append_safe(ws, values):
    ws.append(values)
    # An input cell beginning with "=" remains text, not a formula.
    for cell in ws[ws.max_row]:
        if cell.data_type == "f":
            cell.data_type = "s"


def report(inputs, output, keys, parse_date_format="%Y-%m-%d"):
    if output.suffix.lower() != ".xlsx":
        raise ValueError("output must end in .xlsx")
    if output.exists():
        raise ValueError("output already exists; choose a new name")
    if len({p.name.casefold() for p in inputs}) != len(inputs):
        raise ValueError("input filenames must be distinct")
    fields, records = [], []
    for path in inputs:
        new_fields, batch = read_records(path, keys)
        fields.extend(f for f in new_fields if f not in fields)
        records.extend(batch)

    def key_for(data):
        vals = tuple(str(data.get(k) if data.get(k) is not None else "").strip() for k in keys)
        return vals if all(vals) else None

    counts = Counter(k for _, _, data in records if (k := key_for(data)) is not None)
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    original = wb.create_sheet("Source")
    clean = wb.create_sheet("Normalized")
    repeats = wb.create_sheet("Duplicates")
    errors = wb.create_sheet("Issues")
    for ws in (original, clean, repeats, errors):
        append_safe(ws, [*META, *fields, *(["issues"] if ws is errors else [])])

    nd = ni = 0
    for filename, n, data in records:
        prefix = [filename, n]
        raw = [data.get(f) for f in fields]
        append_safe(original, prefix + raw)
        out = dict(data)
        problems = []
        for k in keys:
            out[k] = str(out.get(k) if out.get(k) is not None else "").strip()
        if key_for(data) is None:
            problems.append("missing duplicate key")
        v = data.get("date")
        if v is not None and v != "":
            try:
                parsed = v if isinstance(v, date) else datetime.strptime(str(v).strip(), parse_date_format)
                out["date"] = parsed.date() if isinstance(parsed, datetime) else parsed
            except ValueError:
                problems.append("invalid date")
        v = data.get("amount")
        if v is not None and v != "":
            try:
                amount = Decimal(str(v).strip())
                if not amount.is_finite() or abs(amount) > Decimal("9999999999999"):
                    raise InvalidOperation
                out["amount"] = amount
            except InvalidOperation:
                problems.append("invalid amount")
        append_safe(clean, prefix + [out.get(f) for f in fields])
        k = key_for(data)
        if k is not None and counts[k] > 1:
            nd += 1
            append_safe(repeats, prefix + raw)
        if problems:
            ni += 1
            append_safe(errors, prefix + raw + ["; ".join(problems)])

    for row in [("Metric", "Count"), ("Source files", len(inputs)),
                ("Source records", len(records)), ("Duplicate records", nd),
                ("Records with issues", ni)]:
        append_safe(summary, list(row))
    for ws in wb:
        ws.freeze_panes = "A2"
        if ws is not summary:
            ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor="203B53")
            cell.font = Font(bold=True, color="FFFFFF")
            ws.column_dimensions[get_column_letter(cell.column)].width = min(32, max(16, len(str(cell.value)) + 4))
    if "date" in fields:
        for row in clean.iter_rows(min_row=2, min_col=fields.index("date")+3, max_col=fields.index("date")+3):
            if isinstance(row[0].value, date):
                row[0].number_format = "yyyy-mm-dd"
    wb.save(output)


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("inputs", nargs="+", type=Path, help="UTF-8 CSV, first-sheet XLSX or legacy XLS exports")
    p.add_argument("--out", required=True, type=Path, help="new .xlsx output file")
    p.add_argument("--key", default="order_id", help="comma-separated duplicate key columns")
    p.add_argument("--date-format", choices=DATE_FORMATS, default="%Y-%m-%d",
                   help="explicit format for text dates; workbook dates remain typed")
    args = p.parse_args(argv)
    keys = [header(x) for x in args.key.split(",")]
    if not all(keys) or len(set(keys)) != len(keys):
        p.error("duplicate key columns must be non-empty and distinct")
    try:
        report(args.inputs, args.out, keys, args.date_format)
    except (ValueError, OSError, UnicodeError, csv.Error, subprocess.TimeoutExpired) as exc:
        p.exit(2, f"Error: {exc}\n")
    print(f"Wrote {args.out}")


if __name__ == "__main__":
    main()
