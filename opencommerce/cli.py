"""Command-line tools for normalized merchant exports."""

import argparse
import csv
import json
import re
import sys
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from zipfile import BadZipFile

from defusedxml.common import DefusedXmlException
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


def load_rows(path, required=(), sheet=None, delimiter=","):
    """Read table values and retain spreadsheet row numbers."""
    if path.suffix.lower() == ".csv":
        if sheet:
            raise ValueError("--sheet applies only to XLSX files")
        with path.open(encoding="utf-8-sig", newline="") as stream:
            records = list(csv.reader(stream, delimiter=delimiter, strict=True))
    elif path.suffix.lower() == ".xlsx":
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            if sheet and sheet not in workbook.sheetnames:
                raise ValueError(f"Unknown sheet: {sheet}")
            worksheet = workbook[sheet] if sheet else workbook.active
            records = list(worksheet.values)
        finally:
            workbook.close()
    else:
        raise ValueError("Expected a .csv or .xlsx file")

    if not records:
        raise ValueError("The input file is empty")
    headers = [str(value or "").strip().lower() for value in records[0]]
    while headers and not headers[-1]:
        headers.pop()
    if not headers or "" in headers or len(headers) != len(set(headers)):
        raise ValueError("Headers must be nonempty and unique")
    missing = sorted(set(required) - set(headers))
    if missing:
        raise ValueError("Missing columns: " + ", ".join(missing))

    rows = []
    for line, record in enumerate(records[1:], start=2):
        cells = ["" if value is None else str(value).strip() for value in record]
        if not any(cells):
            continue
        if any(cells[len(headers):]):
            raise ValueError(f"Row {line} has data beyond the header")
        cells.extend([""] * (len(headers) - len(cells)))
        rows.append((line, dict(zip(headers, cells))))
    return headers, rows


def money(value):
    """Parse a plain decimal with at most four fractional digits."""
    if not re.fullmatch(r"-?\d{1,15}(?:[.,]\d{1,4})?", value):
        raise ValueError("expected a decimal with up to four fractional digits")
    return Decimal(value.replace(",", "."))


def sales(rows):
    by_month = defaultdict(Decimal)
    by_sku = defaultdict(Decimal)
    orders = set()
    units = 0
    for line, row in rows:
        try:
            day = date.fromisoformat(row["date"]) if len(row["date"]) == 10 else datetime.fromisoformat(row["date"]).date()
            if not row["order_id"] or not row["sku"]:
                raise ValueError("order_id and sku are required")
            if not re.fullmatch(r"-?\d{1,9}", row["quantity"]):
                raise ValueError("quantity must be a signed whole number")
            quantity = int(row["quantity"])
            price = money(row["unit_price"])
            if not quantity or price < 0:
                raise ValueError("quantity must be nonzero and unit_price nonnegative")
        except ValueError as exc:
            raise ValueError(f"Row {line}: {exc}") from exc
        orders.add(row["order_id"])
        units += quantity
        by_month[day.strftime("%Y-%m")] += quantity * price
        by_sku[row["sku"]] += quantity * price
    return {
        "order_count": len(orders),
        "net_units": units,
        "line_revenue": sum(by_month.values(), Decimal(0)),
        "by_month": dict(sorted(by_month.items())),
        "by_sku": dict(sorted(by_sku.items())),
    }


def audit(rows, threshold):
    seen = {}
    issues = []
    for line, row in rows:
        sku = row["sku"]
        codes = []
        if not sku:
            codes.append("missing_sku")
        elif sku in seen:
            codes.append("duplicate_sku")
        else:
            seen[sku] = line
        if not row["name"]:
            codes.append("missing_name")

        prices = {}
        for field in ("price", "cost", "reference_price"):
            value = row.get(field, "")
            if field != "price" and not value:
                continue
            try:
                parsed = money(value)
                if parsed < 0 or (field != "cost" and parsed == 0):
                    raise ValueError("invalid price")
                prices[field] = parsed
            except ValueError:
                codes.append(f"invalid_{field}")

        price = prices.get("price")
        if price is not None:
            cost = prices.get("cost")
            reference = prices.get("reference_price")
            if cost is not None and price < cost:
                codes.append("below_cost")
            if reference is not None and abs(price - reference) * 100 > reference * threshold:
                codes.append("reference_deviation")
        issues.extend({"row": line, "sku": sku, "code": code} for code in codes)
    return issues


def spreadsheet_safe(value):
    if value.lstrip().startswith(("=", "+", "-", "@")) and not re.fullmatch(
        r"-\d+(?:[.,]\d+)?", value
    ):
        return "'" + value
    return value


def main(argv=None):
    parser = argparse.ArgumentParser(prog="opencommerce", description=__doc__)
    parser.add_argument("--version", action="version", version="%(prog)s 1.0.0")
    commands = parser.add_subparsers(dest="command", required=True)
    for name in ("sales", "audit", "convert"):
        command = commands.add_parser(name)
        command.add_argument("input", type=Path)
        command.add_argument("--sheet")
        command.add_argument("--delimiter", choices=(",", ";", "\t"), default=",")
        if name == "convert":
            command.add_argument("output", type=Path)
        if name == "audit":
            command.add_argument("--deviation-percent", default="25")
            command.add_argument("--fail-on-issues", action="store_true")

    args = parser.parse_args(argv)
    schemas = {
        "sales": ("date", "order_id", "sku", "quantity", "unit_price"),
        "audit": ("sku", "name", "price"),
        "convert": (),
    }
    try:
        headers, rows = load_rows(args.input, schemas[args.command], args.sheet, args.delimiter)
        if args.command == "convert":
            if args.output.suffix.lower() != ".csv":
                raise ValueError("Conversion output must use the .csv extension")
            with args.output.open("x", encoding="utf-8", newline="") as stream:
                writer = csv.writer(stream)
                writer.writerow(map(spreadsheet_safe, headers))
                for _, row in rows:
                    writer.writerow(map(spreadsheet_safe, row.values()))
            return 0
        if args.command == "sales":
            report = sales(rows)
        else:
            threshold = money(args.deviation_percent)
            if threshold < 0:
                raise ValueError("Deviation percent must be nonnegative")
            issues = audit(rows, threshold)
            report = {"rows_checked": len(rows), "issue_count": len(issues), "issues": issues}
        print(json.dumps(report, indent=2, ensure_ascii=False, default=str))
        return 2 if args.command == "audit" and args.fail_on_issues and issues else 0
    except (OSError, ValueError, csv.Error, BadZipFile, InvalidFileException, DefusedXmlException) as exc:
        print(f"opencommerce: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
