# OpenCommerce Toolkit

A local Python command-line tool for small and midsize online merchants. Summarize sales, validate product catalogs, and catch pricing mistakes before importing a price list. The toolkit reads local files and requires no account, credentials, or network access at runtime.

## Install

Requires Python 3.10 or later. Run this from the extracted source directory or repository:

```sh
python -m venv .venv
source .venv/bin/activate
python -m pip install .
```

On Windows PowerShell, activate with `.venv\Scripts\Activate.ps1`. Installation downloads the dependencies if they are missing.

## Try it with synthetic data

```sh
opencommerce sales examples/sales.csv
opencommerce audit examples/catalog.csv --deviation-percent 25
opencommerce convert examples/catalog.csv normalized.csv
```

All examples are fictional. The sales example returns two distinct order IDs, two net units, and 27.45 in line revenue.

## Prepare a file

Use UTF-8 CSV (a BOM is accepted) or XLSX with a header in row 1. Headers are case-insensitive. Use `--delimiter ';'` for semicolon-delimited CSV and `--sheet 'Export'` to select an Excel worksheet (the active sheet is the default). Keep order IDs and SKUs as text in Excel to preserve leading zeroes. XLSX formulas are read from their last saved cached values. Recalculate and save first if your export contains formulas.

The toolkit accepts a normalized schema. For OpenCart, Shopify, or another storefront, rename and prepare the fields below in a spreadsheet before running the relevant command. Use one currency and a consistent tax and discount basis per run. Use plain decimal numbers with a dot or comma and up to four decimal places, without currency symbols or thousands separators.

| Command | Required columns | Optional columns |
| --- | --- | --- |
| `sales` | `date, order_id, sku, quantity, unit_price` | |
| `audit` | `sku, name, price` | `cost, reference_price` |
| `convert` | Any unique, nonempty headers | |

- **Sales.** One row per order line. Use ISO dates or timestamps, negative quantities for returns, and nonnegative unit prices. Revenue sums quantity × unit price. It excludes any items absent from the source, such as shipping or order-level adjustments. Filter order statuses and incorporate discounts before importing; repeated lines are treated as separate lines. The report includes net units, distinct order IDs (including return-only rows), total line revenue, and breakdowns by month and SKU. Money values are JSON strings to preserve decimal precision.
- **Catalog audit.** Reports missing names and SKUs, repeated case-sensitive SKUs, invalid values, prices below cost, and prices that differ from a positive reference price by more than the chosen threshold. Cost can be zero. Review reported rows before publishing or importing prices.
- **Conversion.** Exports a normalized UTF-8 CSV without overwriting an existing file. Leading or trailing whitespace is trimmed. Text that resembles a spreadsheet formula is prefixed with an apostrophe to protect downstream spreadsheet users. Formatting, sheets, and formulas are outside the CSV format.

Successful commands exit with code 0. Invalid input or an I/O failure exits with code 1. To make findings fail an automated check, add `--fail-on-issues` to `audit`; findings then return code 2. Redirect report output into a JSON file if needed.

## Contributing

Run `python -m unittest discover -s tests -v` from the project directory. When reporting an issue, include the command, toolkit version, and a minimal synthetic sample. Remove customer data, merchant identifiers, and actual price lists from public issues. Contributions that improve import compatibility should include a synthetic fixture and a regression test.

Released under the [MIT License](LICENSE).
