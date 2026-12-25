---
name: ct-xlsx
description: 'Make, read and change Excel workbooks (.xlsx, .xlsm) and read CSV files: reports, registries, price lists, exports, timesheets. Use whenever a spreadsheet is involved: a table somebody wants in Excel, a question about an attached file, rows to add or cells to fix in a workbook.'
compatibility: Needs python3 (3.11 or newer) with openpyxl 3.1.
---

# ct-xlsx

`<skill>` below stands for the directory of this file. One script, `<skill>/scripts/xlsx.py`, does the
work. `--from -` takes its JSON from the pipe, so no temporary files are needed.

## Make a workbook

Print a description of the tables as JSON, from a short script that also does the arithmetic:

```bash
python3 - <<'EOF' | <skill>/scripts/xlsx.py write sales.xlsx --from -
import json
rows = [["000417", "2026-08-31", "London — Oxford", 12, 8400.5]]
print(json.dumps({"sheets": [{
    "name": "Sales",
    "title": "Sales in August 2026",
    "columns": [
        {"header": "Contract", "format": "text"},
        {"header": "Date", "format": "date"},
        {"header": "Route"},
        {"header": "Tickets", "format": "int"},
        {"header": "Amount", "format": "usd"},
    ],
    "rows": rows,
    "totals": {"Tickets": "sum", "Amount": "sum"},
}]}, default=str))
EOF
```

- **Rows** are lists in column order, or objects keyed by the header.
- **`format`** is one of `text int float money usd eur rub percent date datetime time`, or a raw
  Excel format such as `0.00`. Plain words need none. Use `text` for digits that are not a quantity,
  such as a contract, tax or phone number: it keeps leading zeros.
- **Values can stay as the source writes them:** `8 400,50 ₽`, `7,5 %` and `31.08.2026` become real
  numbers and dates. A number in a `percent` column is the fraction: `0.07` for 7 %. A value that does
  not fit its column is refused, and the message says where it is.
- **`totals`** takes `"sum"`, or a value you computed where a sum is wrong, such as an average price.
- **The look is settled:** header, widths, filter, the date format and the total's label, both in the
  language of the headers. Set none of them.
- **The output is the check.** It gives each column's type, range and total, and all rows of a table
  of up to 20. Compare them with the source, and do not open the file again.
- **Quote only figures that a command has printed,** never from memory or worked out in your head.
- **Write values, not formulas,** unless the person wants a file that recalculates. A formula has no
  result until Excel opens the file, so a preview shows an empty cell.

`write` does not replace an existing file without `--force`. For colours by value, a chart or several
tables on one sheet, read `<skill>/references/openpyxl.md`.

## Read a file

Start with `info`: it shows the sheets, the header row, the type of every column, numbers stored as
text, and the first rows.

```bash
<skill>/scripts/xlsx.py info sales.xlsx
<skill>/scripts/xlsx.py to-csv sales.xlsx --sheet Sales -o sales.csv
<skill>/scripts/xlsx.py read sales.xlsx --sheet Sales --range A3:F40
```

- **To count or add up, use `to-csv`** and a short script over the dump. It starts at the header row,
  in UTF-8, with plain numbers and ISO dates. Where it warns that some amounts are text, convert
  them, and mention it in the answer.
- **`read` is for looking** at a few rows. It shows 50 unless `--max-rows` says more, and
  `--formulas` shows formulas in place of their results.
- **A CSV file** goes through `info` too. If it is not UTF-8, name the encoding, `--encoding cp1251`
  for example, then open it in your script with that encoding and the delimiter `info` reports.

## Change a workbook

Use `append` and `patch`, not openpyxl code of your own: it moves cells, but not what refers to them.

```bash
<skill>/scripts/xlsx.py append registry.xlsx -o registry-new.xlsx --from - <<'EOF'
[{"Date": "03.09.2026", "Customer": "Example Ltd", "Fee": "7,5 %", "Amount": "2 300,75"}]
EOF
<skill>/scripts/xlsx.py patch registry-new.xlsx --from - <<'EOF'
[{"sheet": "Sales", "cell": "E7", "value": 96400}]
EOF
```

- **`append`** adds rows to the first sheet, or to `--sheet`, above the total row if there is one.
  They take the look of the row above, and its formulas for the columns you leave out. Totals,
  filters, rules, charts and formulas, those on a summary sheet too, are extended to cover them.
- **`patch`** sets cells: `value`, or `formula` in its place. The cell keeps its format.
- Without `-o` they save over the file itself. Work on a copy unless the person wants that.
- Both name anything the save has lost, such as part of a chart. Pass it on in the answer.
- **Formulas have no results** until Excel opens the file and works them out. That is as it should
  be: do not write results in. Work out the totals you quote in a script.

For anything else, such as removing rows, read `<skill>/references/openpyxl.md`.

## Limits

- `.xls` and `.ods` files are refused: ask for the file saved as `.xlsx`.
- **When the script fails,** it prints one `xlsx: …` line. Fix what it names and run it again. If you
  cannot, answer with that line, and hand over no CSV or text table in place of the workbook.
