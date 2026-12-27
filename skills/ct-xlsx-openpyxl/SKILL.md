---
name: ct-xlsx-openpyxl
description: >-
  Make, read and change Excel workbooks (.xlsx, .xlsm) and read CSV files: reports, registries, price lists, exports,
  timesheets. Use whenever a spreadsheet is involved: a table somebody wants in Excel, a question about an attached
  file, rows to add or cells to fix in a workbook.
compatibility: Needs python3 with openpyxl 3.1.
---

# ct-xlsx-openpyxl

Every task is a short Python script of your own, run as `python3 - <<'EOF'`:

1. **Look** at the file, with the script below.
2. **Write one script for the whole task.** It saves the workbook under a new name, unless the person wants the file
   itself changed, then opens the result again and prints the cells and ranges the request was about.
3. **Compare that output with the request.** It is the check: no other tool has to open the file.

Quote only figures that a script has printed, never figures from memory or worked out in your head.

**If openpyxl is missing or older than 3.1, stop.** Start the answer with the error, say that this skill needs openpyxl
3.1, and end there. Do not look for a workaround: no installing, no other Python, library or tool, no editing of the
file's XML, and no CSV or text table in place of the workbook.

## Read a file

```python
from openpyxl import load_workbook
wb = load_workbook("sales.xlsx", rich_text=True)           # Formulas. With data_only=True, their stored results
print({k: n.attr_text for k, n in wb.defined_names.items()})
for ws in wb.worksheets:
    print("==", ws.title, ws.sheet_state, ws.dimensions, "filter", ws.auto_filter.ref, "print", ws.print_area,
          "merged", ws.merged_cells.ranges, "tables", ws.tables.items(), "charts", len(ws._charts),
          "rules", [str(c.sqref) for c in ws.conditional_formatting],
          "lists", [(str(d.sqref), d.formula1) for d in ws.data_validations.dataValidation],
          "hidden", [k for d in (ws.row_dimensions, ws.column_dimensions) for k, v in d.items() if v.hidden])
    last = ws.max_row                                      # Outside the loop: every call goes through all cells
    for row in ws.iter_rows():
        if row[0].row <= 8 or row[0].row > last - 4: print(row[0].row, *(c.value for c in row), sep=" | ")
```

- **Find the header row** in that output: a title or notes often stand above it. Note that `max_row` also counts
  empty rows that only have formatting.
- **Do the sums in the script,** and do not print whole sheets. Leave out total rows, and say in the answer if hidden
  rows or sheets change the result.
- **An amount stored as text** is left out of the file's own totals. Look for strings in the number columns, convert
  them, and name the cells in the answer:

  ```python
  def number(s):                                           # "1 234,50 ₽" is 1234.5, "7,5 %" is 0.075
      n = float(re.sub(r"[^\d,.-]", "", s.replace("−", "-")).replace(",", "."))
      return round(n / 100, 12) if "%" in s else n         # "1,234" is 1.234: look at the column first
  ```

- **With `data_only=True`,** a formula that has no stored result gives `None`: work out the value from the cells.
- **For a large file,** use `read_only=True`. It does not show hidden rows, merged cells or filters.
- **A CSV file:** open it with `encoding="utf-8-sig"`, or `cp1251` if that fails, and give `csv.reader` the delimiter
  found in the first line.
- **Files in `.xls` and `.ods` format** do not open: ask the person to save the file as `.xlsx`.

## Make a workbook

- **Values go in as real dates and numbers,** never as `31.08.2026`, `1 234,50` or `7,5 %`. A percentage is a fraction,
  `0.075`, with the format `0.0%`.
- **Digits that are not a quantity stay strings:** contract, tax and phone numbers, and anything with leading zeros.
- **Every number and date column gets a `number_format`,** the total row too. Take the date format and the total's
  label from the source or the person's language.
- **The look:** bold header with a light fill, widths that fit the longest value, `freeze_panes` under the header, a
  filter that ends above the total row, and a bold total with a line on top.
- **Print setup:** `print_title_rows = "1:1"`, `page_setup.orientation`, and one page wide:
  `sheet_properties.pageSetUpPr.fitToPage = True`, `page_setup.fitToHeight = 0`.
- **Formula results are not stored by openpyxl.** A preview shows an empty cell until the file is opened and saved in
  Excel. Write values worked out in the script, unless the person wants a file that recalculates: then write formulas,
  and print the same totals from the script.
- **Formulas** take English function names, with commas between the arguments. Newer functions need a prefix, or Excel
  shows `#NAME?`: `=_xlfn.XLOOKUP(…)`, and the same for `IFS`, `TEXTJOIN` and `MAXIFS`.

```python
chart = BarChart(); chart.title = "Sales by route"         # From openpyxl.chart, with Reference
chart.add_data(Reference(ws, min_col=4, min_row=1, max_row=end), titles_from_data=True)    # Without the total row
chart.set_categories(Reference(ws, min_col=3, min_row=2, max_row=end))
chart.x_axis.delete = chart.y_axis.delete = False          # Otherwise the axes stay hidden
ws.add_chart(chart, "F2")
ws.conditional_formatting.add(f"D2:D{end}", CellIsRule(operator="lessThan", formula=["0"],
    fill=PatternFill("solid", bgColor="FFC7CE")))          # Use bgColor in a rule, fgColor in a cell
```

## Change a workbook

- **Load it with `rich_text=True`,** or text with several styles in one cell becomes plain. For an `.xlsm`, add
  `keep_vba=True`, or its macros are lost.
- **Never save a workbook opened with `data_only=True`:** its formulas would be lost.
- **To correct a cell,** set only `value`: the cell keeps its format. Leave everything else as it is.

**The methods `insert_rows` and `delete_rows` move the cells and nothing else.** Your script has to update whatever
refers to them:

```python
AT, N = 18, 2                  # Two rows go in above row 18, the total row. N = -2 removes rows 18 and 19
def span(a, b):
    if N > 0:                  # A range that ends right above row AT takes in the new rows
        return a + N * (a >= AT), b + N * (b >= AT or a < b == AT - 1)
    return a + N if a >= AT - N else min(a, AT), b + N if b >= AT - N else min(b, AT - 1)
def move(ref):                 # "A3:G17" becomes "A3:G19"
    def one(m):
        a, b = span(int(m[2]), int(m[4] or m[2]))
        return "#REF!" if a > b else f"{m[1]}{a}" + (f":{m[3]}{b}" if m[4] else "")
    return re.sub(r"(?<![\w.$])(\$?[A-Z]{0,3}\$?)(\d+)(?::(\$?[A-Z]{0,3}\$?)(\d+))?(?![\w.(])", one, ref)
def fix(formula, home=""):     # The formula starts with "=", home is the title of its sheet
    t = Tokenizer(formula)     # From openpyxl.formula
    for token in t.items:
        sheet, bang, ref = token.value.rpartition("!")
        if token.subtype == "RANGE" and (sheet.strip("'") or home) == ws.title and "[" not in ref:
            token.value = sheet + bang + move(ref)
    return t.render()
```

Apply `move` and `fix` to everything in this list that the file has, then call `ws.insert_rows(AT, N)` or
`ws.delete_rows(AT, -N)`:

- **Formulas on every sheet,** where `c.data_type == "f"`: `c.value = fix(c.value, sheet.title)`. For an `ArrayFormula`
  object, fix its `text`.
- **Defined names and the print area:** `n.attr_text = fix("=" + n.attr_text)[1:]`, and the same for `ws.print_area`.
- **The filter and tables:** `move()` for `ws.auto_filter.ref`, `t.ref` and `t.autoFilter.ref`.
- **Drop-down lists:** `dv.sqref = MultiCellRange(move(str(dv.sqref)))`. If a list on any sheet reads its items from
  this one: `dv.formula1 = fix("=" + dv.formula1, sheet.title)[1:]`.
- **Colour rules:** keep the old list, and set `ws.conditional_formatting = ConditionalFormattingList()`. For each
  `area` of the old list and each `rule` in `area.rules`, replace every `f` in `rule.formula` with
  `fix("=" + f, ws.title)[1:]`, then call `ws.conditional_formatting.add(move(str(area.sqref)), rule)`.
- **Charts on every sheet:** in each part of `chart._charts`, every series has `tx`, `cat` and `val` with a `numRef` or
  `strRef`. Set `ref.f = fix("=" + ref.f)[1:]`. A chart below the rows moves with `anchor._from.row` and
  `anchor.to.row`.
- **Merged cells below:** `r.shift(row_shift=N)` for each `r` in `ws.merged_cells.ranges`.
- **After the insert:** move the heights and hidden rows in `ws.row_dimensions`, and correct the links:
  `c.hyperlink.ref = c.coordinate`.

A new row takes its style, height and formulas from the row above: `new._style = copy(c._style)` for the style, and
`Translator(c.value, c.coordinate).translate_formula(new.coordinate)` for a formula. After removing rows, look for
`#REF!`.

**Columns** work the same way, with letters instead of numbers. Their widths do not move either. An entry such as
`column_dimensions["B"]` may stand for a group (see its `min` and `max`): split it before you set a width inside it, or
Excel calls the file damaged.

**Saving drops what openpyxl does not know:** text boxes and shapes, sparklines, some rule settings, and slicers. Look
for them before saving, and name in the answer what is lost:

```python
z = zipfile.ZipFile(path); xml = b"".join(z.read(n) for n in z.namelist() if n.endswith(".xml"))
print(Counter(re.findall(rb"<(xdr:sp|xdr:cxnSp|x14:sparkline|x14:cfRule|x14:dataValidation|slicer|control)[ />]", xml)))
```

**Saving also drops all stored results,** including the old ones. Excel works them out when it opens the file. Leave the
formulas in, say in the answer that a preview shows them empty, and work out in the script any totals you quote.
