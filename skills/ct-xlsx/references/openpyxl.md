# openpyxl direct

Read this only when `xlsx write` cannot express the workbook — several tables on
one sheet, conditional colouring, a chart, a template to fill in. For an
ordinary report the spec file is the better tool and this is a longer way round.

## Running

The skill's virtual environment is the only Python guaranteed to have openpyxl
in it. Do not substitute the system Python or install openpyxl elsewhere — if
the virtual environment is missing, run `scripts/setup.sh`, and if that fails,
report it and stop rather than working around it:

```bash
.venv/bin/python script.py
```

`scripts/xlsx.py` is importable from that virtual environment and already has
the number formats, the value coercion and the loss reporting:

```python
import sys
sys.path.insert(0, "scripts")   # relative to the skill directory
import xlsx  # xlsx.NUMBER_FORMATS, xlsx.coerce, xlsx.inventory, xlsx.report_losses
```

## Opening

```python
from openpyxl import Workbook, load_workbook

wb = load_workbook(path)                    # formulas as text
wb = load_workbook(path, data_only=True)    # whatever Excel last cached, else None
wb = load_workbook(path, read_only=True)    # streaming; no merged_cells, no styles
wb = load_workbook(path, keep_vba=True)     # .xlsm — without this the macros go
```

`data_only=True` and the default are two different views of the same file and
you cannot have both from one handle. A cell holding `=SUM(A1:A9)` is the
formula text in one and the last cached result — often `None` — in the other.

## Cells

```python
ws = wb["Sales"]                    # by name; wb.active is the first sheet
ws = wb.create_sheet("Summary")
ws["B7"] = 24350.5
ws.cell(row=7, column=2, value=24350.5)
ws["B7"].number_format = '#,##0.00" $"'
for row in ws.iter_rows(min_row=4, max_row=200, values_only=True):
    ...
```

Coordinates: `openpyxl.utils.get_column_letter(5)` → `E`,
`range_boundaries("B3:F40")` → `(2, 3, 6, 40)`.

## Styling

```python
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

c = ws["A3"]
c.font = Font(bold=True, size=12, color="FFFFFF")
c.fill = PatternFill("solid", fgColor="1F3864")
c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
c.border = Border(bottom=Side(style="thin", color="BFBFBF"))

ws.column_dimensions["B"].width = 28        # characters, not pixels
ws.row_dimensions[3].height = 28
ws.freeze_panes = "A4"                      # everything above and left stays put
ws.auto_filter.ref = "A3:F200"
ws.merge_cells("A1:F1")                     # write A1 *before* merging
```

Styles are immutable — assign a new `Font(...)`, never mutate `c.font.bold`.

Number formats worth knowing, all in `xlsx.NUMBER_FORMATS`: `YYYY-MM-DD`,
`#,##0`, `#,##0.00" $"`, `0.0%`, `@` (force text, for tax and registration
numbers and anything else with leading zeros or more than 15 digits).

## Conditional formatting

```python
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule

ws.conditional_formatting.add(
    "E4:E200",
    CellIsRule(operator="lessThan", formula=["0"],
               font=Font(color="9C0006"), fill=PatternFill("solid", fgColor="FFC7CE")),
)
ws.conditional_formatting.add(
    "D4:D200",
    ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="63BE7B"),
)
```

## A chart

```python
from openpyxl.chart import BarChart, LineChart, PieChart, Reference

chart = BarChart()
chart.title = "Sales by route"
chart.add_data(Reference(ws, min_col=5, min_row=3, max_row=200), titles_from_data=True)
chart.set_categories(Reference(ws, min_col=2, min_row=4, max_row=200))
ws.add_chart(chart, "H3")
```

A chart openpyxl wrote, openpyxl can read back. A chart Excel wrote is a much
larger piece of XML and openpyxl keeps only the part it models — which is why
`patch` measures the saved file instead of promising anything.

## Saving

```python
wb.save(out)                       # silently overwrites; check first if it matters
wb.calculation.fullCalcOnLoad = True   # only if you wrote formulas
```

Then say what it cost:

```python
sys.path.insert(0, "scripts")   # relative to the skill directory
import xlsx
before = xlsx.inventory(load_workbook(path))
...
wb.save(out)
xlsx.report_losses(before, out)    # warns on stderr about anything dropped
```

## Traps

- **Formulas have no value.** `ws["E7"] = "=SUM(E4:E6)"` then reading `E7` back
  with `data_only=True` gives `None`, not the sum. Compute in Python and write
  the number unless the file is a template.
- **`insert_rows` / `delete_rows` move cells and nothing else.** Formula
  references and merged ranges keep pointing where they used to. On a sheet with
  either, rewrite rather than insert.
- **`ws.max_row` counts formatted-but-empty rows.** A sheet someone styled to
  row 5000 reports 5000. Trust the header and the data, not the dimension.
- **Dates come back as `datetime`**, always, even for a date-only cell — Excel
  has no date-only type.
- **Long digit strings are not numbers.** Tax, registration and value-added
  tax numbers, phone numbers and account numbers go in as `str` with format
  `@`, or Excel eats the leading zero and rounds past 15 digits.
- **A sheet name is capped at 31 characters** and cannot contain `\ / ? * [ ] :`.
  openpyxl only *warns* about a longer one and writes it anyway — Excel may then
  refuse the file. It raises on an invalid character. Cut the name yourself.
