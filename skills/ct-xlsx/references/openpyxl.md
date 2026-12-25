# openpyxl by hand

For what a spec cannot say: colours by value, groups of rows, several tables on one sheet, a chart.
Build the plain tables with `write` first, then open the file and add the rest: the header, formats,
widths and totals are then already right.

`<skill>` stands for the directory of `SKILL.md`. The script's own module is importable:

```python
import sys
sys.path.insert(0, "<skill>/scripts")
import xlsx  # NUMBER_FORMATS, HEADER_FILL, HEADER_FONT, coerce, inventory, report_losses
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

wb = load_workbook("report.xlsx")
ws = wb["Sales"]
```

## Cells and styles

```python
ws["B7"] = 24350.5
ws["B7"].number_format = xlsx.NUMBER_FORMATS["usd"]
ws["B7"].fill = PatternFill("solid", fgColor="FFC7CE")     # a style is replaced, never changed in place
ws["B7"].font = Font(bold=True, color="9C0006")
ws["B7"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.column_dimensions["B"].width = 28                       # in characters
ws.merge_cells("A10:F10")                                  # the text goes into A10
for row in ws.iter_rows(min_row=4, values_only=True): ...
```

## Colour by value

```python
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule

ws.conditional_formatting.add("E4:E200", CellIsRule(
    operator="lessThan", formula=["0"], font=Font(color="9C0006"),
    fill=PatternFill("solid", bgColor="FFC7CE")))          # bgColor in a rule, fgColor in a cell
ws.conditional_formatting.add("D4:D200", ColorScaleRule(
    start_type="min", start_color="FFFFFF", end_type="max", end_color="63BE7B"))
```

## A chart

```python
from openpyxl.chart import BarChart, Reference             # also LineChart, PieChart

chart = BarChart()
chart.title = "Sales by route"
chart.add_data(Reference(ws, min_col=5, min_row=3, max_row=20), titles_from_data=True)
chart.set_categories(Reference(ws, min_col=2, min_row=4, max_row=20))
chart.x_axis.delete = chart.y_axis.delete = False          # or the axes stay hidden
ws.add_chart(chart, "H3")
```

## Somebody else's file

```python
before = xlsx.inventory(load_workbook(path))               # keep_vba=True for an .xlsm
...
wb.save(out)                                               # overwrites without asking
xlsx.report_losses(before, out)                            # names what the re-save dropped
```

- `load_workbook(path)` gives the formulas, `data_only=True` their last stored results, or `None`
  when there are none. Never save a workbook opened with `data_only`: its formulas are gone.
- `insert_rows` and `delete_rows` move the cells and nothing else: formulas, merged cells, rules,
  drop-down lists and filters stay pointing at the old rows.
- `ws.max_row` counts empty rows that somebody only formatted.
- Dates come back as `datetime`, even those without a time.
- After writing a formula, set `wb.calculation.fullCalcOnLoad = True`.
