---
name: ct-xlsx
description: >
  Read, create and update Excel workbooks (.xlsx, .xlsm) and CSV locally — sales reports, invoices,
  timesheets, price lists. Use whenever a spreadsheet is involved: inspecting an attachment,
  building a real .xlsx not a markdown table, appending rows or fixing cells.
compatibility: >
  Requires Bash and Python 3.11+ with the venv module. The first run of scripts/setup.sh needs
  network access to install the pinned openpyxl.
---

# ct-xlsx

One command does all of it:

```bash
scripts/xlsx <subcommand> ...
```

Every path here is relative to the skill's own directory; prefix it with wherever your agent keeps
skills.

| Command                          | What it does                                                |
|----------------------------------|-------------------------------------------------------------|
| `info <file>`                    | what is in it — sheets, header row, column types, a preview |
| `read <file>`                    | a bounded range as markdown, csv, tsv or json               |
| `to-csv <file>`                  | a whole sheet onto disk, for `grep` and `awk`               |
| `write <out> --from spec.json`   | a new workbook from a description of the table              |
| `patch <file> --from edits.json` | set individual cells in an existing one                     |
| `append <file> --from rows.json` | add rows to the end of a sheet, or `--at` a row             |

## Before anything else: the dependencies

The script runs under the skill's own virtual environment. If it is missing, `scripts/xlsx` says so
and exits 1 — run `scripts/setup.sh` once.

If *that* fails — no `python3`, no `venv` module, no network for PyPI — **say what is missing and
stop.** Do not install openpyxl elsewhere, do not reach for pandas or LibreOffice, and do not offer
a markdown grid or a `.csv` in place of the workbook. A missing dependency is a host problem with a
one-line fix that only the person reading your reply can apply; a wrong deliverable is worse than a
blocked one, because nobody finds out for days.

The same holds for anything else this skill cannot do — see *What it cannot do*.

## Reading

**`info` first, always.** It is cheap and it tells you the things that are wrong to guess: which
sheet holds the data, which row is the header, what each column actually contains, and whether there
are merged bands, formulas or a title row above the table.

```bash
scripts/xlsx info sales.xlsx
scripts/xlsx info sales.xlsx --sheet Sales        # one sheet, on a fat workbook
scripts/xlsx read sales.xlsx --sheet Sales --range A3:F40
scripts/xlsx read sales.xlsx --range B3:D200 --format json
```

On a workbook with many sheets or many columns, `info` describes all of them and that adds up — pass
`--sheet` once you know which one you want, and `--preview N` / `--max-cols` / `--cell-width` if the
preview is still unwieldy. The column types come off the first 200 rows, and `info` says so when the
sheet is longer than that — a column that turns to text at row 250 is invisible from up here.

**Never pull a whole sheet into the conversation.** A registry with a few thousand rows is not a
thing to look at; it is a thing to reduce. `read` is bounded three ways — `--max-rows 50`,
`--max-cols 30` and `--max-bytes 60000` of rendered output — and it warns on stderr whenever a bound
actually bit, naming what you did not see. Take those warnings seriously: a total computed over the
visible third of a sheet looks exactly like a correct one. Raise a bound when you have a reason; for
anything genuinely big, dump it and work on disk:

```bash
scripts/xlsx to-csv sales.xlsx --sheet Sales -o /tmp/sales.csv
awk -F, 'NR>3 {s += $5} END {print s}' /tmp/sales.csv
```

Use `--format json` when you are going to compute with the numbers: it keeps them as numbers.
`--format md` is for looking at. `--formulas` shows the formula text where `read` would otherwise
show what it computed to.

`to-csv` says on stderr if the sheet holds formulas that nothing ever cached a result for: those
land in the dump as `=SUM(B2:B4)` and `awk` reads them as 0. It also refuses to overwrite an
existing file — `--force` if you mean it, `-o` for somewhere else.

Two things that constantly turn up in other people's exports:

- **Their CSV is semicolon-separated, in a legacy encoding, with a comma for the decimal point.**
  `info` sniffs the delimiter and reports what it found — pass the same `--delimiter` to `read` if
  the guess was wrong or you would rather not guess. Encoding is not sniffed beyond utf-8: a
  single-byte encoding decodes almost any byte sequence without raising, so guessing one would turn
  a koi8-r or utf-16 file into mojibake and call it a success. A file that is not utf-8 fails with a
  message naming `--encoding` — pass it to `info` and `read` (`--encoding cp1251`, `cp1252`,
  `latin-1`) and the encoding you name is believed without a second guess.
- **A merged band across the top is a title, not the header.** `info` reports merged ranges and
  guesses the real header row. It can also report `header (guess) : none`, which means no row looked
  like one and the column types below it cover the title rows too — check the preview yourself
  before treating row 1 as headers.

## Creating

Describe the table in JSON, let the script build it. This is the path to take for anything that
looks like a report:

```json
{
  "sheets": [{
    "name": "Sales",
    "title": "Sales report — August 2026",
    "columns": [
      {"header": "Date",       "key": "date",   "format": "date", "width": 12},
      {"header": "Route",      "key": "route",  "width": 28},
      {"header": "Tickets",    "key": "qty",    "format": "int"},
      {"header": "Amount",     "key": "amount", "format": "usd"},
      {"header": "Commission", "key": "fee",    "format": "percent"}
    ],
    "rows": [
      {"date": "2026-08-01", "route": "London — Oxford", "qty": 12, "amount": 8400, "fee": 0.07}
    ],
    "totals": {"qty": "sum", "amount": "sum"}
  }]
}
```

```bash
scripts/xlsx write report.xlsx --from spec.json
```

- `format` is one of `text int float money usd eur rub percent date datetime time`, or a raw Excel
  format string. Dates are ISO in the JSON and come out as `2026-08-31` in the file; pass a raw
  format string such as `"DD.MM.YYYY"` for a different one. A raw string is read as a type
  declaration too, so the cell still holds a real date rather than text that looks like one.
- **`percent` takes the fraction, not the number of percent.** Excel stores 0.07 and the format
  supplies the sign; writing 7 there means 700%. The string `"7%"` is accepted and converted. Values
  above 1 draw a warning rather than a refusal, because 150% growth is a real thing to report.
- **`text` means text.** A number under a `text` column is stored as a string, which is the point:
  an account, tax or phone number left as a number is rounded past its fifteenth digit on display.
- `rows` may be objects keyed by `key`, or plain arrays in column order.
- Two sheets cannot share a name — Excel forbids it, and it is refused rather than renamed.
- `write` refuses to overwrite an existing workbook; pass `--force` when replacing one is the point.
- A styled header, frozen panes and an autofilter are on by default; `title`, `totals`,
  `totals_label`, `width`, `freeze_header` and `autofilter` are optional. The totals row is labelled
  `Total` unless `totals_label` says otherwise. `totals` only sums, and only against a key that
  exists — a typo is refused rather than quietly producing a totals row with nothing under it.
- The numbers are yours to get right. Anything beyond a sum, compute it and pass the result.

For a layout the spec cannot express — several tables on a sheet, conditional colouring, a chart —
write openpyxl directly against the same virtual environment and read `references/openpyxl.md`
first.

## Updating

```bash
scripts/xlsx patch registry.xlsx --from edits.json
scripts/xlsx append registry.xlsx --sheet Sales --header-row 3 --from rows.json
```

`edits.json` is a list of `{"sheet": …, "cell": "E7", "value": …, "format": "usd"}`; `"formula"` in
place of `"value"` writes a formula. `rows.json` is a list of arrays, or of objects keyed by the
header (then pass `--header-row`).

**Run `info` before you save over somebody's file.** openpyxl rebuilds a workbook out of the parts
it understood, and a file made in Excel carries parts it did not. `patch` and `append` reload the
saved file and report anything that actually went missing — but a report after the fact is no use if
you have already overwritten the only copy. If `info` shows charts, images, pivot tables or VBA, say
what is at risk and get a go-ahead, or write to a new file with `-o`. `-o` will not clobber a file
that is already there — `--force` if that is what you want.

Four more that bite:

- `append` with no `--at` adds rows **after the last one holding data**, which on a table with a
  totals row means below the total. It warns; take the warning. Rows below the data that are only
  styled are ignored, and it says when it ignored some.
- `--at` is refused outright when the insertion would shift a formula or a merged band below it,
  because openpyxl moves the cells and leaves the references and the merges where they were.
- A totals row written by this skill holds a **number**, not a formula, so it does not follow rows
  you add later. Recompute it and `patch` it.
- **Values are coerced to match the column they land in.** `append` reads the intent off the number
  formats of the row it copies from, so `"2026-08-03"` becomes a real date and `"1 500,25"` becomes
  1500.25. A value that cannot be what its column holds — `"about 5000"` under a currency column —
  is refused, naming the row and the column. It is not written as text and left to look right,
  because text in a currency column is invisible to every SUM beneath it and nobody notices until
  the report has been sent. `write` refuses the same way, against the formats declared in the spec.

## Formulas

Prefer values. Compute in the script and write the result.

openpyxl writes a formula as text with no cached result, so until somebody opens the file in Excel
the cell reads back as empty — to you on the next turn, and to anything else that reads it as data.
`patch` sets the workbook to recalculate on open, so a person sees numbers; a machine still sees
nothing.

So a formula is right when the file is a template somebody will edit, and wrong when the file is a
report somebody will read. Most of what is asked for is the second kind.

## Output

Write the workbook where the person can actually get at it — inside the working directory, or
wherever your harness requires files to live for it to attach or upload them. Then say in one line
what it is. No grids in the reply, no pasted tool output: the file is the deliverable and the reply
is the label on it.

```
Sales report for August, 128 rows.
```

## Clean up

Delete the intermediate files this skill made — `spec.json`, `edits.json`, `rows.json`, any `to-csv`
dump — and keep the workbook. Never delete a file somebody sent you.

## What it cannot do

Say so; do not work around it.

- **`.xls` (Excel 97–2003) and `.ods`.** Detected and refused by content, not by extension. There is
  no converter here — ask for the file re-saved as `.xlsx`.
- **Evaluating formulas.** Nothing in this skill computes what `=SUM(...)` comes to; only Excel
  does, when the person opens the file.
- **Charts, images and pivot tables in files made elsewhere.** They survive a re-save only when
  openpyxl understands them, and it reports when they do not.

## If it fails

The script exits non-zero and prints one line on stderr saying what went wrong — a bad cell
reference, a malformed spec, a value that does not fit its column, each naming where. Read that
line, fix that thing, and run it again. If the line describes something you cannot fix from here — a
missing dependency, a file in a format this cannot read — quote it to the person and stop.

What not to do: retry with different flags hoping one lands, or fall back to writing the table into
the chat as text. There is often nobody at a console, and the reply is the only place this gets
read.

`--traceback` prints the full Python trace instead of the one line. It is for debugging this script,
not for reporting to a person.
