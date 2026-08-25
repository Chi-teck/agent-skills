#!/usr/bin/env python3
"""xlsx.py — read, create and update .xlsx workbooks.

Runs under the skill's own virtualenv (scripts/xlsx, scripts/setup.sh) so every
host runs the same pinned openpyxl rather than whatever it happens to have.
Written for Python 3.11, the oldest version still worth supporting.

Every subcommand either succeeds or exits non-zero with a single line on stderr
naming what failed — the caller is usually an agent reporting to a person, and
a stack trace is not something to paste into a reply. Pass --traceback to get
the full trace when you are debugging this script itself. Nothing here falls
back quietly: a workbook this cannot read is reported, never guessed at.

Formatting is locale-neutral by default: ISO dates, and named currency
formats for $, € and ₽ that a column has to ask for. CSV reading sniffs the
delimiter but only ever decodes utf-8 — anything else has to say so with
--encoding. All of it is overridable per column or per call; see SKILL.md.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import re
import sys
import zipfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter, range_boundaries

PROG = "xlsx"

# ISO dates and a space before the currency sign. A column may also carry a raw
# Excel format string, which passes through untouched — `coerce` reads the type
# it implies off the format itself, so "DD.MM.YYYY" still stores a real date.
NUMBER_FORMATS = {
    "text": "@",
    "int": "#,##0",
    "float": "#,##0.00",
    "money": "#,##0.00",
    "rub": '#,##0.00" ₽"',
    "usd": '#,##0.00" $"',
    "eur": '#,##0.00" €"',
    "percent": "0.0%",
    "date": "YYYY-MM-DD",
    "datetime": "YYYY-MM-DD HH:MM",
    "time": "HH:MM",
}
DATE_FORMATS = {"date", "datetime", "time"}
NUMERIC_FORMATS = {"int", "float", "money", "rub", "usd", "eur", "percent"}

# `append` has no spec telling it what a column holds, so it reads the intent
# off the number format of the row it is copying from and coerces to match.
KIND_TO_FORMAT = {
    "text": "text",
    "number": "float",
    "percent": "percent",
    "date": "date",
    "datetime": "datetime",
    "time": "time",
}

CELL_RE = re.compile(r"^[A-Za-z]{1,3}[1-9][0-9]*$")
# Excel's own restrictions. openpyxl only warns about the length and writes the
# file anyway, which Excel then refuses to open — so check before assigning.
INVALID_SHEET_CHARS = set(r"\/?*[]:")
MAX_SHEET_NAME = 31

# Tried in order, and deliberately short. Legacy single-byte encodings decode
# almost any byte sequence without raising, so adding one here would not detect
# a cp1251 file — it would silently turn every undecodable file into mojibake.
# Anything that is not utf-8 has to be named with --encoding.
CSV_ENCODINGS = ("utf-8-sig", "utf-8")
# Named in the error when decoding fails, in rough order of how often they turn
# up in exports people actually receive.
ENCODING_HINTS = ("cp1251", "cp1252", "latin-1", "utf-16")

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FONT = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")


def die(msg: str) -> "None":
    print(f"{PROG}: {msg}", file=sys.stderr)
    raise SystemExit(1)


def warn(msg: str) -> None:
    print(f"{PROG}: warning: {msg}", file=sys.stderr)


# --------------------------------------------------------------------------- #
# input validation
# --------------------------------------------------------------------------- #

def load_json(path_str: str, what: str):
    """Read a JSON input file, or die with one line saying what is wrong with it.

    These files are usually written by the caller a moment earlier, so a
    malformed one is the single most likely failure of the whole script. The
    line and column matter — they are what lets the caller fix it in one edit
    instead of regenerating the file and hoping.
    """
    path = Path(path_str)
    try:
        text = path.read_text(encoding="utf-8")
    except FileNotFoundError:
        die(f"no such file: {path}")
    except IsADirectoryError:
        die(f"{path} is a directory, not a {what} file")
    except UnicodeDecodeError as e:
        die(f"{path}: not utf-8 text ({e.reason}) — write {what} files as utf-8")
    try:
        return json.loads(text)
    except json.JSONDecodeError as e:
        die(f"{path}: not valid JSON — {e.msg}, at line {e.lineno} column {e.colno}")


def check_sheet_name(name, where: str) -> str:
    if not isinstance(name, str) or not name.strip():
        die(f"{where}: sheet name must be a non-empty string, got {name!r}")
    bad = sorted(set(name) & INVALID_SHEET_CHARS)
    if bad:
        die(
            f"{where}: sheet name {name!r} contains {' '.join(bad)}, which Excel "
            "forbids in a sheet name"
        )
    if len(name) > MAX_SHEET_NAME:
        die(
            f"{where}: sheet name {name!r} is {len(name)} characters; Excel caps "
            f"a sheet name at {MAX_SHEET_NAME}. Shorten it."
        )
    return name


def check_cell_ref(ref, where: str) -> str:
    """A1-style single cell. openpyxl's own error for a bad one names neither
    the edit it came from nor what a good one looks like."""
    if not isinstance(ref, str) or not CELL_RE.match(ref):
        die(f"{where}: {ref!r} is not a cell reference like \"B7\"")
    return ref.upper()


def check_file(path: Path) -> Path:
    if not path.is_file():
        die(f"no such file: {path}")
    return path

def check_workbook(path: Path) -> None:
    """Refuse anything that is not a real xlsx/xlsm, by content not by suffix.

    People send .xls and .ods far more often than the extension suggests, and
    openpyxl's own error for those is
    unhelpful. Neither can be converted without LibreOffice, which is not a
    dependency of this skill, so the honest move is to name the format and ask.
    """
    check_file(path)
    with path.open("rb") as fh:
        head = fh.read(8)
    if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        die(
            f"{path.name} is a legacy .xls (Excel 97-2003), which this skill "
            "cannot read. Ask for it re-saved as .xlsx."
        )
    if head[:2] != b"PK":
        die(f"{path.name} is not an xlsx file (no zip header).")
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if "mimetype" in names and b"opendocument.spreadsheet" in z.read("mimetype"):
            die(
                f"{path.name} is an OpenDocument .ods, which this skill cannot "
                "read. Ask for it re-saved as .xlsx."
            )
        if "xl/workbook.xml" not in names:
            die(f"{path.name} is a zip but not a workbook (no xl/workbook.xml).")


def open_pair(path: Path):
    """Load twice: once with formulas, once with whatever values were cached.

    They answer different questions and `info` needs both — the formula text to
    show what a cell computes, the cached value to show what it computed to.
    A file written by a tool and never opened in a spreadsheet application has
    formulas and no cached values at all, which is worth reporting rather than
    printing a grid of None.
    """
    return load_workbook(path), load_workbook(path, data_only=True)


def pick_sheet(wb, name: "str | None"):
    if name is None:
        return wb[wb.sheetnames[0]]
    if name not in wb.sheetnames:
        die(f"no sheet named {name!r}. Sheets: {', '.join(wb.sheetnames)}")
    return wb[name]


# --------------------------------------------------------------------------- #
# rendering
# --------------------------------------------------------------------------- #

def fmt_value(v, exact: bool = False) -> str:
    """Render a cell value as text.

    `exact` is for the dumps somebody computes against — csv, tsv, to-csv —
    where dropping the seconds off a timestamp is a quiet data loss. It keeps
    whatever time the value carries and no more: Excel stores a plain date as
    midnight, so writing "00:00:00" after every date would be noise in the
    common case. The friendly rendering below is for the preview grid, which
    exists to show the shape of the data rather than to carry it.
    """
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        if exact:
            if isinstance(v, dt.datetime):
                return v.isoformat(sep=" ") if v.time() != dt.time(0) else v.date().isoformat()
            return v.isoformat()
        if isinstance(v, dt.datetime):
            return v.strftime("%Y-%m-%d %H:%M") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
        return v.isoformat()
    if isinstance(v, float):
        # nan and inf have no int(), and a cell can hold either after a division
        # Excel cached as an error value.
        if v != v or v in (float("inf"), float("-inf")):
            return str(v)
        if v == int(v):
            return str(int(v))
    return str(v)


def clip(text: str, limit: "int | None") -> str:
    if limit and len(text) > limit:
        return text[: limit - 1] + "…"
    return text


def as_markdown(rows: "list[list]", cell_width: "int | None" = None) -> str:
    """A preview grid. `cell_width` clips long cells: a column of free-text
    comments can be thousands of characters wide, and a preview exists to show
    the shape of the data, not to carry it."""
    if not rows:
        return "(empty)"
    width = max(len(r) for r in rows)
    out = []
    for i, row in enumerate(rows):
        cells = [
            clip(fmt_value(c).replace("|", "\\|").replace("\n", " "), cell_width)
            for c in row
        ]
        cells += [""] * (width - len(cells))
        out.append("| " + " | ".join(cells) + " |")
        if i == 0:
            out.append("|" + "---|" * width)
    return "\n".join(out)


def as_csv(rows: "list[list]", delimiter: str = ",") -> str:
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=delimiter, lineterminator="\n")
    for row in rows:
        w.writerow([fmt_value(c, exact=True) for c in row])
    return buf.getvalue().rstrip("\n")


def json_value(v):
    """A JSON scalar that keeps its type. Dates become ISO strings; everything
    numeric stays numeric, so the caller can sum it without re-parsing."""
    if v is None or isinstance(v, (bool, int, float, str)):
        return v
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        return v.isoformat()
    return str(v)


def cell_type(v) -> str:
    if v is None:
        return "empty"
    if isinstance(v, bool):
        return "bool"
    if isinstance(v, dt.datetime):
        return "datetime"
    if isinstance(v, dt.date):
        return "date"
    if isinstance(v, dt.time):
        return "time"
    if isinstance(v, int):
        return "int"
    if isinstance(v, float):
        return "float"
    if isinstance(v, str):
        return "formula" if v.startswith("=") else "text"
    return type(v).__name__


# --------------------------------------------------------------------------- #
# info
# --------------------------------------------------------------------------- #

def sniff_csv(path: Path, encoding: "str | None" = None, delimiter: "str | None" = None):
    """Decide encoding and delimiter, preferring anything the caller states.

    Sniffing only ever answers utf-8, because that is the only answer a
    decoder can actually verify: a legacy single-byte encoding decodes almost
    any byte sequence without raising, so guessing one would report success on
    a koi8-r or utf-16 file and hand back mojibake. Anything else is named by
    the caller with --encoding and believed.
    """
    check_file(path)
    raw = path.read_bytes()
    if encoding:
        try:
            text = raw.decode(encoding)
        except LookupError:
            die(f"unknown encoding {encoding!r}")
        except UnicodeDecodeError as e:
            die(f"{path.name}: not decodable as {encoding} ({e.reason} at byte {e.start})")
        enc = encoding
    else:
        for enc in CSV_ENCODINGS:
            try:
                text = raw.decode(enc)
            except UnicodeDecodeError:
                continue
            break
        else:
            die(
                f"{path.name}: not valid utf-8 — pass --encoding to say what it "
                f"is (e.g. {', '.join(ENCODING_HINTS)})"
            )
    if delimiter:
        return text, enc, delimiter
    # Count outside quoted fields: a comma inside "Smith, J. A." is not a
    # delimiter, and on a semicolon file there are enough of those to win.
    sample = "\n".join(text.splitlines()[:20])
    naked = re.sub(r'"[^"]*"', "", sample)
    counts = {d: naked.count(d) for d in (";", "\t", ",", "|")}
    delim = max(counts, key=lambda d: counts[d])
    if counts[delim] == 0:
        delim = ","
    return text, enc, delim


def info_csv(path: Path, preview: int, encoding=None, delimiter=None, cell_width=40) -> None:
    text, enc, delim = sniff_csv(path, encoding, delimiter)
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    shown = {";": "semicolon", "\t": "tab", ",": "comma", "|": "pipe"}.get(delim, repr(delim))
    print(f"file      : {path.name} ({path.stat().st_size} bytes, csv)")
    print(f"encoding  : {enc}{' (given)' if encoding else ' (sniffed)'}")
    print(f"delimiter : {shown}{' (given)' if delimiter else ' (sniffed)'}")
    print(f"rows      : {len(rows)}")
    if rows:
        print(f"columns   : {len(rows[0])} — {' | '.join(rows[0])}")
        if encoding and encoding.lower().replace("_", "-") not in ("utf-8", "utf-8-sig"):
            print(
                f"note      : {enc} was given, not verified — a single-byte encoding "
                "decodes almost any bytes without error. If the preview below is "
                "mojibake, the file is in some other encoding."
            )
        if delim == ";":
            print(
                "note      : semicolon-delimited, which usually means an export from a "
                "locale that writes numbers with a decimal comma — pass the same "
                "--delimiter to `read` and expect \"1 234,50\" where a number belongs."
            )
        print()
        print(f"first {min(preview, len(rows))} rows:")
        print(as_markdown(rows[:preview], cell_width))


def info_workbook(
    path: Path,
    preview: int,
    sheet: "str | None" = None,
    max_cols: int = 25,
    cell_width: int = 40,
    sample: int = 200,
) -> None:
    check_workbook(path)
    wbf, wbv = open_pair(path)
    print(f"file      : {path.name} ({path.stat().st_size} bytes, xlsx)")
    print(f"sheets    : {len(wbf.sheetnames)} — {', '.join(wbf.sheetnames)}")
    if sheet is not None and sheet not in wbf.sheetnames:
        die(f"no sheet named {sheet!r}. Sheets: {', '.join(wbf.sheetnames)}")
    targets = [sheet] if sheet else wbf.sheetnames
    if sheet is None and len(wbf.sheetnames) > 2:
        print(
            f"note      : describing all {len(wbf.sheetnames)} sheets. Pass --sheet "
            "to describe just one and keep this short."
        )
    if wbf.vba_archive is not None:
        print("vba       : present — save with keep_vba=True or the macros are lost")
    if getattr(wbf, "_external_links", None):
        print(
            f"ext links : {len(wbf._external_links)} — re-saving this file with "
            "openpyxl breaks links to other workbooks"
        )
    names = list(wbf.defined_names)
    if names:
        print(f"names     : {len(names)} — {', '.join(names[:8])}")
    if getattr(wbf, "_pivots", None):
        print(f"pivots    : {len(wbf._pivots)} — not preserved on re-save")

    for idx, sheet_name in enumerate(targets, start=1):
        wsf, wsv = wbf[sheet_name], wbv[sheet_name]
        print()
        print(f"[{idx}] {sheet_name}")
        rows_n, cols_n = wsf.max_row, wsf.max_column
        print(f"  used range     : {wsf.dimensions}  ({rows_n} rows x {cols_n} cols)")
        # Width is the thing that actually blows up a preview: 40 columns of
        # free text is far more output than 40 rows of dates.
        shown_cols = min(cols_n, max_cols)
        if shown_cols < cols_n:
            print(
                f"  showing        : columns A–{get_column_letter(shown_cols)} of "
                f"{cols_n} — pass --max-cols to see the rest"
            )
        if wsf.freeze_panes:
            print(f"  freeze panes   : {wsf.freeze_panes}")
        if wsf.auto_filter.ref:
            print(f"  autofilter     : {wsf.auto_filter.ref}")
        merged = [str(r) for r in wsf.merged_cells.ranges]
        if merged:
            head = ", ".join(merged[:10]) + (" …" if len(merged) > 10 else "")
            print(f"  merged         : {len(merged)} — {head}")
            print("                   (a merged band is a header, not data — read around it)")
        tables = list(wsf.tables)
        if tables:
            print(f"  tables         : {', '.join(tables)}")

        # Formulas and whether anything cached their results.
        formulas = uncached = 0
        for row in wsf.iter_rows(max_row=min(rows_n, sample + 5)):
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas += 1
                    if wsv[c.coordinate].value is None:
                        uncached += 1
        if formulas:
            note = f", {uncached} with no cached value" if uncached else ""
            plural = "cell" if formulas == 1 else "cells"
            print(f"  formulas       : {formulas} {plural}{note}")
            if uncached:
                print("                   (written by a tool and never opened in Excel;")
                print("                    their results cannot be read from this file)")

        extras = []
        for label, seq in (
            ("chart", getattr(wsf, "_charts", [])),
            ("image", getattr(wsf, "_images", [])),
            ("pivot table", getattr(wsf, "_pivots", [])),
            ("data validation", wsf.data_validations.dataValidation),
            ("conditional format", list(wsf.conditional_formatting)),
        ):
            if seq:
                extras.append(f"{len(seq)} {label}{'s' if len(seq) != 1 else ''}")
        if extras:
            print(f"  extras         : {', '.join(extras)}")
            print("                   (a re-save keeps only what openpyxl understands;")
            print("                    `patch` reports whatever it actually dropped)")

        if rows_n == 1 and cols_n == 1 and wsv["A1"].value is None:
            print("  (empty sheet)")
            continue

        grid = read_grid(wsf, wsv, max_row=min(rows_n, sample), max_col=shown_cols)
        header_row = guess_header(grid)
        if header_row is not None:
            labels = " | ".join(fmt_value(c) for c in grid[header_row])
            print(f"  header (guess) : row {header_row + 1} — {clip(labels, 200)}")
        else:
            # Saying nothing here reads as "row 1, obviously" to whoever is
            # next, which is how a title row gets summed as data.
            print("  header (guess) : none — no row looked like a header, so the")
            print("                   column types below cover every row, title")
            print("                   rows included. Check the preview yourself.")
        body = grid[(header_row + 1):] if header_row is not None else grid
        if body:
            # The types below come off a sample, and `259 rows` three lines up
            # reads as though they covered all of it. A column that turns to
            # text at row 203 is exactly what this bound hides.
            scanned = min(rows_n, sample)
            print(
                "  columns        :"
                + (f" (typed from the first {scanned} of {rows_n} rows)" if scanned < rows_n else "")
            )
            for ci in range(shown_cols):
                col = [r[ci] for r in body if ci < len(r)]
                kinds: "dict[str, int]" = {}
                for v in col:
                    kinds[cell_type(v)] = kinds.get(cell_type(v), 0) + 1
                kinds.pop("empty", None)
                if not kinds:
                    kind = "empty"
                elif kinds.keys() <= {"int", "float"}:
                    # A money column with two round amounts and one with kopeks
                    # is one column, not a majority vote between two types.
                    kind = "number"
                elif len(kinds) > 1:
                    kind = "mixed:" + "/".join(sorted(kinds, key=lambda k: -kinds[k]))
                else:
                    kind = next(iter(kinds))
                examples = [clip(fmt_value(v), 24) for v in col if v is not None][:2]
                label = fmt_value(grid[header_row][ci]) if header_row is not None and ci < len(grid[header_row]) else ""
                print(
                    f"    {get_column_letter(ci + 1):<3} {label[:22]:<22} "
                    f"{kind:<9} {', '.join(examples)[:48]}"
                )
        print()
        print(f"  first {min(preview, len(grid))} rows:")
        for line in as_markdown(grid[:preview], cell_width).splitlines():
            print(f"  {line}")


def read_grid(wsf, wsv, max_row: int, max_col: int, min_row: int = 1, min_col: int = 1):
    """Cached value where there is one, formula text where there is not."""
    grid = []
    for r in range(min_row, max_row + 1):
        row = []
        for c in range(min_col, max_col + 1):
            v = wsv.cell(row=r, column=c).value
            if v is None:
                v = wsf.cell(row=r, column=c).value
            row.append(v)
        grid.append(row)
    return grid


def _filled(row) -> list:
    return [v for v in row if v is not None and str(v).strip() != ""]


def _text_share(cells: list) -> float:
    return sum(1 for v in cells if isinstance(v, str)) / len(cells) if cells else 0.0


def guess_header(grid) -> "int | None":
    """The first plausible header row — a guess, and labelled as one.

    A header is mostly text but not always only text: "Route | Tickets | 2025 |
    2026" is a perfectly ordinary header with two numbers in it, and demanding
    every cell be a string skips it and lands on the first data row instead.

    So: score rows by how text-like they are, and prefer one whose *next* row
    stops being text-like, since that transition is what a header actually is.
    Fall back to the first plausible row when no such transition exists — on a
    sheet of nothing but text, the transition never comes, and walking on would
    return the last row of the file.
    """
    first = None
    for i, row in enumerate(grid[:15]):
        cells = _filled(row)
        # One filled cell is a title, not a header; a formula is data.
        if len(cells) < 2 or any(isinstance(v, str) and v.startswith("=") for v in cells):
            continue
        if _text_share(cells) < 0.5 or sum(1 for v in cells if isinstance(v, str)) < 2:
            continue
        if first is None:
            first = i
        following = _filled(grid[i + 1]) if i + 1 < len(grid) else []
        if following and _text_share(following) < 0.5:
            return i
    return first


# --------------------------------------------------------------------------- #
# read / to-csv
# --------------------------------------------------------------------------- #

def cmd_read(args) -> None:
    path = Path(args.file)
    if path.suffix.lower() in (".csv", ".tsv", ".txt"):
        if args.range:
            die(
                "--range addresses a workbook sheet; a CSV has no A1 grid. Bound "
                "it with --max-rows/--max-cols, or slice the file with awk."
            )
        text, enc, delim = sniff_csv(path, args.encoding, args.delimiter)
        all_rows = list(csv.reader(io.StringIO(text), delimiter=delim))
        rows = all_rows[: args.max_rows]
        if len(all_rows) > len(rows):
            warn(
                f"{path.name}: showing {len(rows)} of {len(all_rows)} rows "
                "— raise --max-rows, or use `to-csv` and work on disk"
            )
        rows = [r[: args.max_cols] for r in rows]
    else:
        check_workbook(path)
        wbf, wbv = open_pair(path)
        wsf = pick_sheet(wbf, args.sheet)
        wsv = wbv[wsf.title]
        if args.range:
            try:
                bounds = range_boundaries(args.range)
            except ValueError:
                bounds = (None,)
            # openpyxl answers a nonsense range with a tuple of Nones rather
            # than raising, which surfaces much later as arithmetic on None.
            if len(bounds) != 4 or any(b is None for b in bounds):
                die(f"{args.range!r} is not an A1-style range like \"A3:F40\"")
            min_col, min_row, max_col, max_row = bounds
        else:
            min_col, min_row = 1, 1
            max_col, max_row = wsf.max_column, wsf.max_row
        want_rows, want_cols = max_row - min_row + 1, max_col - min_col + 1
        max_row = min(max_row, min_row + args.max_rows - 1)
        max_col = min(max_col, min_col + args.max_cols - 1)
        # A silent truncation reads back as "that is all there was", which is
        # how a total gets computed over a third of a sheet.
        if want_rows > args.max_rows:
            warn(
                f"{wsf.title}: showing {args.max_rows} of {want_rows} rows "
                "— raise --max-rows, or use `to-csv` and work on disk"
            )
        if want_cols > args.max_cols:
            warn(
                f"{wsf.title}: showing columns {get_column_letter(min_col)}–"
                f"{get_column_letter(max_col)} of {want_cols} — raise --max-cols"
            )
        if args.formulas:
            rows = [
                [wsf.cell(row=r, column=c).value for c in range(min_col, max_col + 1)]
                for r in range(min_row, max_row + 1)
            ]
        else:
            rows = read_grid(wsf, wsv, max_row, max_col, min_row, min_col)

    def render(rs) -> str:
        if args.format == "md":
            return as_markdown(rs)
        if args.format == "csv":
            return as_csv(rs)
        if args.format == "tsv":
            return as_csv(rs, "\t")
        # Native types, not strings: json is the format to reach for when the
        # numbers are going to be added up, and quoting them defeats that.
        return json.dumps([[json_value(c) for c in r] for r in rs], ensure_ascii=False, indent=1)

    # Rows and columns are the caps people think in, but neither bounds the
    # output: fifty rows of a free-text comment column is still megabytes. So
    # there is a budget on the rendered size too, spent by dropping whole rows
    # from the end — a short row is worse than a missing one, because a clipped
    # value still looks like a value.
    # Bytes, not characters: anything outside ASCII costs two bytes or more in
    # utf-8, so counting characters would let such a sheet through at twice the
    # stated budget.
    size = lambda s: len(s.encode("utf-8"))
    text = render(rows)
    if size(text) > args.max_bytes and rows:
        kept = len(rows)
        while kept > 1 and size(render(rows[:kept])) > args.max_bytes:
            kept = kept * 3 // 4 if kept > 4 else kept - 1
        warn(
            f"output would be {size(text)} bytes; showing the first {kept} of "
            f"{len(rows)} rows to stay under --max-bytes {args.max_bytes}. "
            "Use `to-csv` and work on disk for anything this size."
        )
        rows = rows[:kept]
        text = render(rows)
    print(text)


def cmd_to_csv(args) -> None:
    path = Path(args.file)
    check_workbook(path)
    wbf, wbv = open_pair(path)
    wsf = pick_sheet(wbf, args.sheet)
    wsv = wbv[wsf.title]
    out = Path(args.out) if args.out else path.with_suffix(".csv")
    # The default output name sits next to the source file, which on a shared
    # directory is somebody else's CSV as often as it is a free name.
    if out.exists() and not args.force:
        die(f"{out} exists — pass --force to overwrite it, or -o to write elsewhere")
    rows = read_grid(wsf, wsv, wsf.max_row, wsf.max_column)
    with out.open("w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh, delimiter=args.delimiter, lineterminator="\n")
        for row in rows:
            w.writerow([fmt_value(c, exact=True) for c in row])
    print(f"wrote {out} ({len(rows)} rows, {wsf.max_column} cols, utf-8)")
    # read_grid falls back to the formula text when nothing cached a result, so
    # a file written by a tool and never opened in Excel dumps "=SUM(B2:B4)"
    # where a number belongs — and the `awk` this dump exists to feed reads that
    # as 0. Nobody looks at a to-csv dump directly, so it has to be said here.
    leaked = [v for row in rows for v in row if isinstance(v, str) and v.startswith("=")]
    if leaked:
        warn(
            f"{out.name} holds {len(leaked)} formula{'' if len(leaked) == 1 else 's'} "
            f"as text (e.g. {leaked[0][:40]}) — nothing cached their results, so they "
            "are not numbers. Anything summing that column reads them as 0."
        )


# --------------------------------------------------------------------------- #
# write
# --------------------------------------------------------------------------- #

def coerce(value, fmt: "str | None", where: str):
    """Turn a JSON scalar into the Python type the column's format needs.

    Strict on purpose. A number that arrives as "1 234,50" and is written as
    text looks right in the cell and is dead to every SUM below it — exactly
    the failure nobody notices until the report is already sent.

    A raw Excel format string counts as a type declaration too. "DD.MM.YYYY"
    asks for a date just as plainly as the named `date` does, and applying the
    format while leaving the value a string is the same silent failure with a
    date in place of the number.
    """
    if value is None or value == "":
        return None
    if fmt is not None and fmt not in NUMBER_FORMATS:
        fmt = KIND_TO_FORMAT.get(kind_of_format(fmt))
    if fmt == "text" and not isinstance(value, str):
        # Declaring a text column is how you say "Excel must not treat this as a
        # number". A 16-digit account number left as an int is still stored as
        # one and rounded past the 15th digit on display, which is the whole
        # thing the declaration was there to prevent.
        return str(value)
    if fmt in DATE_FORMATS and isinstance(value, str):
        try:
            if fmt == "date":
                return dt.date.fromisoformat(value)
            if fmt == "time":
                return dt.time.fromisoformat(value)
            return dt.datetime.fromisoformat(value)
        except ValueError:
            die(f"{where}: {value!r} is not an ISO {fmt} (expected e.g. 2026-08-31)")
    if fmt in NUMERIC_FORMATS and isinstance(value, str):
        raw = value.replace(" ", "").replace("\u00a0", "").replace(",", ".")
        # "7%" is what a person writes and what a percent column cannot store:
        # Excel holds the fraction and the format supplies the sign.
        pct = fmt == "percent" and raw.endswith("%")
        if pct:
            raw = raw[:-1]
        try:
            return float(raw) / 100 if pct else float(raw)
        except ValueError:
            die(f"{where}: {value!r} is not a number, and that column holds numbers")
    return value


def kind_of_format(nf: "str | None") -> str:
    """What a cell's Excel number format says its value ought to be.

    `append` gets no column spec, so it reads the intent off the formats of the
    row it copies from. Anything unrecognised comes back "unknown" and the value
    is left exactly as given \u2014 guessing wrong in that direction is harmless,
    guessing wrong in the other silently retypes somebody's data.
    """
    if not nf or nf == "General":
        return "unknown"
    if nf == "@":
        return "text"
    body = re.sub(r'"[^"]*"', "", nf)        # literal text: " \u20bd", " \u0448\u0442."
    body = re.sub(r"\[[^\]]*\]", "", body)   # locale and colour codes: [$-419], [Red]
    body = body.replace("\\", "")
    low = body.lower()
    has_date = "y" in low or "d" in low
    has_time = "h" in low or "s" in low
    if has_date and has_time:
        return "datetime"
    if has_date:
        return "date"
    if has_time:
        return "time"
    if "0" in body or "#" in body:
        return "percent" if "%" in body else "number"
    return "unknown"


def number_format(fmt: "str | None") -> "str | None":
    if fmt is None:
        return None
    return NUMBER_FORMATS.get(fmt, fmt)


def write_sheet(wb, spec: dict, index: int) -> "tuple[str, int]":
    where = f"sheet {index + 1}"
    if not isinstance(spec, dict):
        die(f"{where}: expected an object describing a sheet, got {type(spec).__name__}")
    name = check_sheet_name(spec.get("name") or f"Sheet{index + 1}", where)
    # openpyxl renames a colliding sheet rather than raising, so the success
    # line would name two sheets where the file holds "Sales" and "Sales1".
    if name in [w.title for w in wb.worksheets[:index]]:
        die(
            f"{where}: sheet name {name!r} is already taken by an earlier sheet. "
            "Excel cannot hold two sheets with the same name."
        )
    ws = wb.active if index == 0 else wb.create_sheet()
    ws.title = name

    columns = spec.get("columns")
    if not columns:
        die(f"sheet {name!r}: 'columns' is required")
    if not isinstance(columns, list):
        die(f"sheet {name!r}: 'columns' must be a list, got {type(columns).__name__}")
    for ci, c in enumerate(columns, start=1):
        if not isinstance(c, dict):
            die(f"sheet {name!r} column {ci}: expected an object, got {type(c).__name__}")
        if not c.get("header"):
            die(
                f"sheet {name!r} column {ci}: 'header' is required — it is the "
                "label written into the sheet"
            )
    keys = [c.get("key", c["header"]) for c in columns]
    formats = [c.get("format") for c in columns]

    row_at = 1
    title = spec.get("title")
    if title:
        ws.cell(row=1, column=1, value=title).font = Font(bold=True, size=13)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(columns))
        row_at = 3

    header_at = row_at
    for ci, col in enumerate(columns, start=1):
        c = ws.cell(row=header_at, column=ci, value=col["header"])
        c.fill, c.font = HEADER_FILL, HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(bottom=THIN)

    rows = spec.get("rows", [])
    for ri, row in enumerate(rows):
        if isinstance(row, dict):
            values = [row.get(k) for k in keys]
        elif isinstance(row, list):
            if len(row) > len(columns):
                die(
                    f"sheet {name!r} row {ri + 1}: {len(row)} values but only "
                    f"{len(columns)} columns — the extra ones would land past the "
                    "last header, unlabelled"
                )
            values = row + [None] * (len(columns) - len(row))
        else:
            die(f"sheet {name!r} row {ri + 1}: expected an object or an array")
        for ci, value in enumerate(values, start=1):
            where = f"sheet {name!r} row {ri + 1} column {columns[ci - 1]['header']!r}"
            c = ws.cell(row=header_at + 1 + ri, column=ci, value=coerce(value, formats[ci - 1], where))
            nf = number_format(formats[ci - 1])
            if nf:
                c.number_format = nf

    # A percent column stores the fraction and the format supplies the sign, so
    # 7 in a percent column is 700%. It is legal — growth really can be 150% —
    # so this warns rather than refuses, but silence here ships a wrong report.
    for ci, fmt in enumerate(formats, start=1):
        if fmt != "percent":
            continue
        big = [
            ws.cell(row=header_at + 1 + i, column=ci).value for i in range(len(rows))
        ]
        big = [v for v in big if isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) > 1]
        if big:
            warn(
                f"sheet {name!r} column {columns[ci - 1]['header']!r} is 'percent' "
                f"and holds {len(big)} value(s) above 1 (e.g. {big[0]}), which will "
                f"display as {big[0] * 100:g}%. A percent column takes the fraction: "
                "0.07 for 7%."
            )

    last_data = header_at + len(rows)
    totals = spec.get("totals")
    if totals:
        if not isinstance(totals, dict):
            die(f"sheet {name!r}: 'totals' must be an object mapping a column key to \"sum\"")
        # A typo here used to produce a bold totals row with an empty cell under
        # it and exit 0 — a report that looks finished and is missing its total.
        unknown = [k for k in totals if k not in keys]
        if unknown:
            die(
                f"sheet {name!r}: 'totals' names {', '.join(repr(k) for k in unknown)}, "
                f"which is not a column key. Keys here: {', '.join(repr(k) for k in keys)}"
            )
        trow = last_data + 1
        ws.cell(row=trow, column=1, value=spec.get("totals_label", "Total")).font = TOTAL_FONT
        for ci, key in enumerate(keys, start=1):
            op = totals.get(key)
            if not op:
                continue
            if op != "sum":
                die(f"sheet {name!r}: totals only supports 'sum', got {op!r}")
            col = get_column_letter(ci)
            # A value, not a formula: openpyxl writes formulas with no cached
            # result, so a reader that never opens the file in Excel sees None.
            total = sum(
                v for v in (ws.cell(row=header_at + 1 + i, column=ci).value for i in range(len(rows)))
                if isinstance(v, (int, float)) and not isinstance(v, bool)
            )
            c = ws.cell(row=trow, column=ci, value=total)
            c.font = TOTAL_FONT
            nf = number_format(formats[ci - 1])
            if nf:
                c.number_format = nf
            c.border = Border(top=THIN)
        last_data = trow

    for ci, col in enumerate(columns, start=1):
        width = col.get("width")
        if width is None:
            longest = max(
                [len(str(col["header"]))]
                + [len(fmt_value(ws.cell(row=r, column=ci).value)) for r in range(header_at + 1, last_data + 1)]
            )
            width = min(max(longest + 2, 10), 60)
        ws.column_dimensions[get_column_letter(ci)].width = width

    if spec.get("freeze_header", True):
        ws.freeze_panes = ws.cell(row=header_at + 1, column=1).coordinate
    if spec.get("autofilter", True) and rows:
        ws.auto_filter.ref = (
            f"A{header_at}:{get_column_letter(len(columns))}{header_at + len(rows)}"
        )
    return name, len(rows)


def cmd_write(args) -> None:
    spec = load_json(args.spec, "spec")
    if not isinstance(spec, dict):
        die(f"{args.spec}: expected an object with a 'sheets' list at the top level")
    sheets = spec.get("sheets")
    if not sheets or not isinstance(sheets, list):
        die(f"{args.spec}: 'sheets' is required and must be a non-empty list")
    out = Path(args.out)
    if out.exists() and not args.force:
        die(f"{out} exists — pass --force to overwrite it")
    wb = Workbook()
    written = [write_sheet(wb, s, i) for i, s in enumerate(sheets)]
    wb.save(out)
    parts = ", ".join(f"{n} ({r} row{'' if r == 1 else 's'})" for n, r in written)
    print(f"wrote {out} ({out.stat().st_size} bytes) — {parts}")


# --------------------------------------------------------------------------- #
# patch / append
# --------------------------------------------------------------------------- #

def plural(label: str, n: int) -> str:
    """'chart on \'Sheet\'' -> 'charts on \'Sheet\''; the noun is the first word group."""
    if n == 1:
        return label
    head, sep, tail = label.partition(" on ")
    return f"{head}s{sep}{tail}"


def inventory(wb) -> "dict[str, int]":
    """Count the parts of a workbook that a re-save is liable to drop."""
    inv = {"external link": len(getattr(wb, "_external_links", None) or [])}
    for ws in wb.worksheets:
        for label, seq in (
            ("chart", getattr(ws, "_charts", [])),
            ("image", getattr(ws, "_images", [])),
            ("pivot table", getattr(ws, "_pivots", [])),
            ("data validation", ws.data_validations.dataValidation),
            ("conditional format", list(ws.conditional_formatting)),
        ):
            if seq:
                inv[f"{label} on {ws.title!r}"] = len(seq)
    return inv


def report_losses(before: "dict[str, int]", out: Path) -> None:
    """Compare the saved file against what went in, and name what did not survive.

    Measured rather than predicted on purpose. openpyxl round-trips the subset
    of a chart or a pivot that it understands, so whether a given file loses
    one depends on how that file was authored — warning up front would cry wolf
    on every workbook this skill wrote itself.
    """
    after = inventory(load_workbook(out))
    lost = {k: n - after.get(k, 0) for k, n in before.items() if n > after.get(k, 0)}
    if not lost:
        return
    parts = ", ".join(f"{n} {plural(k, n)}" for k, n in lost.items())
    warn(
        f"re-saving {out.name} dropped {parts} — openpyxl could not re-serialise "
        "them. Say so before you hand the file back to anybody."
    )


def check_out(path: Path, args) -> Path:
    """Where the result goes, refusing to flatten an unrelated file on the way.

    `-o` is what SKILL.md recommends as the *safe* option when a re-save would
    put charts or VBA at risk, so it is the last flag that should silently
    overwrite whatever is already at that path. Writing back over the input is
    the in-place edit that was asked for and needs no --force.
    """
    if not args.out:
        return path
    out = Path(args.out)
    if out.resolve() != path.resolve() and out.exists() and not args.force:
        die(f"{out} exists — pass --force to overwrite it, or -o some other path")
    return out


def cmd_patch(args) -> None:
    path = Path(args.file)
    check_workbook(path)
    edits = load_json(args.edits, "edits")
    if not isinstance(edits, list):
        die(f"{args.edits}: expected a list of edits")
    out = check_out(path, args)
    wb = load_workbook(path, keep_vba=path.suffix.lower() == ".xlsm")
    before = inventory(wb)
    formulas = 0
    for i, e in enumerate(edits, start=1):
        if not isinstance(e, dict):
            die(f"edit {i}: expected an object, got {type(e).__name__}")
        ws = pick_sheet(wb, e.get("sheet"))
        if not e.get("cell"):
            die(f"edit {i}: 'cell' is required (e.g. \"B7\")")
        cell_ref = check_cell_ref(e["cell"], f"edit {i}")
        if "formula" in e and "value" in e:
            die(f"edit {i} ({cell_ref}): give either 'value' or 'formula', not both")
        if "formula" not in e and "value" not in e:
            # Falling through here used to blank the cell, which is a
            # destructive way to interpret a key somebody forgot to type.
            die(
                f"edit {i} ({cell_ref}): needs 'value' or 'formula'. To clear the "
                "cell, say so explicitly with \"value\": null"
            )
        fmt = e.get("format")
        if "formula" in e:
            ws[cell_ref] = e["formula"]
            formulas += 1
        else:
            ws[cell_ref] = coerce(e.get("value"), fmt, f"edit {i} ({cell_ref})")
        nf = number_format(fmt)
        if nf:
            ws[cell_ref].number_format = nf
    if formulas:
        # Excel recalculates on open, so the person sees numbers. Until then the
        # file has none — anything reading it as data gets None.
        wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    report_losses(before, out)
    note = f" ({formulas} formula(s) — recalculated when someone opens the file)" if formulas else ""
    print(f"patched {out}: {len(edits)} cell{'' if len(edits) == 1 else 's'}{note}")


def column_formats(ws, upto_row: int, limit: int = 50) -> "list[str]":
    """Per column, the nearest meaningful number format at or above `upto_row`.

    Reading the formats off a single row is wrong whenever that row is not
    representative, and the row `append` lands under is usually the least
    representative one in the sheet: a totals row carries the currency format
    on its numeric columns but plain General on the label column, so a date
    appended under it would inherit General and be stored as text. Walking up
    per column until something says what the column holds fixes that without
    needing to know which row is the total.
    """
    formats = []
    for c in range(1, ws.max_column + 1):
        found = "General"
        for r in range(upto_row, max(0, upto_row - limit), -1):
            cell = ws.cell(row=r, column=c)
            if cell.number_format and cell.number_format != "General":
                found = cell.number_format
                break
            # A real value under General means the column genuinely is General;
            # keep looking only past cells that are empty as well as unformatted.
            if cell.value is not None and not looks_like_totals(ws, r):
                break
        formats.append(found)
    return formats


def last_data_row(ws) -> int:
    """The last row that actually holds a value.

    `ws.max_row` counts formatted-but-empty rows, so a sheet somebody styled to
    row 5000 reports 5000 and an append lands 4998 rows under the table —
    outside the autofilter, invisible to every SUM over the data, and reported
    as a success. Styling that outruns the data is what a spreadsheet looks like
    after a column has been formatted or a template cleared, so this is the
    common case rather than the odd one.
    """
    for r in range(ws.max_row, 0, -1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None and str(v).strip() != "":
                return r
    return 0


def looks_like_totals(ws, row: int) -> bool:
    """A bold label in the first column *and* a number somewhere in the row.

    Bold alone catches the title of a report as readily as its totals line,
    and a warning that fires on every titled sheet is a warning people stop
    reading. A total has an arithmetic result next to its label; a title does
    not.
    """
    if row < 1 or row > ws.max_row:
        return False
    first = ws.cell(row=row, column=1)
    if not first.value or not (first.font and first.font.bold):
        return False
    return any(
        isinstance(ws.cell(row=row, column=c).value, (int, float))
        and not isinstance(ws.cell(row=row, column=c).value, bool)
        for c in range(2, ws.max_column + 1)
    )


def cmd_append(args) -> None:
    path = Path(args.file)
    check_workbook(path)
    rows = load_json(args.rows, "rows")
    if not isinstance(rows, list):
        die(f"{args.rows}: expected a list of rows")
    if not rows:
        die(f"{args.rows}: no rows to append")
    out = check_out(path, args)
    wb = load_workbook(path, keep_vba=path.suffix.lower() == ".xlsm")
    before = inventory(wb)
    ws = pick_sheet(wb, args.sheet)
    used = ws.max_row
    last = last_data_row(ws)
    if args.at is not None and not 1 <= args.at <= used + 1:
        die(
            f"--at {args.at} is outside {ws.title!r}, which has rows 1–{used}. "
            f"Use --at 1..{used} to insert, or leave it off to append at the end."
        )
    header = None
    if args.header_row:
        if not 1 <= args.header_row <= used:
            die(f"--header-row {args.header_row} is outside {ws.title!r} (1–{used})")
        header = [c.value for c in ws[args.header_row]]
    formats = column_formats(ws, last)

    if args.at:
        # openpyxl's insert_rows moves cells and nothing else: formulas keep
        # their old references and merged ranges stay where they were. Rather
        # than silently mangling a sheet, refuse the ones where that shows.
        below = [
            c.coordinate
            for row in ws.iter_rows(min_row=args.at)
            for c in row
            if isinstance(c.value, str) and c.value.startswith("=")
        ]
        if below:
            die(
                f"--at {args.at} would shift {len(below)} formula cell(s) "
                f"({', '.join(below[:5])}) whose references openpyxl does not "
                "update. Append at the end instead, or rewrite the sheet."
            )
        # Same story for merged ranges: the cells under a band move down and the
        # band does not, leaving a merge over three empty cells and an unmerged
        # orphan below it. A title band above the insertion point is untouched,
        # so only the ones reaching to it or past it are refused.
        bands = [str(m) for m in ws.merged_cells.ranges if m.max_row >= args.at]
        if bands:
            die(
                f"--at {args.at} would shift {len(bands)} merged range(s) "
                f"({', '.join(bands[:5])}) which openpyxl does not move. "
                "Append at the end instead, or rewrite the sheet."
            )
        # A totals row below the insertion point holds a value, not a formula
        # (see write_sheet), so it is now stale by exactly the rows just added.
        for r in range(args.at, ws.max_row + 1):
            if looks_like_totals(ws, r):
                warn(
                    f"row {r} of {ws.title!r} ({ws.cell(row=r, column=1).value!r}) "
                    "looks like a totals row and holds values, not formulas — it "
                    "does not include the new rows. Recompute it and `patch` it."
                )
                break
        # Take the formats from the row above the insertion point, or from the
        # row being pushed down when inserting at the very top — and take them
        # before the insert, while those rows are still where they were.
        ref_row = args.at - 1 if args.at > 1 else args.at
        formats = column_formats(ws, ref_row)
        ws.insert_rows(args.at, amount=len(rows))
        start = args.at
    else:
        start = last + 1
        # A gap of one is an empty row somebody styled just under the table, and
        # writing into it is what was wanted anyway. A gap of more than that is
        # a formatted-but-empty region, and landing in the middle of it would put
        # the new rows nowhere near the table.
        if used - last > 1:
            warn(
                f"{ws.title!r} reports {used} rows but the last one holding data "
                f"is {last} — everything below that is styled and empty. "
                f"Appending at row {start}, not row {used + 1}."
            )
        # This skill writes its own totals row in bold, and so does everyone
        # else; appending under one puts new data below the sum of the old.
        if looks_like_totals(ws, last):
            warn(
                f"row {last} of {ws.title!r} looks like a totals row "
                f"({ws.cell(row=last, column=1).value!r} is bold). The new rows go "
                f"*below* it and the total will not include them — pass --at {last} "
                "to put them above it instead."
            )

    # What each column holds, read off the formats being copied. Rows arriving
    # from a CSV or a chat message are strings, and a string written into a
    # currency column looks perfectly right in Excel while being invisible to
    # every SUM below it — the failure nobody notices until the report is sent.
    kinds = [kind_of_format(nf) for nf in formats]
    if header:
        blank = [i + 1 for i, h in enumerate(header) if h is None or str(h).strip() == ""]
        if blank:
            die(
                f"row {args.header_row} of {ws.title!r} has no label in column(s) "
                f"{', '.join(get_column_letter(i) for i in blank)}, so object rows "
                "cannot be mapped to them. Pass arrays instead, or --header-row "
                "pointing at the real header."
            )

    for ri, row in enumerate(rows):
        if isinstance(row, dict):
            if not header:
                die("rows given as objects need --header-row to map keys to columns")
            unknown = [k for k in row if k not in header]
            if unknown:
                die(
                    f"row {ri + 1}: {', '.join(repr(k) for k in unknown)} does not "
                    f"match any column in row {args.header_row}. Columns: "
                    f"{', '.join(repr(h) for h in header)}"
                )
            values = [row.get(h) for h in header]
        elif isinstance(row, list):
            if len(row) > ws.max_column:
                warn(
                    f"row {ri + 1} has {len(row)} values but {ws.title!r} is "
                    f"{ws.max_column} columns wide — the extra ones land in "
                    "unlabelled columns past the table"
                )
            values = row
        else:
            die(f"row {ri + 1}: expected an object or an array")
        for ci, value in enumerate(values, start=1):
            kind = kinds[ci - 1] if ci <= len(kinds) else "unknown"
            label = header[ci - 1] if header and ci <= len(header) else get_column_letter(ci)
            value = coerce(
                value, KIND_TO_FORMAT.get(kind), f"row {ri + 1} column {label!r}"
            )
            c = ws.cell(row=start + ri, column=ci, value=value)
            if ci <= len(formats):
                c.number_format = formats[ci - 1]
    if not args.at and ws.auto_filter.ref:
        min_col, min_row, max_col, _ = range_boundaries(ws.auto_filter.ref)
        ws.auto_filter.ref = (
            f"{get_column_letter(min_col)}{min_row}:"
            f"{get_column_letter(max_col)}{last + len(rows)}"
        )
    wb.save(out)
    report_losses(before, out)
    where = f"at row {start}" if args.at else f"after row {last}"
    print(
        f"appended {len(rows)} row{'' if len(rows) == 1 else 's'} to {out} "
        f"({ws.title}, {where}, now {last_data_row(ws)} rows)"
    )


# --------------------------------------------------------------------------- #

def main() -> None:
    p = argparse.ArgumentParser(prog=PROG, description=__doc__.splitlines()[0])
    sub = p.add_subparsers(dest="cmd", required=True)

    p.add_argument(
        "--traceback",
        action="store_true",
        help="show the full Python trace instead of one line (for debugging this script)",
    )

    s = sub.add_parser("info", help="structure of a workbook or csv — always the first move")
    s.add_argument("file")
    s.add_argument("--sheet", help="describe only this sheet")
    s.add_argument("--preview", type=int, default=8, help="rows to show per sheet (default 8)")
    s.add_argument("--max-cols", type=int, default=25, help="columns to describe (default 25)")
    s.add_argument("--cell-width", type=int, default=40, help="clip preview cells (default 40)")
    s.add_argument("--encoding", help="csv only: the encoding, instead of sniffing for one")
    s.add_argument("--delimiter", help="csv only: the delimiter, instead of sniffing for one")

    s = sub.add_parser("read", help="a bounded range, as markdown/csv/tsv/json")
    s.add_argument("file")
    s.add_argument("--sheet")
    s.add_argument("--range", help="A1 notation, e.g. A1:H50")
    s.add_argument("--format", choices=("md", "csv", "tsv", "json"), default="md")
    s.add_argument("--max-rows", type=int, default=50)
    s.add_argument("--max-cols", type=int, default=30)
    s.add_argument("--max-bytes", type=int, default=60000, help="cap on rendered output (default 60000)")
    s.add_argument("--formulas", action="store_true", help="formula text instead of values")
    s.add_argument("--encoding", help="csv only: the encoding, instead of sniffing for one")
    s.add_argument("--delimiter", help="csv only: the delimiter, instead of sniffing for one")

    s = sub.add_parser("to-csv", help="dump a whole sheet to a file on disk, not to the reply")
    s.add_argument("file")
    s.add_argument("--sheet")
    s.add_argument("-o", "--out")
    s.add_argument("--delimiter", default=",")
    s.add_argument("--force", action="store_true", help="overwrite an existing file")

    s = sub.add_parser("write", help="create a workbook from a json spec")
    s.add_argument("out")
    s.add_argument("--from", dest="spec", required=True, metavar="SPEC.JSON")
    s.add_argument("--force", action="store_true", help="overwrite an existing file")

    s = sub.add_parser("patch", help="set individual cells in an existing workbook")
    s.add_argument("file")
    s.add_argument("--from", dest="edits", required=True, metavar="EDITS.JSON")
    s.add_argument("-o", "--out", help="write elsewhere instead of in place")
    s.add_argument("--force", action="store_true", help="let -o overwrite an existing file")

    s = sub.add_parser("append", help="add rows to the end of a sheet")
    s.add_argument("file")
    s.add_argument("--from", dest="rows", required=True, metavar="ROWS.JSON")
    s.add_argument("--sheet")
    s.add_argument("--header-row", type=int, help="row holding the column names, for object rows")
    s.add_argument("--at", type=int, metavar="ROW", help="insert at this row instead of at the end")
    s.add_argument("-o", "--out", help="write elsewhere instead of in place")
    s.add_argument("--force", action="store_true", help="let -o overwrite an existing file")

    args = p.parse_args()
    if args.cmd == "info":
        path = check_file(Path(args.file))
        if path.suffix.lower() in (".csv", ".tsv", ".txt"):
            info_csv(path, args.preview, args.encoding, args.delimiter, args.cell_width)
        else:
            info_workbook(path, args.preview, args.sheet, args.max_cols, args.cell_width)
    elif args.cmd == "read":
        cmd_read(args)
    elif args.cmd == "to-csv":
        cmd_to_csv(args)
    elif args.cmd == "write":
        cmd_write(args)
    elif args.cmd == "patch":
        cmd_patch(args)
    elif args.cmd == "append":
        cmd_append(args)


def cli() -> None:
    """Guarantee the one-line failure the callers are told to expect.

    Everything foreseeable is validated up front and reported by die(). This
    catches what is left — an openpyxl edge, a corrupt file, a bug here — and
    still says one line, because the caller is usually an agent whose only
    output channel is a reply to a person. --traceback restores the full trace
    for anyone debugging this script.
    """
    # Pulled out of argv rather than left to the subparsers, so that it works
    # in the position people actually type it — after the subcommand, next to
    # the call that is misbehaving.
    trace = "--traceback" in sys.argv
    sys.argv = [a for a in sys.argv if a != "--traceback"]
    try:
        main()
    except SystemExit:
        raise
    except KeyboardInterrupt:
        die("interrupted")
    except Exception as e:  # noqa: BLE001 — deliberate boundary, see docstring
        if trace:
            raise
        kind = type(e).__name__
        die(f"{kind}: {e} (run again with --traceback for the full trace)")


if __name__ == "__main__":
    cli()
