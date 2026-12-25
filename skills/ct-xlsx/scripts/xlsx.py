#!/usr/bin/env python3
"""xlsx.py — read, create and update .xlsx workbooks.

Runs on python3 and its openpyxl; with none there is nothing to fall back on.
Written for Python 3.11, the oldest version still worth supporting.

Every subcommand either succeeds or exits non-zero with a single line on stderr
naming what failed — the caller is usually an agent reporting to a person, and
a stack trace is not something to paste into a reply. Pass --traceback to get
the full trace when you are debugging this script itself. Nothing here falls
back quietly: a workbook this cannot read is reported, never guessed at.

Dates come out in ISO form and a total row is labelled `Total`, or as
31.08.2026 and `Итого` on a sheet whose headers are in Cyrillic. Currency
formats for $, € and ₽ are there for a column to ask for. CSV reading sniffs
the delimiter but only ever decodes utf-8 — anything else has to say so with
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
import textwrap
import zipfile
from copy import copy
from pathlib import Path

PROG = "xlsx"

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.formula import Tokenizer
    from openpyxl.formula.translate import Translator
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter, range_boundaries
except ImportError as e:
    sys.exit(
        f"{PROG}: python3 cannot import openpyxl ({e}). It has to be installed on this "
        "machine first, for example as the system package python3-openpyxl."
    )

# ISO dates and a space before the currency sign; CYRILLIC_FORMATS below
# replaces the dates on a sheet in a Cyrillic script. A column may also carry a raw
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
CYRILLIC_FORMATS = {"date": "DD.MM.YYYY", "datetime": "DD.MM.YYYY HH:MM"}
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
DOTTED_DATE_RE = re.compile(r"^(\d\d)\.(\d\d)\.(\d{4})(?=$|[ T])")
# What a person puts around the digits: spaces of any kind, a currency sign.
NUMBER_NOISE_RE = re.compile(r"[\s$€₽]|руб\.?")
TOTAL_RE = re.compile(r"\s*(grand )?total|\s*(итог|всего)", re.I)
# "1 234,50" and the like: text that was meant as a number.
NUMBER_TEXT_RE = re.compile(r"^[-\u2212]?\d[\d\s]*([.,]\d+)?\s*[$€₽%]?$")
# Excel's own restrictions. openpyxl only warns about the length and writes the
# file anyway, which Excel then refuses to open — so check before assigning.
INVALID_SHEET_CHARS = set(r"\/?*[]:")
MAX_SHEET_NAME = 31
MAX_WIDTH = 50

# `write` prints a table of up to this many rows back in full.
SHORT_TABLE = 20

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
    path = Path("stdin" if path_str == "-" else path_str)
    try:
        text = sys.stdin.read() if path_str == "-" else path.read_text(encoding="utf-8")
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
        for row in wsf.iter_rows():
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

        grid = read_grid(wsf, wsv, max_row=rows_n, max_col=shown_cols)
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
            print("  columns        :")
            for ci in range(shown_cols):
                col = [r[ci] for r in body if ci < len(r)]
                kinds: "dict[str, int]" = {}
                for v in col:
                    # A money column with two round amounts and one with kopeks
                    # is one column, not a majority vote between two types.
                    k = "number" if cell_type(v) in ("int", "float") else cell_type(v)
                    kinds[k] = kinds.get(k, 0) + 1
                kinds.pop("empty", None)
                if not kinds:
                    kind = "empty"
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
        for note in number_texts(grid[header_row:], header_row) if header_row is not None else []:
            print(f"  note           : {note}")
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


def number_texts(rows: list, top: int = 0) -> "list[str]":
    """The columns of numbers in which some cells are text, such as "1 234,50".

    `rows` starts with the header, which sits in row `top` + 1 of the sheet. Such
    a cell looks right in Excel and is skipped by every SUM and by most scripts,
    so a total over the column comes out short with nothing to show for it.
    """
    notes = []
    for ci in range(len(rows[0]) if rows else 0):
        col = [(i, r[ci]) for i, r in enumerate(rows[1:], start=top + 2) if r[ci] is not None]
        numbers = sum(isinstance(v, (int, float)) and not isinstance(v, bool) for _, v in col)
        texts = [(i, v) for i, v in col if isinstance(v, str) and NUMBER_TEXT_RE.match(v.strip())]
        if texts and numbers > len(texts):
            i, v = texts[0]
            notes.append(
                f"column {get_column_letter(ci + 1)} {fmt_value(rows[0][ci])!r} holds numbers, but "
                f"{len(texts)} of its {len(col)} cells {'is' if len(texts) == 1 else 'are'} text, "
                f"such as {v!r} in {get_column_letter(ci + 1)}{i}. Convert them before adding up."
            )
    return notes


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
            # Past the end of the sheet there are only empty cells to print.
            max_col = max(min_col, min(max_col, wsf.max_column))
            max_row = max(min_row, min(max_row, wsf.max_row))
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
            return as_markdown(rs, args.cell_width)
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
    # A title above the header would become the header of the dump, and every
    # reader that goes by column names would look for "Date" and not find it.
    top = 0 if args.all else guess_header(rows) or 0
    rows = rows[top:]
    with out.open("w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh, delimiter=args.delimiter, lineterminator="\n")
        for row in rows:
            w.writerow([fmt_value(c, exact=True) for c in row])
    print(
        f"wrote {out} ({len(rows)} rows, {wsf.max_column} cols, utf-8)"
        + (f" from the header in row {top + 1}; --all keeps the {top} above it" if top else "")
    )
    for note in number_texts(rows, top):
        warn(note)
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
    if isinstance(value, str) and value.startswith("=") and fmt != "text":
        return value
    if fmt is not None and fmt not in NUMBER_FORMATS:
        fmt = KIND_TO_FORMAT.get(kind_of_format(fmt))
    if fmt == "text" and not isinstance(value, str):
        # Declaring a text column is how you say "Excel must not treat this as a
        # number". A 16-digit account number left as an int is still stored as
        # one and rounded past the 15th digit on display, which is the whole
        # thing the declaration was there to prevent.
        return str(value)
    if fmt in DATE_FORMATS and isinstance(value, str):
        # Dots mean day first wherever they are used, so 31.08.2026 has one
        # reading. Slashes do not: 05/06/2026 is refused rather than guessed.
        raw = DOTTED_DATE_RE.sub(r"\3-\2-\1", value.strip())
        try:
            if fmt == "time":
                return dt.time.fromisoformat(raw)
            moment = dt.datetime.fromisoformat(raw)
            if fmt == "datetime":
                return moment
            # str() of a datetime ends in 00:00:00. Any other time would be lost.
            if moment.time() == dt.time():
                return moment.date()
            raise ValueError
        except ValueError:
            die(f"{where}: {value!r} is not a {fmt} (expected e.g. 2026-08-31 or 31.08.2026)")
    if fmt in NUMERIC_FORMATS and isinstance(value, str):
        raw = NUMBER_NOISE_RE.sub("", value).replace("\u2212", "-").replace(",", ".")
        # "7%" is what a person writes and what a percent column cannot store:
        # Excel holds the fraction and the format supplies the sign.
        pct = fmt == "percent" and raw.endswith("%")
        if pct:
            raw = raw[:-1]
        try:
            number = float(raw)
        except ValueError:
            die(f"{where}: {value!r} is not a number, and that column holds numbers")
        if fmt == "percent" and not pct and abs(number) >= 1:
            # "7,5" copied from under a "Fee, %" header would be stored as 750 %.
            die(f'{where}: {value!r} is unclear in a percent column: write "{value.strip()} %", or the fraction as a number')
        return number / 100 if pct else number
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


def number_format(fmt: "str | None", cyrillic: bool = False) -> "str | None":
    if fmt is None:
        return None
    if cyrillic and fmt in CYRILLIC_FORMATS:
        return CYRILLIC_FORMATS[fmt]
    return NUMBER_FORMATS.get(fmt, fmt)


def shown_length(cell) -> int:
    """How many characters Excel shows for a cell, thousands and currency included.
    A number wider than its column comes out as ####."""
    v, nf = cell.value, cell.number_format
    kind = kind_of_format(nf)
    if v is None:
        return 0
    if isinstance(v, (dt.datetime, dt.date)):
        return len(nf)
    if isinstance(v, (int, float)) and kind in ("number", "percent"):
        decimals = len(m[1]) if (m := re.search(r"\.([0#]+)", nf)) else 0
        extra = len("".join(re.findall(r'"([^"]*)"', nf)))
        return len(f"{v * 100:.{decimals}f}%" if kind == "percent" else f"{v:,.{decimals}f}") + extra
    return max(len(line) for line in str(v).split("\n"))


def summarize(ws, columns: list, header_at: int, n: int, totals_at: "int | None") -> str:
    """One line per column: what kind of cells it holds, from where to where, and
    the total under it. It answers what the file would be opened again to check.

    A short table follows in full. An agent that quotes rows in its answer and has
    seen only the ends of each column makes up the ones in between.
    """
    def brief(v, exact: bool = False) -> str:
        return fmt_value(round(v, 4 if abs(v) >= 1 else 6) if isinstance(v, float) else v, exact)

    lines = [
        f"{ws.title}: header in row {header_at}, "
        + (f"{n} row{'' if n == 1 else 's'} in {header_at + 1}–{header_at + n}" if n else "no rows")
        + (f", total in row {totals_at}" if totals_at else "")
    ]
    for ci, col in enumerate(columns, start=1):
        values = [ws.cell(row=header_at + 1 + i, column=ci).value for i in range(n)]
        filled = [v for v in values if v is not None]
        kinds = {"number" if cell_type(v) in ("int", "float") else cell_type(v) for v in filled}
        line = f"  {get_column_letter(ci):<2} {col['header']}: {'/'.join(sorted(kinds)) or 'empty'}"
        if filled and len(filled) < n:
            line += f", {n - len(filled)} empty"
        if filled:
            ends = [filled[0], filled[-1]]
            if kinds <= {"number"} or kinds <= {"date"} or kinds <= {"datetime"}:
                line += f", from {brief(min(filled), True)} to {brief(max(filled), True)}"
            else:
                line += f", {clip(fmt_value(ends[0]), 30)} … {clip(fmt_value(ends[1]), 30)}"
        total = ws.cell(row=totals_at, column=ci).value if totals_at and ci > 1 else None
        if total is not None:
            line += f"; total {brief(total)}"
        lines.append(line)
    if 0 < n <= SHORT_TABLE:
        last = totals_at or header_at + n
        rows = ws.iter_rows(min_row=header_at, max_row=last, max_col=len(columns), values_only=True)
        lines.append(as_markdown([[brief(v) for v in row] for row in rows], 40))
    return "\n".join(lines)


def write_sheet(wb, spec: dict, index: int) -> str:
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
    cyrillic = any(re.search("[\u0400-\u04ff]", str(c["header"])) for c in columns)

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
            nf = number_format(formats[ci - 1], cyrillic)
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
            die(f"sheet {name!r}: 'totals' must be an object mapping a column key to \"sum\" or a value")
        # A typo here used to produce a bold totals row with an empty cell under
        # it and exit 0 — a report that looks finished and is missing its total.
        unknown = [k for k in totals if k not in keys]
        if unknown:
            die(
                f"sheet {name!r}: 'totals' names {', '.join(repr(k) for k in unknown)}, "
                f"which is not a column key. Keys here: {', '.join(repr(k) for k in keys)}"
            )
        trow = last_data + 1
        ws.cell(row=trow, column=1, value=spec.get("totals_label") or ("Итого" if cyrillic else "Total")).font = TOTAL_FONT
        for ci, key in enumerate(keys, start=1):
            c = ws.cell(row=trow, column=ci)
            c.border = Border(top=THIN)
            total = totals.get(key)
            if total is None:
                continue
            if total == "sum":
                # A value, not a formula: openpyxl writes formulas with no cached
                # result, so a reader that never opens the file in Excel sees None.
                total = round(sum(
                    v for v in (ws.cell(row=header_at + 1 + i, column=ci).value for i in range(len(rows)))
                    if isinstance(v, (int, float)) and not isinstance(v, bool)
                ), 10)
            c.value = coerce(total, formats[ci - 1], f"sheet {name!r} total of {columns[ci - 1]['header']!r}")
            c.font = TOTAL_FONT
            nf = number_format(formats[ci - 1], cyrillic)
            if nf:
                c.number_format = nf
        last_data = trow

    lines, wrapped = 1, []
    for ci, col in enumerate(columns, start=1):
        header = str(col["header"])
        cells = [ws.cell(row=r, column=ci) for r in range(header_at + 1, last_data + 1)]
        longest = max([shown_length(c) for c in cells], default=0)
        width = col.get("width")
        if width and any(isinstance(c.value, (int, float, dt.date)) for c in cells):
            width = max(width, longest + 2)
        if width is None:
            # A long header over short values wraps instead of stretching the column.
            words = max(len(w) for w in header.split() or [""])
            width = min(max(longest + 2, int(words * 1.15) + 3, min(len(header) + 4, 16)), MAX_WIDTH)
        ws.column_dimensions[get_column_letter(ci)].width = width
        lines = max(lines, len(textwrap.wrap(header, max(int(width) - 3, 1))))
        if longest > width:
            wrapped.append(ci)
    ws.row_dimensions[header_at].height = 15 * lines + 5
    if wrapped:
        for row in ws.iter_rows(min_row=header_at + 1, max_row=last_data):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=c.column in wrapped)

    if spec.get("freeze_header", True):
        ws.freeze_panes = ws.cell(row=header_at + 1, column=1).coordinate
    if spec.get("autofilter", True) and rows:
        ws.auto_filter.ref = (
            f"A{header_at}:{get_column_letter(len(columns))}{header_at + len(rows)}"
        )
    return summarize(ws, columns, header_at, len(rows), last_data if totals else None)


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
    print(f"wrote {out} ({out.stat().st_size} bytes)")
    print("\n".join(written))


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
    changes = []
    totals, cells = {}, {}
    for i, e in enumerate(edits, start=1):
        if not isinstance(e, dict):
            die(f"edit {i}: expected an object, got {type(e).__name__}")
        ws = pick_sheet(wb, e.get("sheet"))
        if not e.get("cell"):
            die(f"edit {i}: 'cell' is required (e.g. \"B7\")")
        cell_ref = check_cell_ref(e["cell"], f"edit {i}")
        old = ws[cell_ref].value
        if ws.title not in totals:
            row = find_total(ws, last_data_row(ws))
            totals[ws.title] = (row, *plain_totals(ws, row)) if row else (0, {}, [])
        cells.setdefault(ws.title, []).append((ws[cell_ref].row, ws[cell_ref].column))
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
        else:
            ws[cell_ref] = coerce(e.get("value"), fmt or ws[cell_ref].number_format, f"edit {i} ({cell_ref})")
        nf = number_format(fmt)
        if nf:
            ws[cell_ref].number_format = nf
        changes.append(f"{ws.title}!{cell_ref} {fmt_value(old) or 'empty'} → {fmt_value(ws[cell_ref].value) or 'empty'}")
    done, left = [], []
    for title, (row, sums, others) in totals.items():
        # A total among the edits themselves stays as given.
        given = {c for r, c in cells[title] if r == row}
        stale = {c for r, c in cells[title] if r < row} - given
        added, unknown = update_totals(wb[title], row, {c: top for c, top in sums.items() if c in stale})
        done += [f"{title}!{a}" for a in added]
        left += [f"{title}!{get_column_letter(c)}{row}" for c in sorted(stale.intersection(others).union(unknown))]
    save(wb, out, before)
    print(f"patched {out}: {'; '.join(changes)}")
    report_totals(done, left)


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
    """A label in the first column that is bold or says "total", and a number or a
    formula somewhere beside it. Bold alone would catch the title of a report."""
    if row < 1 or row > ws.max_row:
        return False
    first = ws.cell(row=row, column=1)
    if not isinstance(first.value, str) or not (first.font.bold or TOTAL_RE.match(first.value)):
        return False
    rest = [ws.cell(row=row, column=c).value for c in range(2, ws.max_column + 1)]
    return any(cell_type(v) in ("int", "float", "formula") for v in rest)


REF_RE = re.compile(r"(\$?[A-Za-z]{1,3}\$?)(\d+)")


def shift_ref(ref: str, at: int, n: int) -> str:
    """A reference after `n` rows were put in at row `at`. A range that ended right
    above them takes them in, as a total over the rows above it has to."""
    rows = [int(r) for _, r in REF_RE.findall(ref)]
    grows = len(rows) == 2 and rows[0] < rows[1] == at - 1
    seen = iter(range(len(rows)))

    def move(m):
        row, last = int(m[2]), next(seen) == 1
        return m[1] + str(row + n if row >= at or (last and grows) else row)

    return REF_RE.sub(move, ref)


def shift_formula(text: str, home: str, sheet: str, at: int, n: int) -> str:
    """The same for every reference to `sheet` in a formula on sheet `home`."""
    tokens = Tokenizer(text if text.startswith("=") else "=" + text)
    for t in tokens.items:
        if t.type == "OPERAND" and t.subtype == "RANGE":
            prefix, sep, ref = t.value.rpartition("!")
            if (prefix.strip("'").replace("''", "'") if sep else home) == sheet:
                t.value = prefix + sep + shift_ref(ref, at, n)
    return ("=" if text.startswith("=") else "") + "".join(t.value for t in tokens.items)


def insert_rows(wb, ws, at: int, n: int) -> None:
    """Put `n` empty rows in at row `at`, and move along all that points below it.

    openpyxl's own insert_rows moves the cells and nothing else, so a total keeps
    adding up the old rows and a summary on another sheet reads the wrong one.
    """
    ws.insert_rows(at, amount=n)
    here = ws.title
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and c.data_type == "f":
                    c.value = shift_formula(c.value, sheet.title, here, at, n)
        for chart in getattr(sheet, "_charts", []):
            for series in chart.series:
                for source in (series.val, series.cat, series.tx, getattr(series, "xVal", None), getattr(series, "yVal", None)):
                    for ref in (getattr(source, "numRef", None), getattr(source, "strRef", None)):
                        if ref is not None and ref.f:
                            ref.f = shift_formula(ref.f, sheet.title, here, at, n)
    for scope in [wb, *wb.worksheets]:
        for name in scope.defined_names.values():
            name.attr_text = shift_formula(name.attr_text, "", here, at, n)
    for band in list(ws.merged_cells.ranges):
        if band.min_row >= at:
            band.shift(row_shift=n)
    for rule in ws.data_validations.dataValidation:
        rule.sqref = type(rule.sqref)(" ".join(shift_ref(str(r), at, n) for r in rule.sqref.ranges))
    rules, ws.conditional_formatting = ws.conditional_formatting, ConditionalFormattingList()
    for area in rules:
        for rule in area.rules:
            rule.formula = [shift_formula(f, here, here, at, n) for f in rule.formula]
            ws.conditional_formatting.add(" ".join(shift_ref(str(r), at, n) for r in area.sqref.ranges), rule)
    for table in ws.tables.values():
        table.ref = shift_ref(table.ref, at, n)
        if table.autoFilter:
            table.autoFilter.ref = shift_ref(table.autoFilter.ref, at, n)
    if ws.auto_filter.ref:
        ws.auto_filter.ref = shift_ref(ws.auto_filter.ref, at, n)
    if ws.print_area:
        ws.print_area = shift_ref(ws.print_area.rpartition("!")[2], at, n)
    heights = {r: d.height for r, d in ws.row_dimensions.items() if d.height}
    for r in heights:
        ws.row_dimensions[r].height = None
    for r, height in heights.items():
        ws.row_dimensions[r + n if r >= at else r].height = height


def find_total(ws, last: int, above: int = 0) -> "int | None":
    """The lowest total row between `above` and `last`."""
    return next((r for r in range(last, above, -1) if looks_like_totals(ws, r)), None)


def plain_totals(ws, row: int) -> "tuple[dict[int, int], list[int]]":
    """The plain numbers in a total row: which are the sum of their column, with the
    row each sum starts in, and which are not. Asked before a change, because
    afterwards an outdated sum and an average look the same."""
    sums, others = {}, []
    for ci in range(2, ws.max_column + 1):
        value = ws.cell(row=row, column=ci).value
        if cell_type(value) not in ("int", "float"):
            continue
        top, added = row, 0
        while top > 1 and not isinstance(v := ws.cell(row=top - 1, column=ci).value, str):
            top -= 1
            added += v if cell_type(v) in ("int", "float") else 0
        if abs(added - value) < 0.005:
            sums[ci] = top
        else:
            others.append(ci)
    return sums, others


def update_totals(ws, row: int, sums: "dict[int, int]") -> "tuple[list[str], list[int]]":
    """Add up the columns `plain_totals` found to be sums again. A column that has
    got a formula since is handed back: its result is not known here."""
    done, left = [], []
    for ci, top in sums.items():
        cell = ws.cell(row=row, column=ci)
        column = [ws.cell(row=r, column=ci).value for r in range(top, row)]
        if any(cell_type(v) == "formula" for v in column):
            left.append(ci)
            continue
        cell.value = round(sum(v for v in column if cell_type(v) in ("int", "float")), 10)
        done.append(f"{cell.coordinate} = {cell.value:g}" if cell.value == int(cell.value) else f"{cell.coordinate} = {cell.value}")
    return done, left


def report_totals(done: "list[str]", left: "list[str]") -> None:
    """Only the author of a total that is no sum, such as an average, knows what it means."""
    if done:
        print(f"  totals added up anew: {', '.join(done)}")
    if left:
        warn(f"{', '.join(left)} in the total row is a plain number that this could not add up again; check it")


def save(wb, out: Path, before: "dict[str, int]") -> None:
    """openpyxl stores no results for formulas, so have Excel work them out on open."""
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    report_losses(before, out)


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
    last = last_data_row(ws)
    if args.at is not None and not 1 < args.at <= last + 1:
        die(f"--at {args.at} is outside the data of {ws.title!r}: rows can go in at 2–{last + 1}")
    if args.header_row and not 1 <= args.header_row <= last:
        die(f"--header-row {args.header_row} is outside {ws.title!r} (1–{last})")
    header_row = args.header_row
    if not header_row:
        guess = guess_header([[c.value for c in row] for row in ws.iter_rows(max_row=15)])
        header_row = guess + 1 if guess is not None else None
    header = [c.value for c in ws[header_row]] if header_row else []

    # New rows belong above the total. Anything may follow it, such as a signature.
    total = find_total(ws, last, header_row or 0)
    start = args.at or total or last + 1
    model = start - 1 if start - 1 > (header_row or 0) else None
    formats = column_formats(ws, start - 1)

    # What each column holds, read off the formats being copied. Rows arriving
    # from a CSV or a chat message are strings, and a string written into a
    # currency column looks perfectly right in Excel while being invisible to
    # every SUM below it — the failure nobody notices until the report is sent.
    grid = []
    for ri, row in enumerate(rows, start=1):
        if isinstance(row, dict):
            if not header:
                die("rows given as objects need a header; name its row with --header-row")
            unknown = [k for k in row if k not in header]
            if unknown:
                die(
                    f"row {ri}: {', '.join(repr(k) for k in unknown)} does not match any column "
                    f"in row {header_row}. Columns: {', '.join(repr(h) for h in header if h)}"
                )
            row = [row.get(h) if h else None for h in header]
        elif not isinstance(row, list):
            die(f"row {ri}: expected an object or an array")
        elif len(row) > ws.max_column:
            die(f"row {ri}: {len(row)} values, but {ws.title!r} is {ws.max_column} columns wide")
        grid.append([
            coerce(v, formats[ci], f"row {ri} column {header[ci] if ci < len(header) and header[ci] else get_column_letter(ci + 1)!r}")
            for ci, v in enumerate(row)
        ])

    covered = total is not None and start <= total
    sums, others = plain_totals(ws, total) if covered else ({}, [])
    insert_rows(wb, ws, start, len(grid))
    by_formula = set()
    for ri, row in enumerate(grid):
        for ci in range(1, ws.max_column + 1):
            c = ws.cell(row=start + ri, column=ci)
            if model:
                above = ws.cell(row=model, column=ci)
                c._style = copy(above._style)
                if ci > len(row) or row[ci - 1] is None:
                    if above.data_type == "f" and isinstance(above.value, str):
                        c.value = Translator(above.value, above.coordinate).translate_formula(c.coordinate)
                        by_formula.add(get_column_letter(ci))
            if ci <= len(row) and row[ci - 1] is not None:
                c.value = row[ci - 1]
            if c.number_format == "General":
                c.number_format = formats[ci - 1]
        if model and ws.row_dimensions[model].height:
            ws.row_dimensions[start + ri].height = ws.row_dimensions[model].height
    done, left = update_totals(ws, total + len(grid), sums) if covered else ([], [])
    save(wb, out, before)

    end = start + len(grid) - 1
    print(
        f"added {len(grid)} row{'' if len(grid) == 1 else 's'} to {out}: {ws.title}, "
        f"{start}–{end}" + (f", above the total in row {total + len(grid)}" if covered else "")
    )
    if by_formula:
        print(f"  filled by the formula of the row above: column {', '.join(sorted(by_formula))}")
    report_totals(done, [f"{get_column_letter(ci)}{total + len(grid)}" for ci in sorted(others + left)])
    print("  formulas, filters, rules and lists that covered the rows above now cover these too")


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
    s.add_argument("--cell-width", type=int, help="md only: clip long cells")
    s.add_argument("--formulas", action="store_true", help="formula text instead of values")
    s.add_argument("--encoding", help="csv only: the encoding, instead of sniffing for one")
    s.add_argument("--delimiter", help="csv only: the delimiter, instead of sniffing for one")

    s = sub.add_parser("to-csv", help="dump a whole sheet to a file on disk, not to the reply")
    s.add_argument("file")
    s.add_argument("--sheet")
    s.add_argument("-o", "--out")
    s.add_argument("--delimiter", default=",")
    s.add_argument("--all", action="store_true", help="keep the rows above the header too")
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

    s = sub.add_parser("append", help="add rows to a table, above its total row")
    s.add_argument("file")
    s.add_argument("--from", dest="rows", required=True, metavar="ROWS.JSON")
    s.add_argument("--sheet")
    s.add_argument("--header-row", type=int, help="the row with the column names, when the guess is wrong")
    s.add_argument("--at", type=int, metavar="ROW", help="put the rows in here instead")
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
