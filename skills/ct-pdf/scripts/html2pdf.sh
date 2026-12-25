#!/usr/bin/env bash
#
# html2pdf.sh — render a local HTML file to PDF using Chrome headless.
#
# Usage:
#   html2pdf.sh [options] <input.html> [output.pdf]
#
# Options:
#   -p, --preview      rasterise the finished PDF, one PNG per page, into the
#                      directory <output>-preview/ as page-1.png, page-2.png, …
#   -r, --dpi N        preview resolution (default 100; A4 ≈ 827x1169 px)
#       --pages N      preview only the first N pages (default: all of them)
#   -t, --timeout MS   wait MS for late resources before printing; applied at
#                      1500 automatically when the HTML links a remote resource
#   -h, --help         show this help
#
# Input is a local .html/.htm/.xhtml file — never a URL, and never a .md or a
# .txt: Chrome picks its parser off the extension and would print those as the
# plain text they are. Output defaults to the input basename + .pdf. Page
# geometry (A4/Letter, margins) is controlled by @page CSS in the HTML, not by
# this script. A page that links ct-pdf:document.css gets the stylesheet that
# ships with this skill; any other page is rendered as it is. Requires
# google-chrome-stable (no fallback), and poppler-utils for --preview alone.

set -euo pipefail

preview=0
dpi=100
pages_cap=0
timeout=""
auto_timeout=""
style_name="ct-pdf:document.css"

fail() { printf 'html2pdf: %s\n' "$1" >&2; exit 1; }

usage() {
  # An explicit --help goes to stdout; a usage error goes to stderr.
  local fd=1
  [ "${1:-0}" -eq 0 ] || fd=2
  cat >&"$fd" <<'EOF'
Usage: html2pdf.sh [options] <input.html> [output.pdf]

Options:
  -p, --preview     one PNG per page of the finished PDF, written to the
                    directory <output>-preview/ as page-1.png, page-2.png, …
  -r, --dpi N       preview resolution (default 100; A4 ≈ 827x1169 px)
      --pages N     preview only the first N pages (default: all of them)
  -t, --timeout MS  wait MS for a font, image or script fetched over the network;
                    applied at 1500 on its own when the HTML links one
  -h, --help        show this help

Input is a local .html/.htm/.xhtml file, never a URL and never a .md.
Output defaults to <input basename>.pdf.
Page geometry (size/margins) lives in @page CSS in the HTML, not here.
A page that links ct-pdf:document.css gets this skill's stylesheet.
EOF
  exit "${1:-0}"
}

# `${path%.*}` cuts at the last dot of the whole path, so an extensionless file
# under a directory with a dot in its name would land one directory up, named
# after the directory. Cut in the basename only.
strip_ext() {
  local base
  base="$(basename "$1")"
  case "$base" in
    *.*) printf '%s/%s' "$(dirname "$1")" "${base%.*}" ;;
    *)   printf '%s' "$1" ;;
  esac
}

# A path as a URL: these three would otherwise end it or be decoded.
file_url() {
  local path="${1//%/%25}"
  path="${path//#/%23}"
  printf 'file://%s' "${path//\?/%3F}"
}

human_size() {
  awk -v b="$1" 'BEGIN {
    if      (b >= 1048576) printf "%.1f MB", b / 1048576
    else if (b >= 1024)    printf "%d KB", b / 1024
    else                   printf "%d bytes", b
  }'
}

# --- parse args ---
args=()
while [ $# -gt 0 ]; do
  case "$1" in
    -p|--preview) preview=1; shift ;;
    -r|--dpi)     dpi="${2:?--dpi needs a resolution}"; shift 2 ;;
    --pages)      pages_cap="${2:?--pages needs a number of pages}"; shift 2 ;;
    -t|--timeout) timeout="${2:?--timeout needs a value in ms}"; shift 2 ;;
    -h|--help)    usage 0 ;;
    --)           shift; while [ $# -gt 0 ]; do args+=("$1"); shift; done ;;
    -*)           fail "unknown option: $1 (try --help)" ;;
    *)            args+=("$1"); shift ;;
  esac
done

[ "${#args[@]}" -ge 1 ] || usage 1
input="${args[0]}"

{ [[ "$dpi" =~ ^[0-9]+$ ]] && [ "$dpi" -gt 0 ]; } \
  || fail "--dpi takes a positive resolution, e.g. 100 (got: $dpi)"
[[ "$pages_cap" =~ ^[0-9]+$ ]] \
  || fail "--pages takes a number of pages, e.g. 4 (got: $pages_cap)"
[ "$pages_cap" -eq 0 ] || [ "$preview" -eq 1 ] \
  || fail "--pages caps the preview pages, so it needs --preview. Add -p, or drop --pages."
[ -z "$timeout" ] || [[ "$timeout" =~ ^[0-9]+$ ]] \
  || fail "--timeout takes milliseconds, e.g. 4000 (got: $timeout)"

# --- require the tools (no fallbacks) ---
# Checked before anything else touches the input: they are the likeliest failure
# and they deserve this message rather than one from a helper further down.
chrome="google-chrome-stable"
command -v "$chrome" >/dev/null 2>&1 \
  || fail "google-chrome-stable not found on PATH. This skill renders only with google-chrome-stable; install it and retry."
[ "$preview" -eq 0 ] || command -v pdftoppm >/dev/null 2>&1 \
  || fail "pdftoppm not found on PATH. The --preview pages come from it: install poppler-utils, or drop --preview."

# Input is a local HTML file. A URL is refused here rather than left to Chrome,
# which would happily render a sign-in page or an error page and call it a PDF.
case "$input" in
  http://*|https://*) fail "input must be a local HTML file, not a URL: $input" ;;
esac
[ -f "$input" ] || fail "input not found: $input"

# Chrome picks its parser off the extension, not the content — a .md, a .txt or
# an extensionless file is rendered as the plain text it is, and the run still
# exits 0. What comes out is a PDF of literal source that looks finished, which
# is this skill's own worst case. So the extension is the check: sniffing the
# bytes would pass a file full of HTML that Chrome is still going to print
# verbatim. Nothing here converts anything into HTML.
case "$(printf '%s' "$input" | tr '[:upper:]' '[:lower:]')" in
  *.html|*.htm|*.xhtml) ;;
  *) fail "input must be a .html, .htm or .xhtml file: $input. Chrome picks its parser off the extension and prints anything else as plain text. If that file is already HTML, rename it; if it is not, convert it first — this renders HTML and nothing else." ;;
esac

input="$(realpath "$input")"
output="${args[1]:-$(strip_ext "$input").pdf}"

# Chrome prints as soon as the document is ready, which is too soon for anything
# still arriving over the network. Spotting the reference beats asking for a
# document-wide audit of every URL; an explicit -t always wins. The pattern is
# deliberately narrow: only the forms that actually fetch something. A plain
# <a href="https://…"> fetches nothing and must not trigger the wait, and a bare
# https?:// would also match an inline SVG's xmlns.
remote_ref="(src|srcset)[[:space:]]*=[[:space:]]*[\"']?https?://"
remote_ref+="|<link[^>]*[[:space:]]href[[:space:]]*=[[:space:]]*[\"']?https?://"
remote_ref+="|url\\([[:space:]]*[\"']?https?://"
remote_ref+="|@import[[:space:]]+[\"']https?://"
if [ -z "$timeout" ] && grep -qiE "$remote_ref" "$input"; then
  timeout=1500
  auto_timeout=1
fi

render_extra=()
[ -z "$timeout" ] || render_extra=(--virtual-time-budget="$timeout")

out_dir="$(dirname "$output")"
[ -d "$out_dir" ] || mkdir -p "$out_dir" || fail "cannot create output directory: $out_dir"

# Isolated profile so a running Chrome instance can't block headless via a lock.
profile="$(mktemp -d)"
error_log="$(mktemp)"
styled=""
trap 'rm -rf "$profile" "$error_log" ${styled:+"$styled"}' EXIT

# A page links the skill's stylesheet by a name rather than by a path, which the
# writer would have to work out. The name becomes the path in a copy, made
# beside the page so that its relative images and links still resolve.
source_page="$input"
if grep -qF "$style_name" "$input"; then
  style="$(dirname "$(dirname "$(realpath "${BASH_SOURCE[0]}")")")/assets/document.css"
  [ -f "$style" ] || fail "the skill's own stylesheet is missing: $style"
  styled="$(dirname "$input")/.html2pdf-$$.html"
  page="$(<"$input")"
  printf '%s\n' "${page//"$style_name"/"$(file_url "$style")"}" 2>/dev/null >"$styled" \
    || fail "cannot write beside the input, which a page with this stylesheet needs: $(dirname "$input")"
  source_page="$styled"
fi
target="$(file_url "$source_page")"

common=(--headless --disable-gpu --user-data-dir="$profile")

# Chrome's own message is the only thing that says *why* it failed; keep it.
# It buries that line in font-cache and GPU noise, so pick the last real error,
# drop Chrome's [pid:tid:time:ERROR:file(line)] prefix, and cap the length.
chrome_failed() {
  local detail
  detail="$(grep -aE ':(ERROR|FATAL):' "$error_log" | tail -n 1 || true)"
  [ -n "$detail" ] || detail="$(grep -av '^[[:space:]]*$' "$error_log" | tail -n 1 || true)"
  detail="$(printf '%s' "${detail#*] }" | tr -s '[:space:]' ' ')"
  [ -n "${detail// /}" ] || detail="nothing on stderr"
  [ "${#detail}" -le 300 ] || detail="…${detail: -300}"
  fail "$1: $detail"
}

# --- render PDF ---
"$chrome" "${common[@]}" "${render_extra[@]}" \
  --no-pdf-header-footer \
  --print-to-pdf="$output" \
  "$target" >/dev/null 2>"$error_log" \
  || chrome_failed "Chrome failed to render PDF"
[ -s "$output" ] || chrome_failed "no PDF was written"

# Chrome writes each page's object uncompressed, so the file itself says how many
# there are.
pages="$(grep -aoE '/Type ?/Page\b' "$output" | wc -l | tr -d ' ' || true)"
[ "$pages" -gt 0 ] || fail "found no pages in the PDF that was just written: $output"

# --- optional preview PNGs ---
# One page per file, rasterised from the PDF itself, so the preview and the
# deliverable cannot disagree about margins or where the page breaks land.
previews=()
skipped=0
if [ "$preview" -eq 1 ]; then
  last="$pages"
  if [ "$pages_cap" -gt 0 ] && [ "$pages_cap" -lt "$pages" ]; then
    last="$pages_cap"
    skipped=$((pages - last))
  fi
  # A directory of the pages' own, next to the PDF: nothing of the person's can
  # be overwritten and cleaning up afterwards is one directory. Pages left by an
  # earlier, longer run go first — the zero padding is as wide as the page count,
  # so 12 pages leave page-01…page-12 and a later 9-page run writes page-1…page-9
  # beside them, and the leftovers look like part of this render.
  preview_dir="$(strip_ext "$output")-preview"
  mkdir -p "$preview_dir" || fail "cannot create preview directory: $preview_dir"
  rm -f "$preview_dir"/page-[0-9]*.png
  for ((n = 1; n <= last; n++)); do
    # -singlefile writes exactly <prefix>.png, so the names are ours rather than
    # pdftoppm's, and they can be reported back verbatim.
    shot="$(printf '%s/page-%0*d' "$preview_dir" "${#last}" "$n")"
    pdftoppm -png -r "$dpi" -f "$n" -l "$n" -singlefile "$output" "$shot" \
      || fail "pdftoppm failed on page $n of $output"
    previews+=("$shot.png")
  done
fi

# --- report ---
bytes="$(stat -c%s "$output" 2>/dev/null \
  || stat -f%z "$output" 2>/dev/null \
  || wc -c <"$output" | tr -d ' ')"
printf 'wrote %s (%s, %s page(s))\n' "$output" "$(human_size "$bytes")" "$pages"
[ -z "$auto_timeout" ] || printf 'waited %s ms for a remote resource (override with -t)\n' "$timeout"
if [ "${#previews[@]}" -gt 0 ]; then
  # One per line: a path with a space in it stays one path.
  printf 'preview %s\n' "${previews[@]}"
  [ "$skipped" -eq 0 ] \
    || printf 'preview stopped after page %s; %s more page(s) not rendered (raise --pages)\n' "$last" "$skipped"
fi
exit 0
