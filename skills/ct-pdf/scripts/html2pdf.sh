#!/usr/bin/env bash
#
# html2pdf.sh — render a local HTML file to PDF using Chrome headless.
#
# Usage:
#   html2pdf.sh [options] <input.html> [output.pdf]
#
# Options:
#   -p, --preview      also write a PNG preview alongside the PDF
#   -s, --size WxH     preview window size in px (default 1240x1754, ~A4 @ 150dpi)
#   -t, --timeout MS   wait MS for late resources before printing; only needed
#                      when the page pulls a font, an image or JS off the network
#   -h, --help         show this help
#
# Input is a local HTML file — never a URL. Output defaults to the input basename
# + .pdf. Page geometry (A4/Letter, margins) is controlled by @page CSS in the
# HTML, not by this script; see the print CSS reference that ships with this
# skill. Requires google-chrome-stable (no fallback).

set -euo pipefail

preview=0
size="1240x1754"
timeout=""

fail() { printf 'html2pdf: %s\n' "$1" >&2; exit 1; }

usage() {
  # An explicit --help goes to stdout; a usage error goes to stderr.
  local fd=1
  [ "${1:-0}" -eq 0 ] || fd=2
  cat >&"$fd" <<'EOF'
Usage: html2pdf.sh [options] <input.html> [output.pdf]

Options:
  -p, --preview     also write a PNG preview alongside the PDF
  -s, --size WxH    preview window size in px (default 1240x1754, ~A4 @ 150dpi)
  -t, --timeout MS  wait MS for a font, image or script fetched over the network
  -h, --help        show this help

Input is a local HTML file, never a URL.
Output defaults to <input basename>.pdf.
Page geometry (size/margins) lives in @page CSS in the HTML, not here.
EOF
  exit "${1:-0}"
}

# --- parse args ---
args=()
while [ $# -gt 0 ]; do
  case "$1" in
    -p|--preview) preview=1; shift ;;
    -s|--size)    size="${2:?--size needs a WxH value}"; shift 2 ;;
    -t|--timeout) timeout="${2:?--timeout needs a value in ms}"; shift 2 ;;
    -h|--help)    usage 0 ;;
    --)           shift; while [ $# -gt 0 ]; do args+=("$1"); shift; done ;;
    -*)           fail "unknown option: $1 (try --help)" ;;
    *)            args+=("$1"); shift ;;
  esac
done

[ "${#args[@]}" -ge 1 ] || usage 1
input="${args[0]}"

[[ "$size" =~ ^[0-9]+x[0-9]+$ ]] \
  || fail "--size takes WxH in px, e.g. 1240x1754 (got: $size)"
[ -z "$timeout" ] || [[ "$timeout" =~ ^[0-9]+$ ]] \
  || fail "--timeout takes milliseconds, e.g. 4000 (got: $timeout)"

# --- require google-chrome-stable (no fallback) ---
# Checked before anything else touches the input: it is the likeliest failure
# and it deserves this message rather than one from a helper further down.
chrome="google-chrome-stable"
command -v "$chrome" >/dev/null 2>&1 \
  || fail "google-chrome-stable not found on PATH. This skill renders only with google-chrome-stable; install it and retry."

# Input is a local HTML file. A URL is refused here rather than left to Chrome,
# which would happily render a sign-in page or an error page and call it a PDF.
case "$input" in
  http://*|https://*) fail "input must be a local HTML file, not a URL: $input" ;;
esac
[ -f "$input" ] || fail "input not found: $input"
input="$(realpath "$input")"
target="file://$input"
output="${args[1]:-${input%.*}.pdf}"

render_extra=()
[ -z "$timeout" ] || render_extra=(--virtual-time-budget="$timeout")

out_dir="$(dirname "$output")"
[ -d "$out_dir" ] || mkdir -p "$out_dir" || fail "cannot create output directory: $out_dir"

# Isolated profile so a running Chrome instance can't block headless via a lock.
profile="$(mktemp -d)"
error_log="$(mktemp)"
trap 'rm -rf "$profile" "$error_log"' EXIT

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

# --- optional preview PNG ---
png=""
if [ "$preview" -eq 1 ]; then
  png="${output%.*}.png"
  "$chrome" "${common[@]}" "${render_extra[@]}" \
    --screenshot="$png" \
    --window-size="${size/x/,}" \
    --default-background-color=FFFFFFFF \
    "$target" >/dev/null 2>"$error_log" \
    || chrome_failed "Chrome failed to render preview"
fi

# --- report ---
bytes="$(stat -c%s "$output" 2>/dev/null \
  || stat -f%z "$output" 2>/dev/null \
  || wc -c <"$output" | tr -d ' ')"
pages="unknown (install poppler for a count)"
if command -v pdfinfo >/dev/null 2>&1; then
  pages="$(pdfinfo "$output" 2>/dev/null | awk '/^Pages:/{print $2}')"
  [ -n "$pages" ] || pages="unknown"
fi
printf 'wrote %s (%s bytes, %s page(s))\n' "$output" "$bytes" "$pages"
[ -n "$png" ] && printf 'preview %s\n' "$png"
exit 0
