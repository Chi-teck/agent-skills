#!/usr/bin/env bash
#
# setup.sh — build the skill's virtualenv from requirements.txt.
#
# Run once per host; the venv is deliberately not committed, requirements.txt
# is. Safe to re-run: it upgrades in place. If this script fails, that is a host
# problem for a person to fix — report it rather than routing around it.

set -euo pipefail

here="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
root="$(cd "$here/.." && pwd)"
venv="$root/.venv"

die() { printf 'setup: %s\n' "$1" >&2; exit 1; }

command -v python3 >/dev/null 2>&1 || die "python3 not found on PATH."

if [ ! -x "$venv/bin/python" ]; then
  # Debian splits venv out of the python3 package, and the error it gives when
  # the module is missing buries the fix in a paragraph. Say it plainly.
  python3 -m venv "$venv" || die \
    "python3 -m venv failed. On Debian the module is a separate package: sudo apt install python3-venv"
fi

"$venv/bin/pip" install --quiet --disable-pip-version-check -r "$root/requirements.txt" \
  || die "pip install failed against $root/requirements.txt"

printf 'setup: %s ready — %s\n' "$venv" \
  "$("$venv/bin/python" -c 'import openpyxl, sys; print(f"openpyxl {openpyxl.__version__} on Python {sys.version.split()[0]}")')"
