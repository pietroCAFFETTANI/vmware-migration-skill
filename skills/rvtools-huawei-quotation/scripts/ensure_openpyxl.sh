#!/usr/bin/env bash
# Make openpyxl importable and print the PYTHONPATH to use.
# Usage: eval "$(bash ensure_openpyxl.sh <lib_dir>)"   -> exports PYTHONPATH when a local copy was needed
# Tries, in order: already installed · pip install --user · download the pure-Python wheels from PyPI into <lib_dir>.
LIB="${1:-$HOME/.cache/rvtools-quote-pylib}"
if python3 -c "import openpyxl" 2>/dev/null; then echo "# openpyxl already available"; exit 0; fi
if PYTHONPATH="$LIB" python3 -c "import openpyxl" 2>/dev/null; then echo "export PYTHONPATH=\"$LIB\${PYTHONPATH:+:\$PYTHONPATH}\""; exit 0; fi
if python3 -m pip install --user -q openpyxl 2>/dev/null && python3 -c "import openpyxl" 2>/dev/null; then echo "# installed with pip --user"; exit 0; fi
mkdir -p "$LIB"
for pkg in openpyxl et-xmlfile; do
  url=$(curl -sS "https://pypi.org/pypi/$pkg/json" | python3 -c "import json,sys; d=json.load(sys.stdin); print([u['url'] for u in d['urls'] if u['filename'].endswith('-none-any.whl')][0])") || exit 1
  curl -sSL -o "$LIB/$pkg.whl" "$url" && python3 -c "import zipfile,sys; zipfile.ZipFile(sys.argv[1]).extractall(sys.argv[2])" "$LIB/$pkg.whl" "$LIB" || exit 1
done
PYTHONPATH="$LIB" python3 -c "import openpyxl" && echo "export PYTHONPATH=\"$LIB\${PYTHONPATH:+:\$PYTHONPATH}\""
