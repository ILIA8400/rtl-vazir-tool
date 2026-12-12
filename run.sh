#!/usr/bin/env bash
# RTL and Vazir tool launcher (Linux / macOS)
cd "$(dirname "$0")" || exit 1

PY=""
for c in python3 python; do
  command -v "$c" >/dev/null 2>&1 && PY="$c" && break
done
if [ -z "$PY" ]; then
  echo "Python not found. Please install Python 3 first."
  exit 1
fi

"$PY" -c 'import lxml' >/dev/null 2>&1 || "$PY" -m pip install --user lxml
exec "$PY" "$(pwd)/rtl_tool.py" "$@"
