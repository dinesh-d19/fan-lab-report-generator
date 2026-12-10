#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"

echo "======================================================"
echo " Golden Touch Exports - Fan Lab Report Generator"
echo "======================================================"

if python3 -c "import flask, openpyxl" >/dev/null 2>&1; then
    echo "Starting Flask + OpenPyXL server on http://localhost:5000 ..."
    python3 app.py --port 5000
else
    echo "Launching lightweight localhost server on http://localhost:8000 ..."
    echo "(Tip: Run 'pip install -r requirements.txt' if you also want the CLI/Flask tool)"
    python3 -m http.server 8000 --bind 127.0.0.1
fi
