# Fan Factory Test Report Batch Generator (Localhost Package)

Generates 100–500+ fan sample columns in the **Golden Touch Exports** Factory Test Report `.xlsx` layout from a single fan reading with realistic minor lab variations and live Excel formulas.

## Quick Start on Ubuntu / Linux Localhost

### Option 1: Instant One-Command Start
```bash
unzip fan_lab_report_localhost.zip -d fan_lab_report
cd fan_lab_report
chmod +x start.sh
./start.sh
```
Then open **`http://localhost:5000`** (or **`http://localhost:8000`** if using Python's built-in HTTP server) in your browser.

### Option 2: Zero-Dependency Python HTTP Server
Because `index.html` is self-contained, you can serve it immediately without installing any packages:
```bash
python3 -m http.server 8000 --bind 127.0.0.1
```
Open **`http://localhost:8000`** in Chrome/Firefox.

### Option 3: Terminal CLI Batch Generator (Python + OpenPyXL)
If you want to generate reports directly from the terminal using your exact `template_report.xlsx` file:
```bash
pip install -r requirements.txt
python3 app.py --cli --samples 250 --model "ZARA" --output ZARA_250_Samples.xlsx
```
