#!/usr/bin/env python3
"""
Zero-Dependency Localhost Web Server + Optional CLI Generator for Fanzart / Golden Touch Exports.
Run web server (NO pip packages required):
    python3 app.py --port 5000
Or run CLI batch generator (requires openpyxl):
    python3 app.py --cli --model "LOOP 52" --samples 200 --output LOOP_52_200.xlsx
"""
import argparse
import copy
import http.server
import json
import os
import pathlib
import random
import socketserver

BASE_DIR = pathlib.Path(__file__).resolve().parent
DEFAULT_TEMPLATE = BASE_DIR / "template_report.xlsx"
FAN_DB_PATH = BASE_DIR / "fan_database.json"

# 8:00 AM to 8:00 PM with 2-hour gap (6 slots)
HEATING_SLOTS_12H = [
    ("08:00:00", "10:00:00"),
    ("10:00:00", "12:00:00"),
    ("12:00:00", "02:00:00"),
    ("02:00:00", "04:00:00"),
    ("04:00:00", "06:00:00"),
    ("06:00:00", "08:00:00"),
]

VARIATION_RULES = {
    12: ("num", 0.004, 3, None),
    13: ("num", 0.45, 2, None),
    14: ("num", 0.005, 3, None),
    15: ("num", 0.02, 2, None),
    17: ("num", 3.0, 1, None),
    21: ("mirror", 0.001, 3, 12),
    22: ("mirror", 0.10, 2, 13),
    23: ("mirror", 0.001, 3, 14),
    24: ("mirror", 0.01, 2, 15),
    26: ("mirror", 1.0, 1, 17),
    29: ("num", 0.004, 3, None),
    30: ("num", 0.004, 3, None),
    31: ("num", 0.003, 3, None),
    45: ("num", 0.3, 1, None),
    46: ("temp_final", 0.2, 1, 45),
    48: ("num", 0.3, 1, None),
    49: ("temp_final", 0.4, 1, 48),
    51: ("num", 0.2, 1, None),
    52: ("temp_final", 0.1, 1, 51),
    54: ("num", 0.2, 1, None),
    55: ("temp_final", 0.1, 1, 54),
    58: ("num", 0.08, 2, None),
    59: ("num", 0.015, 3, None),
    65: ("mirror", 0.02, 2, 58),
    66: ("mirror", 0.004, 3, 59),
}


def run_server(port: int = 5000):
    os.chdir(str(BASE_DIR))
    handler = http.server.SimpleHTTPRequestHandler
    socketserver.TCPServer.allow_reuse_address = True
    with socketserver.TCPServer(("127.0.0.1", port), handler) as httpd:
        print("============================================================")
        print(f" Fan Lab Report Generator running at: http://127.0.0.1:{port}")
        print(" (52 Tested Models + 123 AC/DC Catalog loaded in browser)")
        print(" Press Ctrl+C to stop.")
        print("============================================================")
        httpd.serve_forever()


def run_cli(model_name: str, sample_count: int, seed: int, output_file: str):
    import openpyxl
    from openpyxl.utils import get_column_letter

    db = json.loads(FAN_DB_PATH.read_text(encoding="utf-8"))
    u = (model_name or "ZARA").strip().upper()
    entry = db["testedModels"].get(u)
    fan_type = "AC"
    if entry:
        fan_type = entry["fanType"]
        model_name = entry["name"]
    elif u in db["acDcCatalog"]:
        fan_type = db["acDcCatalog"][u]["type"]
        model_name = db["acDcCatalog"][u]["name"]

    is_dc = (fan_type == "DC")
    wb = openpyxl.load_workbook(str(DEFAULT_TEMPLATE), data_only=False)
    ws = wb.active
    rng = random.Random(seed)

    ws.cell(5, 4).value = model_name

    last_col = max(17, 4 + sample_count)
    existing_merges = {str(r) for r in ws.merged_cells.ranges}
    for rng_str in ["A1:Q1", "A2:Q2", "A3:Q3", "E8:Q8"]:
        if rng_str in existing_merges:
            ws.unmerge_cells(rng_str)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)
    if sample_count > 1:
        ws.merge_cells(start_row=8, start_column=5, end_row=8, end_column=4 + sample_count)

    base_vals = {}
    for r in range(10, 72):
        if entry and str(r) in entry["readings"]:
            base_vals[r] = entry["readings"][str(r)]
        else:
            base_vals[r] = ws.cell(r, 5).value
    base_vals[10] = "Satisfied"

    for s_idx in range(sample_count):
        col = 5 + s_idx
        col_let = get_column_letter(col)
        ws.column_dimensions[col_let].width = 13.5

        for hdr_r in (8, 9):
            src_c = ws.cell(hdr_r, 5)
            dst_c = ws.cell(hdr_r, col)
            if src_c.has_style:
                dst_c.font = copy.copy(src_c.font)
                dst_c.fill = copy.copy(src_c.fill)
                dst_c.border = copy.copy(src_c.border)
                dst_c.alignment = copy.copy(src_c.alignment)
        ws.cell(9, col).value = f"Sample {s_idx + 1}"

        is_base = (s_idx == 0)
        col_cache = {}
        slot_start, slot_end = HEATING_SLOTS_12H[s_idx % len(HEATING_SLOTS_12H)]
        es_ma = base_vals.get(35, 0) if is_base else (0.01 if rng.random() < 0.08 else 0)

        for r in range(10, 72):
            src_cell = ws.cell(r, 5)
            dst_cell = ws.cell(r, col)
            if src_cell.has_style:
                dst_cell.font = copy.copy(src_cell.font)
                dst_cell.fill = copy.copy(src_cell.fill)
                dst_cell.border = copy.copy(src_cell.border)
                dst_cell.alignment = copy.copy(src_cell.alignment)
                dst_cell.number_format = src_cell.number_format

            if is_dc and r >= 58:
                dst_cell.value = "Not Applicable"
                continue

            # Heating 8 AM - 8 PM with 2hr gap
            if r == 43:
                dst_cell.value = slot_start
                continue
            if r == 44:
                dst_cell.value = slot_end
                continue

            # Electric Strength Current (mA): Mostly 0 (~92%), Rare 0.01 (~8%)
            if r in (35, 39):
                dst_cell.value = es_ma
                continue

            # Provision for Earthing / Earth Continuity Supply Voltage (V): 21 to 24 V
            if r == 60:
                sup_v = max(21, min(24, int(round(float(base_vals.get(60, 23)))))) if is_base else rng.randint(21, 24)
                dst_cell.value = sup_v
                col_cache[60] = sup_v
                continue
            if r == 67:
                dst_cell.value = col_cache.get(60, 23)
                continue

            raw_base = base_vals[r]
            if r not in (32, 33, 47, 50, 53, 56, 62, 63, 69, 70) and (raw_base is None or raw_base == ""):
                dst_cell.value = None
                continue
            # Leakage Current: (Peak Voltage [Row 29] * Neutral Voltage [Row 30]) / 500
            if r == 32:
                dst_cell.value = f'=IF(OR({col_let}29="",{col_let}30=""),"",({col_let}29*{col_let}30) & " / 500")'
                continue
            if r == 33:
                dst_cell.value = f'=IF(OR({col_let}29="",{col_let}30=""),"",({col_let}29*{col_let}30)/500)'
                continue
            if r in (47, 50, 53, 56):
                r_init, r_fin = r - 2, r - 1
                dst_cell.value = f'=IF(OR({col_let}{r_init}="",{col_let}{r_fin}=""),"",{col_let}{r_fin}-{col_let}{r_init})'
                continue
            if r in (62, 69):
                r_a, r_v = (58, 59) if r == 62 else (65, 66)
                dst_cell.value = f'=IF(OR({col_let}{r_a}="",{col_let}{r_v}=""),"",IF({col_let}{r_a}=0,"",{col_let}{r_v}/{col_let}{r_a}))'
                continue
            if r in (63, 70):
                r_res = r - 1
                dst_cell.value = f'=IF({col_let}{r_res}="","",IF({col_let}{r_res}<=0.1,"OK","NOT OK"))'
                continue

            if is_base or r not in VARIATION_RULES:
                dst_cell.value = raw_base
                col_cache[r] = raw_base
                continue

            kind, delta, dec, ref_row = VARIATION_RULES[r]
            bell = (rng.random() + rng.random() + rng.random() - 1.5) / 1.5

            if kind == "num":
                b_val = float(raw_base)
                val = round(b_val + bell * delta, dec)
                if dec == 0:
                    val = int(round(val))
                if r in (14, 23):
                    val = min(0.999, max(0.60, val))
                if r in (59, 66):
                    cur_val = float(col_cache.get(58 if r == 59 else 65, 5.82))
                    val = min(val, round(cur_val * 0.096, 3))
                dst_cell.value = val
                col_cache[r] = val
            elif kind == "mirror":
                ref_val = float(col_cache.get(ref_row, raw_base))
                val = round(ref_val + bell * delta, dec)
                if dec == 0:
                    val = int(round(val))
                dst_cell.value = val
                col_cache[r] = val
            elif kind == "temp_final":
                b_init = float(base_vals[ref_row])
                b_fin = float(raw_base)
                base_rise = max(0.1, round(b_fin - b_init, 1))
                actual_init = float(col_cache[ref_row])
                new_rise = max(0.1, round(base_rise + bell * delta, dec))
                val = round(actual_init + new_rise, dec)
                dst_cell.value = val
                col_cache[r] = val

    wb.save(output_file)
    print(f"[OK] Generated {sample_count} samples for '{model_name}' ({fan_type} Fan) -> {output_file}")


def main():
    parser = argparse.ArgumentParser(description="Fan Factory Test Report Generator (Web + CLI)")
    parser.add_argument("--cli", action="store_true", help="Run in terminal CLI mode")
    parser.add_argument("--model", type=str, default="ZARA", help="Fan model name (e.g. 'LOOP 52', 'ARIZONA', 'ATOM')")
    parser.add_argument("--samples", type=int, default=100, help="Number of samples (e.g. 100-500)")
    parser.add_argument("--seed", type=int, default=202611, help="Random seed")
    parser.add_argument("--output", type=str, default="Factory_Test_Report_Output.xlsx", help="Output .xlsx path")
    parser.add_argument("--port", type=int, default=5000, help="Port for localhost web server (default: 5000)")
    args = parser.parse_args()

    if args.cli:
        run_cli(args.model, args.samples, args.seed, args.output)
    else:
        run_server(args.port)


if __name__ == "__main__":
    main()
