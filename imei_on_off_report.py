"""
One script: download IMEI day CSVs from S3 (optional) and build ON/OFF Excel.

Examples:
  python imei_on_off_report.py --imei 860996087595706 --start 2026-11-01 --end 2026-11-30 --profile E3Mani
  python imei_on_off_report.py --imei 860996087595706,860996087587034 --start 2026-11-01 --end 2026-11-30 --profile E3Mani
  python imei_on_off_report.py --vehicles-csv delivered-vehicles-export-35.csv --end 2026-12-20 --profile E3Mani
  export IMEI=860996087595706,860996087587034 START=2026-11-01 END=2026-11-30 AWS_PROFILE=E3Mani
  python imei_on_off_report.py

Rules:
  ON_hours  = ON_packets * 5s / 3600
  OFF_hours = 24 - ON_hours
  packets_total = ON + OFF (OTHER excluded)
  ON_bytes=1450, OFF_bytes=900
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import subprocess
import sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except ImportError:
    print("Install openpyxl: pip install openpyxl")
    sys.exit(1)

ON_BYTES = 1450
OFF_BYTES = 900
DEFAULT_BUCKET = "producation-telemetry-backup"
DEFAULT_PREFIX = "imeis"
IGN_ALIASES = {"ign", "ignition", "ignition_switch", "ignition_key", "igk"}
TS_ALIASES = {"timestamp", "timestamp_ist", "ts", "time", "datetime"}


def parse_day(s: str) -> date:
    return datetime.strptime(s.strip(), "%Y-%m-%d").date()


def daterange(start: date, end: date):
    cur = start
    while cur <= end:
        yield cur
        cur += timedelta(days=1)


def pick_cols(fieldnames: list[str]):
    lower_map = {c.lower().strip(): c for c in fieldnames if c}
    ts_cols = [lower_map[a] for a in TS_ALIASES if a in lower_map]
    ign_cols = [lower_map[a] for a in IGN_ALIASES if a in lower_map]
    for raw in fieldnames:
        if not raw:
            continue
        norm = re.sub(r"[^a-z0-9]+", "_", raw.lower()).strip("_")
        if norm in IGN_ALIASES and raw not in ign_cols:
            ign_cols.append(raw)
        if norm in TS_ALIASES and raw not in ts_cols:
            ts_cols.append(raw)
    return ts_cols, ign_cols


def classify_ign(values: list[str]) -> str:
    vals = [v.strip().lower() for v in values if v and str(v).strip()]
    if not vals:
        return "UNKNOWN"
    if any(v in {"on", "active", "1", "true"} for v in vals):
        return "ON"
    if any(v in {"off", "inactive", "not active", "0", "false", "open"} for v in vals):
        return "OFF"
    return "OTHER"


def sync_s3(bucket: str, prefix: str, imei: str, start: date, end: date, local: Path, profile: str | None):
    local.mkdir(parents=True, exist_ok=True)
    # sync each month into local/YYYY/MM/ so multi-month ranges do not overwrite day files
    months = sorted({(d.year, d.month) for d in daterange(start, end)})
    for year, month in months:
        dest = local / f"{year}" / f"{month:02d}"
        dest.mkdir(parents=True, exist_ok=True)
        s3 = f"s3://{bucket}/{prefix.strip('/')}/{imei}/{year}/{month:02d}/"
        cmd = ["aws", "s3", "sync", s3, str(dest), "--exclude", "*", "--include", "*.csv"]
        if profile:
            cmd.extend(["--profile", profile])
        print("RUN", " ".join(cmd))
        subprocess.check_call(cmd)


def count_day(path: Path) -> tuple[int, int, int]:
    on_n = off_n = other = 0
    with path.open(newline="", encoding="utf-8", errors="replace") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            return 0, 0, 0
        _, ign_cols = pick_cols(list(reader.fieldnames))
        if not ign_cols:
            raise RuntimeError(f"No ignition columns in {path}")
        for row in reader:
            state = classify_ign([(row.get(c) or "").strip() for c in ign_cols])
            if state == "ON":
                on_n += 1
            elif state == "OFF":
                off_n += 1
            else:
                other += 1
    return on_n, off_n, other


def write_excel(imei: str, rows: list[list], out_paths: list[Path]):
    headers = [
        "date",
        "packets_total",
        "ON_packets",
        "OFF_packets",
        "ON_bytes_each",
        "OFF_bytes_each",
        "ON_hours",
        "OFF_hours",
        "total_MB",
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "ON_OFF_HOURS"
    header_fill = PatternFill("solid", fgColor="1F4E79")
    total_fill = PatternFill("solid", fgColor="D9E2F3")
    header_font = Font(color="FFFFFF", bold=True)
    bold = Font(bold=True)
    thin = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin
    # Inputs stay as values. Calculated columns use plain Excel formulas with the actual constants.
    for r_i, row in enumerate(rows, 2):
        ws.cell(r_i, 1, row[0])
        ws.cell(r_i, 3, row[2])  # ON packets
        ws.cell(r_i, 4, row[3])  # OFF packets
        ws.cell(r_i, 2, f"=C{r_i}+D{r_i}")
        ws.cell(r_i, 5, ON_BYTES)
        ws.cell(r_i, 6, OFF_BYTES)
        ws.cell(r_i, 7, f"=ROUND(C{r_i}*5/3600,4)")
        ws.cell(r_i, 8, f"=ROUND(24-G{r_i},4)")
        ws.cell(r_i, 9, f"=ROUND((C{r_i}*E{r_i}+D{r_i}*F{r_i})/(1024*1024),6)")
        for c_i in range(1, 10):
            cell = ws.cell(r_i, c_i)
            cell.border = thin
            if c_i > 1:
                cell.alignment = Alignment(horizontal="center")
        ws.cell(r_i, 7).number_format = "0.0000"
        ws.cell(r_i, 8).number_format = "0.0000"
        ws.cell(r_i, 9).number_format = "0.000000"

    first = 2
    last = len(rows) + 1
    tr = last + 1
    total_formulas = {
        1: "TOTAL",
        2: f"=SUM(B{first}:B{last})",
        3: f"=SUM(C{first}:C{last})",
        4: f"=SUM(D{first}:D{last})",
        5: ON_BYTES,
        6: OFF_BYTES,
        7: f"=SUM(G{first}:G{last})",
        8: f"=SUM(H{first}:H{last})",
        9: f"=SUM(I{first}:I{last})",
    }
    for c_i, val in total_formulas.items():
        cell = ws.cell(tr, c_i, val)
        cell.fill = total_fill
        cell.font = bold
        cell.border = thin
        if c_i > 1:
            cell.alignment = Alignment(horizontal="center")
    ws.cell(tr, 7).number_format = "0.0000"
    ws.cell(tr, 8).number_format = "0.0000"
    ws.cell(tr, 9).number_format = "0.000000"

    for i, w in enumerate([12, 14, 12, 12, 14, 14, 10, 10, 12], 1):
        ws.column_dimensions[chr(64 + i)].width = w

    ws2 = wb.create_sheet("NOTES")
    ws2["A1"] = "IMEI"
    ws2["B1"] = imei
    ws2["A2"] = "packets_total"
    ws2["B2"] = "ON_packets + OFF_packets (OTHER excluded)"
    ws2["A3"] = "ON_hours"
    ws2["B3"] = "ON_packets * ON_interval_sec / 3600"
    ws2["A4"] = "OFF_hours"
    ws2["B4"] = "24 - ON_hours (per day)"
    ws2["A5"] = "ON_interval_sec"
    ws2["B5"] = 5
    ws2["A6"] = "seconds_per_hour"
    ws2["B6"] = 3600
    ws2["A7"] = "hours_per_day"
    ws2["B7"] = 24
    ws2["A8"] = "ON_bytes_each"
    ws2["B8"] = ON_BYTES
    ws2["A9"] = "OFF_bytes_each"
    ws2["B9"] = OFF_BYTES
    ws2["A10"] = "total_MB"
    ws2["B10"] = "(ON_packets * ON_bytes + OFF_packets * OFF_bytes) / (1024*1024)"
    ws2["A12"] = "Example row 2"
    ws2["B12"] = "ON_hours = ROUND(C2*5/3600,4)"
    ws2["A13"] = ""
    ws2["B13"] = "OFF_hours = ROUND(24-G2,4)"
    ws2["A14"] = ""
    ws2["B14"] = "total_MB = ROUND((C2*E2+D2*F2)/(1024*1024),6)"
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 62

    for out in out_paths:
        out.parent.mkdir(parents=True, exist_ok=True)
        wb.save(out)
        print("OK", out)
    print(f"Wrote {len(rows)} day rows with Excel formulas")


def parse_imei_list(raw: str) -> list[str]:
    parts = re.split(r"[,;\s]+", (raw or "").strip())
    return [p for p in parts if p]


def process_one_imei(
    imei: str,
    start: date,
    end: date,
    args: argparse.Namespace,
) -> int:
    base_local = Path(args.local_dir) if args.local_dir else Path(r"C:\Users\Admin\Music\scripts") / f"s3_csv_{imei}"
    # if user passed a shared local-dir for multi-imei, nest per IMEI
    local = base_local / imei if args.local_dir and len(parse_imei_list(args.imei)) > 1 else base_local

    if not args.no_sync:
        try:
            sync_s3(args.bucket, args.prefix, imei, start, end, local, args.profile)
        except subprocess.CalledProcessError as e:
            print(f"[{imei}] S3 sync failed. Fix AWS profile/permissions or use --no-sync.")
            print(e)
            return 1

    rows = []
    for d in daterange(start, end):
        candidates = [
            local / f"{d.year}" / f"{d.month:02d}" / f"{d.day:02d}.csv",
            local / f"{d.isoformat()}.csv",
            local / f"{d.day:02d}.csv",
        ]
        path = next((c for c in candidates if c.exists()), None)
        if not path:
            print(f"[{imei}] {d}: MISSING")
            continue
        on_n, off_n, other = count_day(path)
        on_hrs = round(on_n * 5 / 3600, 4)
        off_hrs = round(max(0.0, 24.0 - on_hrs), 4)
        print(f"[{imei}] {d}: ON={on_n} OFF={off_n} OTHER={other} ON_hrs={on_hrs}")
        rows.append(
            [
                d.isoformat(),
                on_n + off_n,
                on_n,
                off_n,
                ON_BYTES,
                OFF_BYTES,
                on_hrs,
                off_hrs,
                round((on_n * ON_BYTES + off_n * OFF_BYTES) / (1024 * 1024), 6),
            ]
        )

    if not rows:
        print(f"[{imei}] No day files found")
        return 1

    name = f"IMEI_{imei}_{start.strftime('%Y%m%d')}_{end.strftime('%Y%m%d')}_ON_OFF_HOURS_CLEAN.xlsx"
    out_dir = Path(args.out_dir)
    outs = [out_dir / name, Path(r"C:\Users\Admin\Music\scripts") / name]
    desk = Path(r"C:\Users\Admin\OneDrive - E3 Technologies Private Limited\Desktop")
    if desk.exists():
        outs.append(desk / name)
    write_excel(imei, rows, outs)
    return 0


def load_vehicles(path: Path) -> list[dict]:
    out = []
    with path.open(newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            imei = (row.get("imei") or "").strip()
            created = (row.get("created_at") or "").strip()
            if not imei or not created:
                continue
            start = datetime.fromisoformat(created.replace("Z", "+00:00")).date()
            # created_at is UTC; shift to IST date
            ist = datetime.fromisoformat(created.replace("Z", "+00:00")) + timedelta(hours=5, minutes=30)
            start = ist.date()
            out.append(
                {
                    "imei": imei,
                    "registration_number": (row.get("registration_number") or "").strip(),
                    "model_variant": (row.get("model_variant") or "").strip(),
                    "start": start,
                }
            )
    return out


def collect_imei_days(imei: str, start: date, end: date, args: argparse.Namespace) -> tuple[list[dict], list[str]]:
    local = Path(r"C:\Users\Admin\Music\scripts") / f"s3_csv_{imei}"
    moved = Path(r"C:\Users\Admin\Music\scripts\s3_csv") / f"s3_csv_{imei}"
    if not local.exists() and moved.exists():
        local = moved
    if not args.no_sync:
        sync_s3(args.bucket, args.prefix, imei, start, end, local, args.profile)
    found = []
    missing = []
    for d in daterange(start, end):
        candidates = [
            local / f"{d.year}" / f"{d.month:02d}" / f"{d.day:02d}.csv",
            local / f"{d.isoformat()}.csv",
            local / f"{d.day:02d}.csv",
        ]
        path = next((c for c in candidates if c.exists()), None)
        if not path:
            missing.append(d.isoformat())
            continue
        on_n, off_n, other = count_day(path)
        found.append({"date": d, "on": on_n, "off": off_n, "other": other})
    return found, missing


def write_combined(vehicles: list[dict], daily: list[dict], missing: list[dict], end: date, as_of: date, out_paths: list[Path]):
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    def style_header(ws, headers, widths):
        for c, h in enumerate(headers, 1):
            cell = ws.cell(1, c, h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    daily = sorted(daily, key=lambda r: (r["imei"], r["date"]))
    missing = sorted(missing, key=lambda r: (r["imei"], r["date"]))

    # DAILY first. Other sheets use simple SUM of these rows.
    ws_d = wb.active
    ws_d.title = "DAILY"
    d_headers = [
        "imei",
        "date",
        "packets_total",
        "ON_packets",
        "OFF_packets",
        "ON_bytes_each",
        "OFF_bytes_each",
        "ON_hours",
        "OFF_hours",
        "total_MB",
        "registration_number",
        "month",
        "more_than_30_days",
    ]
    style_header(ws_d, d_headers, [18, 12, 14, 12, 12, 14, 14, 12, 12, 12, 18, 10, 18])
    for i, row in enumerate(daily, 2):
        ws_d.cell(i, 1, row["imei"])
        ws_d.cell(i, 2, row["date"])
        ws_d.cell(i, 3, f"=D{i}+E{i}")
        ws_d.cell(i, 4, row["on"])
        ws_d.cell(i, 5, row["off"])
        ws_d.cell(i, 6, ON_BYTES)
        ws_d.cell(i, 7, OFF_BYTES)
        ws_d.cell(i, 8, f"=ROUND(D{i}*5/3600,4)")
        ws_d.cell(i, 9, f"=ROUND(24-H{i},4)")
        ws_d.cell(i, 10, f"=ROUND((D{i}*F{i}+E{i}*G{i})/(1024*1024),6)")
        ws_d.cell(i, 11, row["registration_number"])
        ws_d.cell(i, 12, row["month"])
        ws_d.cell(i, 13, row["more_than_30_days"])
        for c in range(1, 14):
            ws_d.cell(i, c).border = thin
            ws_d.cell(i, c).alignment = Alignment(horizontal="center")
    last_daily = max(2, len(daily) + 1)
    ws_d.auto_filter.ref = f"A1:M{last_daily}"

    daily_imei_rows = {}
    daily_month_rows = {}
    for i, row in enumerate(daily, 2):
        daily_imei_rows.setdefault(row["imei"], [i, i])[1] = i
        daily_month_rows.setdefault((row["imei"], row["month"]), [i, i])[1] = i

    # MONTH
    months = sorted({(r["month"], r["imei"]) for r in daily})
    veh_map = {v["imei"]: v for v in vehicles}
    ws_m = wb.create_sheet("MONTH", 0)
    m_headers = [
        "imei",
        "registration_number",
        "month",
        "days_with_data",
        "packets_total",
        "ON_packets",
        "OFF_packets",
        "ON_hours",
        "OFF_hours",
        "total_MB",
        "more_than_30_days",
    ]
    style_header(ws_m, m_headers, [18, 18, 10, 16, 14, 12, 12, 12, 12, 12, 18])
    month_stats = {}
    for row in daily:
        st = month_stats.setdefault((row["imei"], row["month"]), {"days": 0, "on": 0, "off": 0})
        st["days"] += 1
        st["on"] += row["on"]
        st["off"] += row["off"]
    month_block = {}
    for i, (month, imei) in enumerate(months, 2):
        v = veh_map[imei]
        st = month_stats[(imei, month)]
        ws_m.cell(i, 1, imei)
        ws_m.cell(i, 2, v["registration_number"])
        ws_m.cell(i, 3, month)
        ws_m.cell(i, 4, st["days"])
        ws_m.cell(i, 5, f"=F{i}+G{i}")
        ws_m.cell(i, 6, st["on"])
        ws_m.cell(i, 7, st["off"])
        ws_m.cell(i, 8, f"=ROUND(F{i}*5/3600,4)")
        ws_m.cell(i, 9, f"=ROUND(D{i}*24-H{i},4)")
        ws_m.cell(i, 10, f"=ROUND((F{i}*1450+G{i}*900)/(1024*1024),6)")
        ws_m.cell(i, 11, v["more_than_30_days"])
        month_block.setdefault(month, [i, i])[1] = i
        for c in range(1, 12):
            ws_m.cell(i, c).border = thin
            ws_m.cell(i, c).alignment = Alignment(horizontal="center")
        ws_m.cell(i, 10).number_format = "0.000"
    ws_m.auto_filter.ref = f"A1:K{max(2, len(months)+1)}"
    month_names = sorted(month_block)
    if month_names:
        start_tot = len(months) + 3
        ws_m.cell(start_tot, 1, "MONTH TOTAL")
        ws_m.cell(start_tot, 1).font = Font(bold=True)
        for n, month in enumerate(month_names):
            r = start_tot + 1 + n
            a, b = month_block[month]
            ws_m.cell(r, 1, month)
            ws_m.cell(r, 4, f"=SUM(D{a}:D{b})")
            ws_m.cell(r, 5, f"=SUM(E{a}:E{b})")
            ws_m.cell(r, 6, f"=SUM(F{a}:F{b})")
            ws_m.cell(r, 7, f"=SUM(G{a}:G{b})")
            ws_m.cell(r, 8, f"=SUM(H{a}:H{b})")
            ws_m.cell(r, 9, f"=SUM(I{a}:I{b})")
            ws_m.cell(r, 10, f"=SUM(J{a}:J{b})")
            for c in range(1, 11):
                ws_m.cell(r, c).border = thin
                ws_m.cell(r, c).font = Font(bold=True)
            ws_m.cell(r, 10).number_format = "0.000"
        all_r = start_tot + 1 + len(month_names)
        first_tot = start_tot + 1
        last_tot = all_r - 1
        ws_m.cell(all_r, 1, "ALL")
        for c, col in enumerate(["D", "E", "F", "G", "H", "I", "J"], 4):
            ws_m.cell(all_r, c, f"=SUM({col}{first_tot}:{col}{last_tot})")
        for c in range(1, 11):
            ws_m.cell(all_r, c).border = thin
            ws_m.cell(all_r, c).font = Font(bold=True)
        ws_m.cell(all_r, 10).number_format = "0.000"

    # SUMMARY
    ws_s = wb.create_sheet("SUMMARY", 0)
    s_headers = [
        "imei",
        "registration_number",
        "model_variant",
        "start_date",
        "to_date",
        "days_since_start",
        "more_than_30_days",
        "days_with_data",
        "no_data_days",
        "packets_total",
        "ON_packets",
        "OFF_packets",
        "ON_hours",
        "OFF_hours",
        "total_MB",
    ]
    style_header(ws_s, s_headers, [18, 18, 14, 12, 12, 16, 18, 14, 14, 14, 12, 12, 12, 12, 12])
    miss_count = defaultdict(int)
    for m in missing:
        miss_count[m["imei"]] += 1
    for i, v in enumerate(vehicles, 2):
        ws_s.cell(i, 1, v["imei"])
        ws_s.cell(i, 2, v["registration_number"])
        ws_s.cell(i, 3, v["model_variant"])
        ws_s.cell(i, 4, v["start"].isoformat())
        ws_s.cell(i, 5, end.isoformat())
        ws_s.cell(i, 6, (as_of - v["start"]).days)
        ws_s.cell(i, 7, v["more_than_30_days"])
        ws_s.cell(i, 9, miss_count[v["imei"]])
        if v["imei"] in daily_imei_rows:
            a, b = daily_imei_rows[v["imei"]]
            ws_s.cell(i, 8, f"=COUNTA(DAILY!B{a}:B{b})")
            ws_s.cell(i, 10, f"=SUM(DAILY!C{a}:C{b})")
            ws_s.cell(i, 11, f"=SUM(DAILY!D{a}:D{b})")
            ws_s.cell(i, 12, f"=SUM(DAILY!E{a}:E{b})")
            ws_s.cell(i, 13, f"=SUM(DAILY!H{a}:H{b})")
            ws_s.cell(i, 14, f"=SUM(DAILY!I{a}:I{b})")
            ws_s.cell(i, 15, f"=SUM(DAILY!J{a}:J{b})")
        else:
            for c in (8, 10, 11, 12, 13, 14, 15):
                ws_s.cell(i, c, 0)
        for c in range(1, 16):
            ws_s.cell(i, c).border = thin
            ws_s.cell(i, c).alignment = Alignment(horizontal="center")
        ws_s.cell(i, 15).number_format = "0.000"
    ws_s.auto_filter.ref = f"A1:O{len(vehicles)+1}"

    ws_x = wb.create_sheet("NO_DATA")
    style_header(ws_x, ["imei", "registration_number", "no_data_date"], [18, 18, 14])
    for i, m in enumerate(missing, 2):
        ws_x.cell(i, 1, m["imei"])
        ws_x.cell(i, 2, m["registration_number"])
        ws_x.cell(i, 3, m["date"])
        for c in range(1, 4):
            ws_x.cell(i, c).border = thin

    ws_n = wb.create_sheet("NOTES")
    ws_n["A1"] = "Vehicles"
    ws_n["B1"] = len(vehicles)
    ws_n["A2"] = "Start date"
    ws_n["B2"] = "created_at IST date, per vehicle"
    ws_n["A3"] = "Data to"
    ws_n["B3"] = end.isoformat()
    ws_n["A4"] = "More than 30 days"
    ws_n["B4"] = f"days_since_start > 30, counted to {as_of.isoformat()}"
    ws_n["A5"] = "1) packets_total"
    ws_n["B5"] = "=D2+E2    ON packets + OFF packets for that day"
    ws_n["A6"] = "2) ON_bytes_each"
    ws_n["B6"] = "1450    assumed size of one ON packet"
    ws_n["A7"] = "3) OFF_bytes_each"
    ws_n["B7"] = "900    assumed size of one OFF packet"
    ws_n["A8"] = "4) ON_hours"
    ws_n["B8"] = "=ROUND(D2*5/3600,4)    ON packets * 5 seconds / 3600"
    ws_n["A9"] = "5) OFF_hours"
    ws_n["B9"] = "=ROUND(24-H2,4)    24 - ON hours"
    ws_n["A10"] = "6) total_MB"
    ws_n["B10"] = "=ROUND((D2*F2+E2*G2)/(1024*1024),6)    ON*1450 + OFF*900, then MB"
    ws_n["A11"] = "MONTH"
    ws_n["B11"] = "Same formulas on month totals. OFF hours = days*24 - ON hours. Example: =F2+G2"
    ws_n["A12"] = "OFF values"
    ws_n["B12"] = "OFF, 0, Not Active, Open"
    ws_n["A13"] = "NO_DATA"
    ws_n["B13"] = "No data on that day"
    ws_n.column_dimensions["A"].width = 22
    ws_n.column_dimensions["B"].width = 78

    for out in out_paths:
        out.parent.mkdir(parents=True, exist_ok=True)
        wb.save(out)
        print("OK", out)


def main() -> int:
    p = argparse.ArgumentParser(description="IMEI ON/OFF hours Excel from S3 day CSVs")
    p.add_argument("--imei", default=os.getenv("IMEI", ""), help="One IMEI or comma-separated list")
    p.add_argument("--start", default=os.getenv("START", ""), help="YYYY-MM-DD")
    p.add_argument("--end", default=os.getenv("END", ""), help="YYYY-MM-DD")
    p.add_argument("--vehicles-csv", default=os.getenv("VEHICLES_CSV", ""), help="CSV with imei + created_at; writes one combined Excel")
    p.add_argument("--local-dir", default=os.getenv("LOCAL_DIR", ""))
    p.add_argument("--no-sync", action="store_true", help="Skip S3 sync; use local files only")
    p.add_argument("--bucket", default=os.getenv("S3_BUCKET", DEFAULT_BUCKET))
    p.add_argument("--prefix", default=os.getenv("S3_PREFIX", DEFAULT_PREFIX))
    p.add_argument("--profile", default=os.getenv("AWS_PROFILE", "") or None)
    p.add_argument("--out-dir", default=os.getenv("OUT_DIR", str(Path.home() / "Downloads")))
    args = p.parse_args()

    if args.vehicles_csv:
        if not args.end:
            print("Need --end with --vehicles-csv")
            return 1
        end = parse_day(args.end)
        vehicles = load_vehicles(Path(args.vehicles_csv))
        as_of = date(2026, 12, 21)
        daily = []
        missing = []
        failed = 0
        for v in vehicles:
            v["more_than_30_days"] = "YES" if (as_of - v["start"]).days > 30 else "NO"
            print("=" * 60)
            print(f"IMEI {v['imei']} | {v['start']} -> {end}")
            try:
                found, miss = collect_imei_days(v["imei"], v["start"], end, args)
            except subprocess.CalledProcessError as e:
                print(f"[{v['imei']}] S3 sync failed: {e}")
                failed += 1
                continue
            for item in found:
                daily.append(
                    {
                        "imei": v["imei"],
                        "registration_number": v["registration_number"],
                        "date": item["date"].isoformat(),
                        "month": item["date"].strftime("%Y-%m"),
                        "on": item["on"],
                        "off": item["off"],
                        "more_than_30_days": v["more_than_30_days"],
                    }
                )
            for d in miss:
                missing.append(
                    {
                        "imei": v["imei"],
                        "registration_number": v["registration_number"],
                        "date": d,
                    }
                )
            print(f"[{v['imei']}] days={len(found)} missing={len(miss)}")
        name = f"ALL_IMEI_{end.strftime('%Y%m%d')}_MONTHLY.xlsx"
        out_dir = Path(args.out_dir)
        outs = [out_dir / name, Path(r"C:\Users\Admin\Music\scripts") / name]
        desk = Path(r"C:\Users\Admin\OneDrive - E3 Technologies Private Limited\Desktop")
        if desk.exists():
            outs.append(desk / name)
        write_combined(vehicles, daily, missing, end, as_of, outs)
        print(f"Done. vehicles={len(vehicles)} daily_rows={len(daily)} missing={len(missing)} sync_fail={failed}")
        return 1 if failed else 0

    imeis = parse_imei_list(args.imei)
    if not imeis or not args.start or not args.end:
        print("Need --imei --start --end (or env IMEI START END)")
        print("Multiple IMEIs: --imei 111,222,333")
        print("All vehicles: --vehicles-csv file.csv --end 2026-12-20")
        return 1

    start = parse_day(args.start)
    end = parse_day(args.end)
    if end < start:
        print("END before START")
        return 1

    failed = 0
    for imei in imeis:
        print("=" * 60)
        print(f"IMEI {imei} | {start} -> {end}")
        failed += process_one_imei(imei, start, end, args)
    print("=" * 60)
    print(f"Done. OK={len(imeis) - failed} FAIL={failed}")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
