"""
One script: download IMEI day CSVs from S3 (optional) and build ON/OFF Excel.

Examples:
  python imei_on_off_report.py --imei 860996087595706 --start 2026-11-01 --end 2026-11-30 --profile E3Mani
  python imei_on_off_report.py --imei 860996087595706,860996087587034 --start 2026-11-01 --end 2026-11-30 --profile E3Mani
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
    if any(v in {"off", "inactive", "0", "false"} for v in vals):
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
    for r_i, row in enumerate(rows, 2):
        for c_i, val in enumerate(row, 1):
            cell = ws.cell(r_i, c_i, val)
            cell.border = thin
            if c_i > 1:
                cell.alignment = Alignment(horizontal="center")

    totals = [
        "TOTAL",
        sum(r[1] for r in rows),
        sum(r[2] for r in rows),
        sum(r[3] for r in rows),
        ON_BYTES,
        OFF_BYTES,
        round(sum(r[6] for r in rows), 4),
        round(sum(r[7] for r in rows), 4),
        round(sum(r[8] for r in rows), 6),
    ]
    tr = len(rows) + 2
    for c_i, val in enumerate(totals, 1):
        cell = ws.cell(tr, c_i, val)
        cell.fill = total_fill
        cell.font = bold
        cell.border = thin
        if c_i > 1:
            cell.alignment = Alignment(horizontal="center")

    for i, w in enumerate([12, 14, 12, 12, 14, 14, 10, 10, 12], 1):
        ws.column_dimensions[chr(64 + i)].width = w

    ws2 = wb.create_sheet("NOTES")
    ws2["A1"] = "IMEI"
    ws2["B1"] = imei
    ws2["A2"] = "ON_hours"
    ws2["B2"] = "ON_packets * 5 seconds / 3600"
    ws2["A3"] = "OFF_hours"
    ws2["B3"] = "24 - ON_hours (per day)"
    ws2["A4"] = "packets_total"
    ws2["B4"] = "ON + OFF (OTHER excluded)"
    ws2["A5"] = "ON_bytes_each"
    ws2["B5"] = ON_BYTES
    ws2["A6"] = "OFF_bytes_each"
    ws2["B6"] = OFF_BYTES

    for out in out_paths:
        out.parent.mkdir(parents=True, exist_ok=True)
        wb.save(out)
        print("OK", out)
    print("TOTAL", totals)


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


def main() -> int:
    p = argparse.ArgumentParser(description="IMEI ON/OFF hours Excel from S3 day CSVs")
    p.add_argument("--imei", default=os.getenv("IMEI", ""), help="One IMEI or comma-separated list")
    p.add_argument("--start", default=os.getenv("START", ""), help="YYYY-MM-DD")
    p.add_argument("--end", default=os.getenv("END", ""), help="YYYY-MM-DD")
    p.add_argument("--local-dir", default=os.getenv("LOCAL_DIR", ""))
    p.add_argument("--no-sync", action="store_true", help="Skip S3 sync; use local files only")
    p.add_argument("--bucket", default=os.getenv("S3_BUCKET", DEFAULT_BUCKET))
    p.add_argument("--prefix", default=os.getenv("S3_PREFIX", DEFAULT_PREFIX))
    p.add_argument("--profile", default=os.getenv("AWS_PROFILE", "") or None)
    p.add_argument("--out-dir", default=os.getenv("OUT_DIR", str(Path.home() / "Downloads")))
    args = p.parse_args()

    imeis = parse_imei_list(args.imei)
    if not imeis or not args.start or not args.end:
        print("Need --imei --start --end (or env IMEI START END)")
        print("Multiple IMEIs: --imei 111,222,333")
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
