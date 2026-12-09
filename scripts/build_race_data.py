#!/usr/bin/env python3
"""Build ultra-lightweight docs/race_data.json (~35 KB) for the VICO Kaizen Race Web App.

Uses ONLY Python standard library so GitHub Actions executes in seconds with zero pip installs.
Only exports the minimal 5 non-sensitive competition fields (id, date, unit, author, kpi/status).
"""

import argparse
import csv
import io
import json
import os
import pathlib
import sqlite3
import sys
import urllib.request
from datetime import datetime, timezone, timedelta

VN_TZ = timezone(timedelta(hours=7))

UNIT_NORM = {
    "PX Hoàn thiện": "PX Hoàn thiện",
    "Phân xưởng Hoàn thiện": "PX Hoàn thiện",
    "PX Nhiệt luyện": "PX Nhiệt luyện",
    "PX Nhiệt luyện 1": "PX Nhiệt luyện",
    "Phân xưởng Nhiệt luyện 1": "PX Nhiệt luyện",
    "Phân xưởng Nhiệt luyện": "PX Nhiệt luyện",
    "PX Nhiệt luyện 2": "Nhà máy DISA",
    "Phân xưởng Nhiệt luyện 2": "Nhà máy DISA",
    "PX Đúc 1": "PX Đúc 1",
    "Phân xưởng Đúc 1": "PX Đúc 1",
    "PX Đúc 2": "Nhà máy DISA",
    "Phân xưởng Đúc 2": "Nhà máy DISA",
    "Nhà máy DISA": "Nhà máy DISA",
    "PX Mẫu": "PX Mẫu Xốp",
    "PX Mẫu Xốp": "PX Mẫu Xốp",
    "Phân xưởng Mẫu xốp": "PX Mẫu Xốp",
    "Phân xưởng Mẫu": "PX Mẫu Xốp",
    "PX Khuôn": "PX Khuôn",
    "Phân xưởng Khuôn": "PX Khuôn",
    "PX GCCK": "PX GCCK",
    "Phân xưởng Gia công cơ khí": "PX GCCK",
    "Phân xưởng GCCK": "PX GCCK",
    "PX Cơ điện": "PX Cơ điện",
    "Phân xưởng Cơ điện": "PX Cơ điện",
    "Tổ Liệu": "Phòng Vật tư",
    "Tổ liệu": "Phòng Vật tư",
    "Bản sao của Tổ Liệu": "Phòng Vật tư",
    "Phòng Vật tư": "Phòng Vật tư",
    "Phòng Kiểm soát chất lượng": "Phòng Kiểm soát chất lượng",
    "Phòng Kinh doanh quốc tế": "Phòng Kinh doanh quốc tế",
    "Phòng Kế hoạch": "Phòng Kế hoạch",
    "Phòng Hành chính nhân sự": "Phòng Hành chính nhân sự",
    "Phòng Hành chính Nhân sự": "Phòng Hành chính nhân sự",
    "Phòng Kinh tế kế toán": "Phòng Kinh tế kế toán",
    "Phòng Kinh tế Kế toán": "Phòng Kinh tế kế toán",
    "Ban ISO": "Thư ký ISO",
    "Thư ký ISO": "Thư ký ISO",
    "Phòng Kỹ thuật công nghệ": "Phòng Nghiên cứu & Công nghệ",
    "Phòng Nghiên cứu thí nghiệm": "Phòng Nghiên cứu & Công nghệ",
    "Phòng Nghiên cứu & Công nghệ": "Phòng Nghiên cứu & Công nghệ",
    "Phòng Thiết bị": "Phòng Thiết bị",
    "Phòng Cải tiến": "Phòng Cải tiến",
    "Ban Giám đốc": "Ban Giám đốc",
}

AUTHOR_ALIASES = {
    "Tuấn Tú": "Nguyễn Tuấn Tú",
}

# 18 Official KPI Units (CT.QĐ.01, effective 05/11/2026)
UNITS_META = [
    {"name": "Nhà máy DISA", "hc": 53, "target": 53, "cat": "Trực tiếp"},
    {"name": "PX Hoàn thiện", "hc": 48, "target": 48, "cat": "Trực tiếp"},
    {"name": "PX Mẫu Xốp", "hc": 28, "target": 28, "cat": "Trực tiếp"},
    {"name": "PX Khuôn", "hc": 28, "target": 28, "cat": "Trực tiếp"},
    {"name": "PX Đúc 1", "hc": 26, "target": 26, "cat": "Trực tiếp"},
    {"name": "PX Nhiệt luyện", "hc": 20, "target": 20, "cat": "Trực tiếp"},
    {"name": "PX Cơ điện", "hc": 18, "target": 18, "cat": "Trực tiếp"},
    {"name": "PX GCCK", "hc": 13, "target": 13, "cat": "Trực tiếp"},
    {"name": "Phòng Thiết bị", "hc": 25, "target": 25, "cat": "Gián tiếp"},
    {"name": "Phòng Kiểm soát chất lượng", "hc": 16, "target": 16, "cat": "Gián tiếp"},
    {"name": "Phòng Nghiên cứu & Công nghệ", "hc": 14, "target": 14, "cat": "Gián tiếp"},
    {"name": "Phòng Vật tư", "hc": 13, "target": 13, "cat": "Gián tiếp"},
    {"name": "Phòng Hành chính nhân sự", "hc": 7, "target": 7, "cat": "Gián tiếp"},
    {"name": "Phòng Cải tiến", "hc": 7, "target": 7, "cat": "Gián tiếp"},
    {"name": "Phòng Kế hoạch", "hc": 6, "target": 6, "cat": "Gián tiếp"},
    {"name": "Phòng Kinh tế kế toán", "hc": 5, "target": 5, "cat": "Gián tiếp"},
    {"name": "Phòng Kinh doanh quốc tế", "hc": 3, "target": 3, "cat": "Gián tiếp"},
    {"name": "Thư ký ISO", "hc": 1, "target": 1, "cat": "Gián tiếp"},
]


def scale_factor(hc: int) -> float:
    if hc <= 1:
        return 0.3
    if hc <= 3:
        return 0.4
    if hc <= 5:
        return 0.5
    if hc <= 10:
        return 0.6
    if hc <= 20:
        return 0.7
    if hc <= 30:
        return 0.8
    if hc <= 40:
        return 0.9
    return 1.0


def clean_author(name: str) -> str:
    s = " ".join(str(name or "").strip().split())
    return AUTHOR_ALIASES.get(s, s)


def clean_unit(unit: str) -> str:
    s = " ".join(str(unit or "").strip().split())
    return UNIT_NORM.get(s, s)


def parse_iso_date(val: str) -> str:
    s = str(val or "").strip()
    if not s:
        return ""
    # Match exact Google Sheets US-locale export (MM/DD/YYYY, MM-DD-YYYY) and SQLite ISO (YYYY-MM-DD)
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
        "%m/%d/%Y %H:%M:%S",
        "%m/%d/%Y %H:%M",
        "%m/%d/%Y",
        "%m-%d-%Y %H:%M:%S",
        "%m-%d-%Y %H:%M",
        "%m-%d-%Y",
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y",
    ):
        try:
            return datetime.strptime(s[:19], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return ""


def load_from_csv_url(url: str):
    req = urllib.request.Request(url, headers={"User-Agent": "VICO-Kaizen-Race-Sync/1.0"})
    with urllib.request.urlopen(req, timeout=45) as resp:
        raw = resp.read().decode("utf-8-sig", errors="replace")
    reader = csv.DictReader(io.StringIO(raw))
    rows = []
    for r in reader:
        iid = str(r.get("Mã ý tưởng") or "").strip()
        if not iid:
            continue
        dt = parse_iso_date(r.get("Ngày gửi") or "")
        if not dt:
            continue
        unit = clean_unit(r.get("Đơn vị") or "")
        author = clean_author(r.get("Họ và tên") or "")
        status = str(r.get("Trạng thái") or "").strip()
        rows.append((iid, dt, unit, author, status))
    return rows


def load_from_sqlite(db_path: pathlib.Path):
    conn = sqlite3.connect(str(db_path))
    cur = conn.execute("SELECT idea_id, created_at, unit_name, author_name, status FROM ideas")
    rows = []
    for iid, created_at, unit_name, author_name, status in cur.fetchall():
        iid = str(iid or "").strip()
        dt = parse_iso_date(created_at or "")
        if not iid or not dt:
            continue
        rows.append((iid, dt, clean_unit(unit_name), clean_author(author_name), str(status or "").strip()))
    conn.close()
    return rows


def build_payload(raw_rows):
    units = []
    unit_idx_map = {}
    for idx, u in enumerate(UNITS_META):
        entry = {
            "name": u["name"],
            "hc": u["hc"],
            "target": u["target"],
            "sf": scale_factor(u["hc"]),
            "cat": u["cat"],
        }
        units.append(entry)
        unit_idx_map[u["name"]] = idx

    # Deduplicate by idea_id (keep latest row if duplicate)
    by_id = {}
    for iid, dt, unit, author, status in raw_rows:
        by_id[iid] = (iid, dt, unit, author, status)

    # Compact array format: [date, unit_idx, author, is_kpi(1/0), is_ht(1/0)]
    # Keeps JSON super tiny (~30-40 KB) while allowing instant filtering by any Month / Quarter / Year
    ideas = []
    max_date = ""
    for iid, dt, unit, author, status in sorted(by_id.values(), key=lambda x: (x[1], x[0])):
        uidx = unit_idx_map.get(unit, -1)
        if uidx < 0:
            continue
        is_kpi = 0 if status == "Không phù hợp" else 1
        is_ht = 1 if status == "Hoàn thành" else 0
        ideas.append([dt, uidx, author, is_kpi, is_ht])
        if dt > max_date:
            max_date = dt

    now_vn = datetime.now(VN_TZ)
    return {
        "updated_at": now_vn.strftime("%Y-%m-%d %H:%M"),
        "updated_label": now_vn.strftime("%H:%M · %d/%m/%Y"),
        "max_idea_date": max_date,
        "total_ideas": len(ideas),
        "units": units,
        "ideas": ideas,
    }


def main():
    parser = argparse.ArgumentParser(description="Generate compact docs/race_data.json for VICO Kaizen Race Web App")
    parser.add_argument("--csv-url", default=os.environ.get("GSHEET_CSV_URL", ""), help="Published Google Sheets CSV URL")
    parser.add_argument("--from-db", default="", help="Optional local SQLite DB path fallback")
    parser.add_argument("--out", default="docs/race_data.json", help="Output JSON path")
    args = parser.parse_args()

    if args.csv_url:
        print("Fetching live data from Google Sheets CSV...")
        rows = load_from_csv_url(args.csv_url)
    elif args.from_db:
        print(f"Loading data from local SQLite: {args.from_db}")
        rows = load_from_sqlite(pathlib.Path(args.from_db))
    else:
        default_db = pathlib.Path("cache/vico_kaizen.db")
        if default_db.exists():
            print(f"No GSHEET_CSV_URL set; loading from local SQLite: {default_db}")
            rows = load_from_sqlite(default_db)
        else:
            print("ERROR: Set GSHEET_CSV_URL or pass --from-db", file=sys.stderr)
            sys.exit(1)

    payload = build_payload(rows)
    out_path = pathlib.Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    # Compact JSON without whitespace for fastest mobile loading
    text = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    out_path.write_text(text, encoding="utf-8")
    print(
        f"OK: Wrote {out_path} ({len(text.encode('utf-8')):,} bytes) | "
        f"ideas={payload['total_ideas']} | max_date={payload['max_idea_date']} | updated={payload['updated_label']}"
    )


if __name__ == "__main__":
    main()
