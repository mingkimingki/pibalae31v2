import csv
import re
from pathlib import Path
from datetime import date, timedelta

TERM_CODES = {"I.P", "M.S", "P.E", "M.T", "P.D", "N.S", "A.R"}

def last_month():
    today = date.today()
    first_cur = date(today.year, today.month, 1)
    last_prev = first_cur - timedelta(days=1)
    return last_prev.year, last_prev.month

NAS_BASE = Path("/home/stametbiak/NAS-BIAK-RASON/Data")
YEAR, MONTH = last_month()
OBS_DIR  = NAS_BASE / str(YEAR) / f"{MONTH:02d}" / "OBS"
EVT_DIR  = NAS_BASE / str(YEAR) / f"{MONTH:02d}" / "EVT"
OUT_FILE = Path(__file__).resolve().parent.parent / "data" / "rason" / f"rason_height_{YEAR}{MONTH:02d}.csv"

def parse_filename(name):
    """F2026050108S5112506.TWN -> tanggal=2026-05-01, jam=08"""
    m = re.match(r"F(\d{4})(\d{2})(\d{2})(\d{2})", name, re.IGNORECASE)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}", m.group(4)
    return name, ""

def get_termination(evt_path):
    """Ambil kode terminasi pertama yang cocok dari file EVT."""
    if not evt_path.exists():
        return ""
    with open(evt_path, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            m = re.search(r"\(([A-Z]\.[A-Z])\)", line)
            if m and m.group(1) in TERM_CODES:
                return m.group(1)
    return ""


def last_height(filepath):
    """Ambil nilai Height (kolom ke-3) dari baris data terakhir."""
    last = None
    with open(filepath, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            parts = [p.strip() for p in line.split(",")]
            # Baris data: kolom pertama adalah nomor urut (integer)
            try:
                int(parts[0])
                last = parts[2]  # indeks 2 = Height
            except (ValueError, IndexError):
                continue
    return last

print(f"OBS_DIR : {OBS_DIR}")
print(f"OUT_FILE: {OUT_FILE}\n")

daily = {}
for twn_file in sorted(OBS_DIR.glob("*.TWN")):
    tanggal, jam_utc = parse_filename(twn_file.name)
    height = last_height(twn_file)

    # Cari file EVT yang bersesuaian (nama dasar sama, suffix berbeda)
    stem = twn_file.stem  # e.g. F2026050108S5112506
    evt_file = EVT_DIR / f"{stem}EVT.log"
    term = get_termination(evt_file)

    print(f"  {twn_file.name}  ->  height={height} m  terminasi={term}")
    if tanggal not in daily:
        daily[tanggal] = {
            "tanggal"      : tanggal,
            "height_08"    : "", "terminasi_08": "",
            "height_20"    : "", "terminasi_20": "",
        }
    if jam_utc == "08":
        daily[tanggal]["height_08"]     = height
        daily[tanggal]["terminasi_08"]  = term
    elif jam_utc == "20":
        daily[tanggal]["height_20"]     = height
        daily[tanggal]["terminasi_20"]  = term

# Pastikan semua tanggal dalam bulan tersebut ada, meski tidak ada data
import calendar
total_days = calendar.monthrange(YEAR, MONTH)[1]
rows = []
for day in range(1, total_days + 1):
    key = f"{YEAR}-{MONTH:02d}-{day:02d}"
    rows.append(daily.get(key, {
        "tanggal"      : key,
        "height_08"    : "", "terminasi_08": "",
        "height_20"    : "", "terminasi_20": "",
    }))

OUT_FILE.parent.mkdir(parents=True, exist_ok=True)
with open(OUT_FILE, "w", newline="", encoding="utf-8-sig") as f:
    writer = csv.DictWriter(
        f, fieldnames=["tanggal","height_08","terminasi_08","height_20","terminasi_20"]
    )
    writer.writeheader()
    writer.writerows(rows)

print(f"\nDisimpan: {OUT_FILE}  ({len(rows)} baris)")
