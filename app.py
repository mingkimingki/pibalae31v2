import base64
import csv
import io
import json
import re
import shutil
import subprocess
import tempfile
import calendar as cal
from copy import copy
import threading
import time
from pathlib import Path
from flask import Flask, render_template, jsonify, request, send_file
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from patchright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
from datetime import date, timedelta, datetime as dt
import pandas as pd

app = Flask(__name__)

# ─── Global state ─────────────────────────────────────────────────────────────
_state = {
    'running': False,
    'done': False,
    'error': None,
    'warning': None,
    'log_lines': [],
    'summary': None,
    'summary_columns': None,
    'raw_data': None,
    'raw_columns': None,
    'rason_data': None,
    'rason_columns': None,
    'upper_air': None,
    'period': None,        # "YYYY-MM" periode fetch terakhir
}
_state_lock = threading.Lock()

URL_LOGIN  = "https://bmkgsatu.bmkg.go.id/login"
URL_EXPORT = "https://bmkgsatu.bmkg.go.id/exportdata"
ENV_FILE   = Path(__file__).resolve().parent / ".env"   # kredensial BMKGSatu, tidak masuk git
# Profil Chrome khusus pibal-fetcher (terpisah dari Chrome pribadi); menyimpan sesi
# BMKGSatu dan lolos-Cloudflare antar-fetch.
CHROME_PROFILE = Path(__file__).resolve().parent / ".patchright-profile"
DATA_PIBAL = Path(__file__).resolve().parent / "data" / "pibal"   # CSV hasil tarikan Pibal
DATA_RASON = Path(__file__).resolve().parent / "data" / "rason"   # CSV hasil ekstrak Rason
SISA_TOKEN_MIN = 3600   # detik; di bawah ini login ulang agar sesi tidak habis di tengah fetch


def _log(msg: str):
    with _state_lock:
        _state['log_lines'].append(str(msg))


# ─── Helpers ──────────────────────────────────────────────────────────────────

def baca_kredensial():
    """(username, password) BMKGSatu dari berkas .env. RuntimeError bila tidak lengkap."""
    nilai = {}
    if ENV_FILE.exists():
        for baris in ENV_FILE.read_text(encoding="utf-8").splitlines():
            kunci, tanda, isi = baris.partition("=")
            if tanda and not baris.lstrip().startswith("#"):
                nilai[kunci.strip()] = isi.strip()
    user, sandi = nilai.get("BMKGSATU_USERNAME"), nilai.get("BMKGSATU_PASSWORD")
    if not (user and sandi):
        raise RuntimeError(f"BMKGSATU_USERNAME / BMKGSATU_PASSWORD belum diisi di {ENV_FILE}")
    return user, sandi


def matikan_pengelola_sandi(profil):
    """Matikan pengelola kata sandi dan pemeriksaan kebocoran sandi di profil Chrome
    otomatis ini saja, agar popup "Change your password" tidak merebut fokus."""
    pref = Path(profil) / "Default" / "Preferences"
    pref.parent.mkdir(parents=True, exist_ok=True)
    try:
        data = json.loads(pref.read_text(encoding="utf-8"))
    except (FileNotFoundError, ValueError):
        data = {}
    data["credentials_enable_service"] = False
    prof = data.setdefault("profile", {})
    prof["password_manager_enabled"] = False
    prof["password_manager_leak_detection"] = False
    pref.write_text(json.dumps(data), encoding="utf-8")


def get_last_month_range():
    today = date.today()
    first_cur = date(today.year, today.month, 1)
    last_prev = first_cur - timedelta(days=1)
    return date(last_prev.year, last_prev.month, 1), last_prev


def month_range(year, month):
    """Tanggal pertama dan terakhir dari bulan tertentu."""
    return date(year, month, 1), date(year, month, cal.monthrange(year, month)[1])


def parse_period(text):
    """'YYYY-MM' -> (year, month). Kosong -> bulan lalu. ValueError bila tidak valid."""
    text = str(text or "").strip()
    if not text:
        last = get_last_month_range()[0]
        return last.year, last.month
    m = re.fullmatch(r"(\d{4})-(\d{2})", text)
    if not m:
        raise ValueError("Format periode harus YYYY-MM")
    year, month = int(m.group(1)), int(m.group(2))
    if not 1 <= month <= 12:
        raise ValueError("Bulan tidak valid")
    today = date.today()
    if (year, month) > (today.year, today.month):
        raise ValueError("Periode tidak boleh melewati bulan berjalan")
    if year < 2000:
        raise ValueError("Tahun tidak valid")
    return year, month


def period_label(year, month):
    return f"{BULAN_ID[month]} {year}"


def click_one(page, selectors, timeout=3000):
    for sel in selectors:
        try:
            page.click(sel, timeout=timeout)
            return True
        except Exception:
            continue
    return False


def fill_first(page, selectors, value, timeout=3000):
    for sel in selectors:
        try:
            page.fill(sel, value, timeout=timeout)
            return sel
        except Exception:
            continue
    return None


def close_dropdown(page):
    page.keyboard.press("Escape")
    page.wait_for_timeout(150)


def _click_option(page, text, timeout=3000):
    return click_one(page, [
        f"li.vs__dropdown-option:has-text('{text}')",
        f"[role='option']:has-text('{text}')",
    ], timeout)


def select_vselect(page, label_text, option_text, wait_after=800):
    _log(f"  [{label_text}] -> '{option_text}'")
    close_dropdown(page)
    toggle_xp = (
        f"xpath=//label[contains(normalize-space(),'{label_text}')]"
        f"/following-sibling::div[contains(@class,'v-select')]"
        f"//div[contains(@class,'vs__dropdown-toggle')]"
    )
    try:
        page.locator(toggle_xp).first.click(timeout=5000)
    except Exception as e:
        _log(f"    [WARN] {str(e)[:80]}")
        return False
    try:
        page.wait_for_selector("ul.vs__dropdown-menu:visible", timeout=5000)
    except PlaywrightTimeoutError:
        page.wait_for_timeout(600)
    if _click_option(page, option_text, 2000):
        page.wait_for_timeout(wait_after)
        _log("    OK")
        return True
    try:
        search = page.locator("input.vs__search:visible").first
        if search.count() > 0:
            search.fill("")
            search.type(option_text, delay=80)
            page.wait_for_timeout(1200)
    except Exception:
        pass
    if _click_option(page, option_text, 3000):
        page.wait_for_timeout(wait_after)
        _log("    OK (via search)")
        return True
    try:
        opts = [t.strip() for t in page.locator("li.vs__dropdown-option").all_text_contents() if t.strip()]
        _log(f"    [WARN] '{option_text}' tidak ada. Tersedia: {opts[:10]}")
    except Exception:
        _log(f"    [WARN] '{option_text}' tidak ditemukan")
    close_dropdown(page)
    return False


def fill_date_range(page, date_start, date_end):
    close_dropdown(page)
    try:
        result = page.evaluate("""([s, e]) => {
            const inp = document.querySelector('input.flatpickr-input');
            if (!inp?._flatpickr) return 'no flatpickr';
            inp._flatpickr.setDate([s, e], true);
            return inp.value;
        }""", [date_start.strftime("%Y-%m-%d"), date_end.strftime("%Y-%m-%d")],
            isolated_context=False)  # _flatpickr hanya ada di konteks halaman
        page.wait_for_timeout(400)
        if result and "no" not in result:
            _log(f"  Tanggal: {result}")
            return True
        _log(f"  [WARN] flatpickr: {result}")
    except Exception as e:
        _log(f"  [WARN] flatpickr: {e}")
    try:
        inp = page.locator("input.flatpickr-input").first
        inp.click(timeout=3000)
        page.wait_for_timeout(300)
        inp.press("Control+a")
        inp.type(f"{date_start:%d/%m/%Y} to {date_end:%d/%m/%Y}", delay=50)
        page.keyboard.press("Enter")
        page.wait_for_timeout(400)
        val = inp.input_value(timeout=1000)
        _log(f"  Tanggal (keyboard): {val or 'kosong'}")
        return bool(val and val.strip())
    except Exception as e:
        _log(f"  [WARN] tanggal fallback: {e}")
    return False


TABLE_SEL = "table[role='table']"
ROW_SEL   = f"{TABLE_SEL} tbody tr[role='row']"
CELL_SEL  = f"{ROW_SEL} td[role='cell']"


def _first_row_text(page):
    try:
        rows = page.locator(ROW_SEL)
        return rows.first.inner_text(timeout=1000) if rows.count() else ""
    except Exception:
        return ""


def wait_table_ready(page, timeout_ms=60000):
    """Tunggu sampai tabel hasil berisi header dan sel data (bukan placeholder loading)."""
    waited = 0
    while waited < timeout_ms:
        try:
            if (page.locator(f"{TABLE_SEL} thead th").count() > 0
                    and page.locator(CELL_SEL).count() > 0
                    and page.locator(f"{TABLE_SEL}[aria-busy='true']").count() == 0):
                _log(f"  Tabel siap ({waited / 1000:.0f} detik)")
                return True
        except Exception:
            pass
        page.wait_for_timeout(1000)
        waited += 1000
    return False


def wait_page_changed(page, prev_first, timeout_ms=20000):
    """Tunggu sampai baris pertama berubah setelah pindah halaman."""
    waited = 0
    while waited < timeout_ms:
        cur = _first_row_text(page)
        if cur and cur != prev_first and page.locator(CELL_SEL).count() > 0:
            return True
        page.wait_for_timeout(500)
        waited += 500
    return False


def scrape_table_all_pages(page):
    all_rows, headers, page_num = [], [], 1
    while True:
        try:
            if not headers:
                th_els = page.locator(f"{TABLE_SEL} thead th div").all()
                if not th_els:
                    th_els = page.locator(f"{TABLE_SEL} thead th").all()
                headers = [th.inner_text(timeout=2000).strip() for th in th_els]
            rows = page.locator(ROW_SEL).all()
            _log(f"  Halaman {page_num}: {len(rows)} baris")
            for row in rows:
                cells = [c.inner_text(timeout=2000).strip() for c in row.locator("td[role='cell']").all()]
                if cells:
                    all_rows.append(cells)
            nxt = page.locator(
                f"button[role='menuitemradio'][aria-label='Go to page {page_num + 1}']"
            ).first
            if nxt.count() > 0:
                prev_first = _first_row_text(page)
                nxt.click(timeout=3000)
                if not wait_page_changed(page, prev_first):
                    _log(f"  [WARN] Halaman {page_num + 1} tidak termuat, berhenti")
                    break
                page_num += 1
            else:
                break
        except Exception as e:
            _log(f"  [WARN] Halaman {page_num}: {e}")
            break
    if not headers or not all_rows:
        return None
    ncols = len(headers)
    df = pd.DataFrame(
        [r[:ncols] + [""] * (ncols - len(r)) for r in all_rows],
        columns=headers,
    )
    if "Data Timestamp" in df.columns:
        n_before = len(df)
        df = df.drop_duplicates(subset="Data Timestamp").reset_index(drop=True)
        if len(df) < n_before:
            _log(f"  [WARN] {n_before - len(df)} baris duplikat dibuang")
    return df


def _last_ribuan(s):
    if not s or str(s).strip().lower() in ("", "null"):
        return ""
    parts = str(s).split(",")
    for p in reversed(parts):
        try:
            return int(p.strip())
        except ValueError:
            continue
    return ""


def build_summary(df, date_start, date_end):
    tmp = df.copy()
    tmp["ts"]      = pd.to_datetime(tmp["Data Timestamp"], errors="coerce")
    tmp["tanggal"] = tmp["ts"].dt.date
    tmp["jam"]     = tmp["ts"].dt.strftime("%H:%M")
    tmp["lap_val"] = tmp["Lapisan"].apply(_last_ribuan)
    records = []
    d = date_start
    while d <= date_end:
        hari = tmp[tmp["tanggal"] == d]
        r06  = hari[hari["jam"] == "06:00"]
        r18  = hari[hari["jam"] == "18:00"]
        records.append({
            "Tanggal"          : d.strftime("%d/%m/%Y"),
            "Ketinggian 06:00" : r06.iloc[0]["lap_val"]                 if not r06.empty else "",
            "Terminasi 06:00"  : r06.iloc[0]["Penghentian Pengamatan"]   if not r06.empty else "",
            "Ketinggian 18:00" : r18.iloc[0]["lap_val"]                 if not r18.empty else "",
            "Terminasi 18:00"  : r18.iloc[0]["Penghentian Pengamatan"]   if not r18.empty else "",
        })
        d += timedelta(days=1)
    return pd.DataFrame(records)


def simpan_csv_pibal(df, summary, year, month):
    """Simpan data mentah dan ringkasan Pibal ke data/pibal/ (menimpa berkas periode yang sama).

    Gagal menulis hanya dicatat di log, tidak menghentikan fetch.
    """
    # Judul "Lapisan" dipertahankan agar sama dengan CSV ringkasan terdahulu
    ringkas = summary.rename(columns=lambda k: k.replace("Ketinggian", "Lapisan"))
    try:
        DATA_PIBAL.mkdir(parents=True, exist_ok=True)
        for nama, tabel in (("pibal", df), ("pibal_summary", ringkas)):
            tujuan = DATA_PIBAL / f"{nama}_{year}{month:02d}.csv"
            sementara = tujuan.with_suffix(".tmp")
            tabel.to_csv(sementara, index=False, encoding="utf-8-sig")
            sementara.replace(tujuan)
            _log(f"  [OK] Disimpan: {tujuan}  ({len(tabel)} baris)")
    except OSError as e:
        _log(f"  [WARN] CSV Pibal gagal disimpan: {e}")


def _m_to_feet100(val):
    """Konversi meter ke feet lalu bulatkan ke ratusan terbawah (floor-100)."""
    if not val or str(val).strip() == '':
        return ''
    try:
        feet = float(val) * 3.28084
        return str(int(feet / 100) * 100)
    except (ValueError, TypeError):
        return ''


def build_upper_air(date_start, date_end, summary_df, rason_rows):
    pibal_by_date = {}
    if summary_df is not None and not summary_df.empty:
        for _, row in summary_df.iterrows():
            try:
                key = dt.strptime(str(row['Tanggal']), "%d/%m/%Y").strftime("%Y-%m-%d")
                pibal_by_date[key] = row
            except Exception:
                pass
    rason_by_date = {r['tanggal']: r for r in (rason_rows or [])}
    records = []
    d = date_start
    while d <= date_end:
        key   = d.strftime("%Y-%m-%d")
        disp  = d.strftime("%d/%m/%Y")
        pibal = pibal_by_date.get(key, {})
        rason = rason_by_date.get(key, {})
        records.append({
            "tanggal":   disp,
            "pibal_h06": str(pibal.get("Ketinggian 06:00", "") or ""),
            "pibal_t06": str(pibal.get("Terminasi 06:00",  "") or ""),
            "pibal_h18": str(pibal.get("Ketinggian 18:00", "") or ""),
            "pibal_t18": str(pibal.get("Terminasi 18:00",  "") or ""),
            "rason_h08": _m_to_feet100(rason.get("height_08", "")),
            "rason_t08": str(rason.get("terminasi_08", "") or ""),
            "rason_h20": _m_to_feet100(rason.get("height_20", "")),
            "rason_t20": str(rason.get("terminasi_20", "") or ""),
        })
        d += timedelta(days=1)
    return records


AE31_TEMPLATE = Path(__file__).parent / "AE31.xlsx"
BULAN_ID = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
            "Agustus", "September", "Oktober", "November", "Desember"]

# Kolom AE31 -> key upper_air (Piball 00z/12z tidak tersedia, dibiarkan kosong)
AE31_COLS = {
    "C": "rason_h08", "D": "rason_t08",
    "G": "pibal_h06", "H": "pibal_t06",
    "I": "rason_h20", "J": "rason_t20",
    "M": "pibal_h18", "N": "pibal_t18",
}
AE31_FIRST_ROW = 14   # baris tanggal 1
AE31_TINGGI_COLS = "CEGIKM"   # kolom ketinggian, isinya rata kanan
# Pemisah ribuan titik (421 = Indonesia); di Excel mengikuti pengaturan regional komputer
AE31_FORMAT_TINGGI = "[$-421]#,##0"
AE31_GARIS = Border(**{sisi: Side(style="thin") for sisi in ("left", "right", "top", "bottom")})

# Keterangan kode Alasan di bawah tabel: (kolom B, kolom C dst.) per baris.
# Kode Piball dari legenda template, kode Rason dari catatan EVT alat MGPS2.
AE31_KET_ROW = 46
AE31_KETERANGAN = [
    ("Keterangan Alasan:", ""),
    ("Piball", ": RA = hujan; MLC = Low Cloud (awan rendah); LIC = Lost In Cloud (balon masuk awan);"),
    ("", "  Hz = kabut; BB = balon pecah; GA = masalah alat; LL = lain-lain"),
    ("Rason", ": I.P = balon pecah; M.T = data GPS atau suhu hilang; N.S = sinyal hilang;"),
    ("", "  P.D = tekanan tidak berubah; A.R = penyebab tidak diketahui"),
]
# Legenda lama di kanan tabel pada template; sudah digantikan keterangan di bawah tabel
AE31_LEGENDA_LAMA = "O11:S46"
# Blok tanda tangan template (baris 47-53) digeser turun agar keterangan muat
AE31_TTD_RANGE = "B47:N53"
AE31_TTD_GESER = 6
AE31_PRINT_AREA = "B2:N59"

# Penandatangan: sel (nama, NIP) dan isi default bila nama tidak diisi
AE31_SIGNERS = {
    "kepala":  {"cells": ("B58", "B59"),
                "default": ("Agung Sudiono Abadi, S.Si", "NIP.197610101999031001")},
    "pembuat": {"cells": ("K58", "K59"),
                "default": ("Joko Purwanto, S.Tr", "NIP.199012262013121001")},
}


def _signer_text(role, nama="", gelar="", nip=""):
    """Nama kosong -> default lengkap; nama diisi -> hanya isian yang dipakai."""
    nama, gelar, nip = (str(v or "").strip() for v in (nama, gelar, nip))
    if not nama:
        return AE31_SIGNERS[role]["default"]
    return (f"{nama}, {gelar}" if gelar else nama), (f"NIP. {nip}" if nip else "")


def _signer_placeholders():
    """Pecah default AE31_SIGNERS menjadi placeholder nama/gelar/NIP untuk form di halaman."""
    out = {}
    for role, cfg in AE31_SIGNERS.items():
        nama_full, nip_full = cfg["default"]
        nama, _, gelar = nama_full.partition(", ")
        nip = nip_full.replace("NIP.", "").replace("NIP", "").strip()
        out[role] = {"nama": nama.strip(), "gelar": gelar.strip() or "Gelar",
                     "nip": f"NIP {nip}" if nip else "NIP"}
    return out


def _ae31_value(val):
    """Angka ditulis sebagai number agar rapi di Excel, selain itu sebagai teks."""
    val = str(val or "").strip()
    if not val:
        return None
    try:
        return int(val)
    except ValueError:
        return val


def _tulis_keterangan_ae31(ws):
    """Geser blok tanda tangan ke bawah, lalu tulis keterangan kode Alasan di bawah tabel."""
    # move_range tidak ikut memindahkan sel gabungan: lepas dulu, gabungkan lagi sesudahnya
    awal = int(re.search(r"\d+", AE31_TTD_RANGE).group())
    gabungan = [r for r in ws.merged_cells.ranges if r.min_row >= awal]
    for r in gabungan:
        ws.unmerge_cells(r.coord)
    ws.move_range(AE31_TTD_RANGE, rows=AE31_TTD_GESER)
    for r in gabungan:
        r.shift(row_shift=AE31_TTD_GESER)
        ws.merge_cells(r.coord)

    for i, (kode, teks) in enumerate(AE31_KETERANGAN):
        for col, isi in (("B", kode), ("C", teks)):
            if isi:
                cell = ws[f"{col}{AE31_KET_ROW + i}"]
                cell.value = isi
                cell.font = Font(name="Arial", size=9, bold=(i == 0))
                cell.alignment = Alignment(horizontal="left", vertical="center")


def _atur_cetak_ae31(ws):
    """Cetak satu halaman A4 tegak, berlaku untuk XLS dan PDF."""
    ws.print_area = AE31_PRINT_AREA
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize   = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


def _fill_ae31_workbook(upper_air, signers=None):
    """Isi template AE31.xlsx dengan data upper_air, kembalikan (workbook, year, month).

    signers: {"kepala": {"nama", "gelar", "nip"}, "pembuat": {...}} (opsional).
    """
    first = dt.strptime(upper_air[0]["tanggal"], "%d/%m/%Y")
    year, month = first.year, first.month
    total_days  = cal.monthrange(year, month)[1]

    wb = load_workbook(AE31_TEMPLATE, keep_links=False)
    ws = wb.active

    for baris in ws[AE31_LEGENDA_LAMA]:
        for cell in baris:
            cell.value = None
            cell.style = "Normal"
    _tulis_keterangan_ae31(ws)
    ws["F9"] = f"{BULAN_ID[month]} {year}"
    today = date.today()
    ws["K53"] = f"Biak, {today.day} {BULAN_ID[today.month]} {today.year}"

    for role, cfg in AE31_SIGNERS.items():
        nama_txt, nip_txt = _signer_text(role, **(signers or {}).get(role, {}))
        cell_nama, cell_nip = cfg["cells"]
        ws[cell_nama] = nama_txt
        ws[cell_nip]  = nip_txt or None

    by_day = {dt.strptime(r["tanggal"], "%d/%m/%Y").day: r for r in upper_air}
    for day in range(1, 32):
        row = AE31_FIRST_ROW + day - 1
        for col in "BCDEFGHIJKLMN":
            cell = ws[f"{col}{row}"]
            cell.border = AE31_GARIS
            if col != "B":
                align = copy(cell.alignment)
                align.horizontal = "right" if col in AE31_TINGGI_COLS else "center"
                cell.alignment = align
            if col in AE31_TINGGI_COLS:
                cell.number_format = AE31_FORMAT_TINGGI
        if day > total_days:
            ws[f"B{row}"] = None
            continue
        rec = by_day.get(day, {})
        for col, key in AE31_COLS.items():
            ws[f"{col}{row}"] = _ae31_value(rec.get(key))

    _atur_cetak_ae31(ws)
    return wb, year, month


def build_ae31_xlsx(upper_air, signers=None):
    """Kembalikan (BytesIO .xlsx, nama file)."""
    wb, year, month = _fill_ae31_workbook(upper_air, signers)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf, f"AE31_{year}{month:02d}.xlsx"


SOFFICE_TIMEOUT = 120


def build_ae31_pdf(upper_air, signers=None):
    """Isi template AE31, lalu konversi ke PDF via LibreOffice.

    Kembalikan (BytesIO .pdf, nama file). RuntimeError bila konversi gagal.
    """
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) tidak ditemukan di server")

    wb, year, month = _fill_ae31_workbook(upper_air, signers)

    name = f"AE31_{year}{month:02d}"
    with tempfile.TemporaryDirectory(prefix="ae31pdf_") as tmp:
        tmp = Path(tmp)
        xlsx_path = tmp / f"{name}.xlsx"
        wb.save(xlsx_path)
        # Profil LibreOffice terpisah per permintaan agar tidak bentrok bila bersamaan
        cmd = [soffice, "--headless", "--norestore",
               f"-env:UserInstallation={(tmp / 'profile').as_uri()}",
               "--convert-to", "pdf", "--outdir", str(tmp), str(xlsx_path)]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=SOFFICE_TIMEOUT)
        except subprocess.TimeoutExpired:
            raise RuntimeError("Konversi PDF melebihi batas waktu")
        pdf_path = tmp / f"{name}.pdf"
        if not pdf_path.exists():
            detail = (proc.stderr or proc.stdout or "").strip()
            if "could not be loaded" in detail:
                raise RuntimeError("Konversi PDF gagal: LibreOffice tidak bisa membuka .xlsx. "
                                   "Pastikan paket libreoffice-calc terpasang di server.")
            raise RuntimeError(f"Konversi PDF gagal: {detail[-300:] or 'tanpa keterangan'}")
        buf = io.BytesIO(pdf_path.read_bytes())
    return buf, f"{name}.pdf"


def _sisa_token_detik(page):
    """Sisa masa berlaku accessToken (JWT) di localStorage, atau None bila tidak ada."""
    nilai = page.evaluate("""() => {
        const v = localStorage.getItem('accessToken');
        if (v) return v;
        for (let i = 0; i < localStorage.length; i++) {
            const x = localStorage.getItem(localStorage.key(i)) || '';
            if (x.includes('eyJ')) return x;
        }
        return null;
    }""")
    m = re.search(r"eyJ[\w-]+\.(eyJ[\w-]+)\.[\w-]+", nilai or "")
    if not m:
        return None
    try:
        isi = m.group(1) + "=" * (-len(m.group(1)) % 4)
        return json.loads(base64.urlsafe_b64decode(isi))["exp"] - time.time()
    except (ValueError, KeyError, TypeError):
        return None


def _buka_login(page):
    """Buka halaman login; tunggu kolom password tampil (Cloudflare, maks. 30 detik)
    atau halaman dialihkan ke dashboard karena masih ada sesi tersimpan."""
    _log(f"  Membuka: {URL_LOGIN}")
    page.goto(URL_LOGIN, timeout=60000, wait_until="domcontentloaded")
    page.wait_for_timeout(1500)
    if "login" in page.url.lower():
        try:
            page.wait_for_selector("input[type='password']", timeout=30000)
        except PlaywrightTimeoutError:
            if "login" in page.url.lower():
                _log("  [WARN] Kolom password tidak muncul dalam 30 detik")


def login(page):
    _buka_login(page)

    # Patokannya masa berlaku token, bukan pengalihan halaman: BMKGSatu tetap mengalihkan
    # ke dashboard walau token habis, lalu pop up "sesi habis" menutupi halaman.
    sisa = _sisa_token_detik(page)
    if sisa is not None and sisa > SISA_TOKEN_MIN:
        _log(f"  [OK] Sesi masih berlaku ({sisa / 3600:.1f} jam lagi), login dilewati")
        return True
    if sisa is not None or "login" not in page.url.lower():
        # Hanya sesi BMKGSatu yang dihapus; cookie Cloudflare tetap tersimpan.
        _log("  Sesi lama habis atau hampir habis, login ulang...")
        page.evaluate("() => { localStorage.clear(); sessionStorage.clear(); }")
        _buka_login(page)

    username, password = baca_kredensial()
    sel_u = fill_first(page, ["input[name='login-email']", "input[name='username']", "input[type='text']"], username)
    sel_p = fill_first(page, ["input[name='login-password']", "input[name='password']", "input[type='password']"], password)
    sel_s = None
    if click_one(page, ["button[type='submit']", "button:has-text('Login')", "button:has-text('Masuk')"]):
        sel_s = "submit"
    _log(f"  user={sel_u}  pass={sel_p}  submit={sel_s}")
    if not (sel_u and sel_p and sel_s):
        _log(f"  [GAGAL] Formulir login tidak terisi -> {page.url}")
        return False
    # Login BMKGSatu (Vue) dikirim di latar belakang lalu halaman berpindah sendiri:
    # tunggu sampai URL tidak lagi memuat "login" (maks. 30 detik).
    try:
        page.wait_for_url(lambda u: "login" not in u.lower(), timeout=30000)
    except PlaywrightTimeoutError:
        pass
    page.wait_for_timeout(1000)
    url  = page.url
    body = page.inner_text("body")
    if "login" not in url.lower() or any(k in body.lower() for k in ["logout", "keluar", "dashboard"]):
        _log(f"  [OK] Login berhasil -> {url}")
        return True
    _log(f"  [GAGAL] Login gagal -> {url}")
    _log(f"  Teks halaman: {' '.join(body.split())[:300]}")
    return False


def export_data(page, date_start=None, date_end=None):
    if date_start is None or date_end is None:
        date_start, date_end = get_last_month_range()
    _log(f"  Tanggal: {date_start:%d/%m/%Y} s/d {date_end:%d/%m/%Y}")
    _log(f"  Navigasi -> {URL_EXPORT}")
    page.goto(URL_EXPORT, timeout=60000, wait_until="domcontentloaded")
    page.wait_for_timeout(2000)

    for step, label, option in [("[1]", "Kategori", "Meteorologi"), ("[2]", "Form", "Pibal")]:
        _log(f"\n{step} {label}")
        if not select_vselect(page, label, option):
            _log(f"  [GAGAL] '{label}' tidak bisa dipilih, pengambilan data dihentikan")
            return None

    _log("\n[3] Group Parameter")
    try:
        page.locator(
            "xpath=//label[contains(normalize-space(),'Group Parameter')]"
            "/following-sibling::div[contains(@class,'v-select')]"
            "//button[contains(@class,'vs__clear')]"
        ).first.click(timeout=2000)
        page.wait_for_timeout(400)
    except Exception:
        pass
    select_vselect(page, "Group Parameter", "Pibal")

    for step, label, option in [
        ("[4]", "Balai",          "Region V"),
        ("[5]", "Provinsi",       "Papua"),
        ("[6]", "Kota/Kabupaten", "Biak Numfor"),
        ("[7]", "Stasiun",        "Frans Kaisiepo"),
    ]:
        _log(f"\n{step} {label}")
        select_vselect(page, label, option)

    _log("\n[8] Tanggal Awal-Akhir")
    fill_date_range(page, date_start, date_end)
    page.wait_for_timeout(600)

    _log("\n[9] Check All")
    if click_one(page, ["button:has-text('Check All')", "xpath=//button[contains(normalize-space(),'Check All')]"]):
        page.wait_for_timeout(400)
        _log("  'Check All' diklik")
    else:
        _log("  [WARN] 'Check All' tidak ditemukan")
    page.wait_for_timeout(400)

    _log("\n[10] Per Page -> 50")
    try:
        page.select_option("select#perPageSelect", "50", timeout=5000)
        page.wait_for_timeout(400)
        _log("  Per page = 50")
    except Exception as e:
        _log(f"  [WARN] perPageSelect: {str(e)[:80]}")

    fetch_btn = ["button:has-text('Fetch')", "xpath=//button[contains(normalize-space(),'Fetch')]"]
    for attempt in (1, 2):
        _log(f"\n[11] Klik Fetch (percobaan {attempt})")
        if not click_one(page, fetch_btn, timeout=5000):
            _log("  [GAGAL] Tombol Fetch tidak ditemukan!")
            return None
        _log("  Menunggu hasil server...")
        try:
            page.wait_for_load_state("networkidle", timeout=30000)
        except PlaywrightTimeoutError:
            pass
        if wait_table_ready(page):
            break
        _log("  [WARN] Tabel belum berisi data setelah 60 detik")

    _log(f"\n{'='*50}")
    _log(f"HASIL FETCH — URL: {page.url}")
    _log("=" * 50)

    df = scrape_table_all_pages(page)
    if df is not None and not df.empty:
        _log(f"\n[SUCCESS] {len(df)} baris data ditemukan.")
        _log(f"  Kolom: {list(df.columns)}")
    else:
        body = page.inner_text("body").lower()
        if any(k in body for k in ["no data", "tidak ada data", "kosong"]):
            _log("[INFO] Tidak ada data untuk periode ini.")
        else:
            _log("[WARN] Tabel tidak ditemukan")
    return df


RASON_TERM_CODES = {"I.P", "M.S", "P.E", "M.T", "P.D", "N.S", "A.R"}
RASON_NAS_BASE   = Path("/home/stametbiak/NAS-BIAK-RASON/Data")


def _rason_parse_filename(name):
    m = re.match(r"F(\d{4})(\d{2})(\d{2})(\d{2})", name, re.IGNORECASE)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}", m.group(4)
    return name, ""


def _rason_get_termination(evt_path):
    if not evt_path.exists():
        return ""
    with open(evt_path, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            m = re.search(r"\(([A-Z]\.[A-Z])\)", line)
            if m and m.group(1) in RASON_TERM_CODES:
                return m.group(1)
    return ""


def _rason_last_height(filepath):
    last = None
    with open(filepath, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            parts = [p.strip() for p in line.split(",")]
            try:
                int(parts[0])
                last = parts[2]
            except (ValueError, IndexError):
                continue
    return last


def _run_rason_extract(year=None, month=None):
    if year is None or month is None:
        date_start, _ = get_last_month_range()
        year, month   = date_start.year, date_start.month
    YEAR, MONTH = year, month
    OBS_DIR  = RASON_NAS_BASE / str(YEAR) / f"{MONTH:02d}" / "OBS"
    EVT_DIR  = RASON_NAS_BASE / str(YEAR) / f"{MONTH:02d}" / "EVT"
    OUT_FILE = DATA_RASON / f"rason_height_{YEAR}{MONTH:02d}.csv"

    _log(f"  OBS_DIR : {OBS_DIR}")
    _log(f"  OUT_FILE: {OUT_FILE}")

    if not OBS_DIR.exists():
        _log(f"  [WARN] OBS_DIR tidak ditemukan: {OBS_DIR}")
        return None

    twn_files = sorted(OBS_DIR.glob("*.TWN"))
    _log(f"  {len(twn_files)} file TWN ditemukan\n")

    daily = {}
    for twn_file in twn_files:
        tanggal, jam_utc = _rason_parse_filename(twn_file.name)
        height = _rason_last_height(twn_file)
        stem   = twn_file.stem
        evt_file = EVT_DIR / f"{stem}EVT.log"
        term = _rason_get_termination(evt_file)
        _log(f"  {twn_file.name}  ->  height={height} m  terminasi={term}")

        if tanggal not in daily:
            daily[tanggal] = {
                "tanggal": tanggal,
                "height_08": "", "terminasi_08": "",
                "height_20": "", "terminasi_20": "",
            }
        if jam_utc == "08":
            daily[tanggal]["height_08"]    = height or ""
            daily[tanggal]["terminasi_08"] = term
        elif jam_utc == "20":
            daily[tanggal]["height_20"]    = height or ""
            daily[tanggal]["terminasi_20"] = term

    total_days = cal.monthrange(YEAR, MONTH)[1]
    rows = []
    for day in range(1, total_days + 1):
        key = f"{YEAR}-{MONTH:02d}-{day:02d}"
        rows.append(daily.get(key, {
            "tanggal": key,
            "height_08": "", "terminasi_08": "",
            "height_20": "", "terminasi_20": "",
        }))

    columns = ["tanggal", "height_08", "terminasi_08", "height_20", "terminasi_20"]
    OUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(OUT_FILE, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=columns)
        writer.writeheader()
        writer.writerows(rows)

    _log(f"\n  [OK] Disimpan: {OUT_FILE}  ({len(rows)} baris)")
    return rows, columns


def _run_scraper(year, month):
    date_start, date_end = month_range(year, month)
    # Bulan berjalan: ambil data pibal hanya sampai hari ini
    fetch_end = min(date_end, date.today())
    with _state_lock:
        _state.update({
            'running': True, 'done': False, 'error': None, 'warning': None, 'log_lines': [],
            'summary': None, 'summary_columns': None, 'raw_data': None, 'raw_columns': None,
            'rason_data': None, 'rason_columns': None,
            'upper_air': None, 'period': f"{year}-{month:02d}",
        })
    _log(f"PERIODE: {period_label(year, month)} ({date_start:%d/%m/%Y} s/d {date_end:%d/%m/%Y})")
    login_ok      = False
    scraper_error = None
    pibal_summary = None   # pd.DataFrame, dipakai untuk merge akhir
    rason_rows    = None   # list[dict], dipakai untuk merge akhir
    try:
        with sync_playwright() as p:
            # patchright: Chrome asli + profil persisten, tanpa user_agent/header kustom.
            # headless=False: Chrome tampil di desktop server (layanan berjalan sebagai
            # systemd user service di sesi grafis) agar lolos verifikasi Cloudflare.
            matikan_pengelola_sandi(CHROME_PROFILE)
            context = p.chromium.launch_persistent_context(
                user_data_dir=str(CHROME_PROFILE),
                channel="chrome",
                headless=False,
                no_viewport=True,
                args=["--window-size=1280,900"],
            )
            page = context.pages[0] if context.pages else context.new_page()

            _log("=" * 50)
            _log("STEP 1 : LOGIN")
            _log("=" * 50)
            login_ok = login(page)
            if not login_ok:
                context.close()
                scraper_error = "Login gagal"
            else:
                _log("")
                _log("=" * 50)
                _log("STEP 2 : EXPORT DATA")
                _log("=" * 50)
                df = export_data(page, date_start, fetch_end)
                context.close()

                if df is not None and not df.empty:
                    pibal_summary = build_summary(df, date_start, date_end)
                    _log(f"\n[SUMMARY] {len(pibal_summary)} hari")
                    _log(pibal_summary.to_string(index=False))
                    simpan_csv_pibal(df, pibal_summary, year, month)
                    with _state_lock:
                        _state['summary'] = [{k: str(v) for k, v in row.items()} for row in pibal_summary.to_dict('records')]
                        _state['summary_columns'] = list(pibal_summary.columns)
                        _state['raw_data'] = [{k: str(v) for k, v in row.items()} for row in df.to_dict('records')]
                        _state['raw_columns'] = list(df.columns)
                else:
                    _log("[GAGAL] Data pibal tidak berhasil diambil dari BMKG Satu")
                    with _state_lock:
                        _state['warning'] = "Data pibal gagal diambil dari BMKG Satu, kolom Pibal kosong. Silakan fetch ulang."

        _log("")
        _log("=" * 50)
        _log("STEP 3 : RASON HEIGHT EXTRACT")
        _log("=" * 50)
        result = _run_rason_extract(year, month)
        if result:
            rason_rows, rason_cols = result
            with _state_lock:
                _state['rason_data']    = rason_rows
                _state['rason_columns'] = rason_cols
            _log(f"[SUMMARY] RASON: {len(rason_rows)} baris")
        else:
            _log("[WARN] RASON extract tidak menghasilkan data")

        _log("\n[STEP 4] Menggabungkan data Pibal + RASON...")
        upper_air = build_upper_air(date_start, date_end, pibal_summary, rason_rows)
        with _state_lock:
            _state['upper_air'] = upper_air
        _log(f"  [OK] {len(upper_air)} baris data udara atas")

        _log("\n[SELESAI] Proses berhasil diselesaikan!")
        with _state_lock:
            _state['running'] = False
            _state['done']    = True
            _state['error']   = scraper_error

    except Exception as e:
        import traceback
        _log(f"\n[ERROR] {e}")
        _log(traceback.format_exc())
        with _state_lock:
            _state['running'] = False
            _state['done']    = True
            _state['error']   = str(e)


# ─── Routes ───────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('index.html', signer_ph=_signer_placeholders())


@app.route('/api/start', methods=['POST'])
def start():
    body = request.get_json(silent=True) or {}
    try:
        year, month = parse_period(body.get('periode') or request.args.get('periode'))
    except ValueError as e:
        return jsonify({'status': 'invalid', 'error': str(e)}), 400
    with _state_lock:
        if _state['running']:
            return jsonify({'status': 'already_running'}), 409
        _state['running'] = True   # cegah dua klik beruntun memulai dua thread
    threading.Thread(target=_run_scraper, args=(year, month), daemon=True).start()
    return jsonify({'status': 'started', 'periode': f"{year}-{month:02d}"})


@app.route('/api/logs')
def logs():
    since = request.args.get('since', 0, type=int)
    with _state_lock:
        lines = _state['log_lines'][since:]
        return jsonify({
            'lines': lines,
            'total': len(_state['log_lines']),
            'running': _state['running'],
            'done': _state['done'],
            'error': _state['error'],
            'warning': _state['warning'],
            'period': _state['period'],
        })


@app.route('/api/results')
def results():
    with _state_lock:
        return jsonify({
            'summary': _state.get('summary'),
            'summary_columns': _state.get('summary_columns'),
            'raw_data': _state.get('raw_data'),
            'raw_columns': _state.get('raw_columns'),
            'rason_data': _state.get('rason_data'),
            'rason_columns': _state.get('rason_columns'),
            'upper_air': _state.get('upper_air'),
            'period': _state.get('period'),
        })


def _ae31_request_data():
    """(upper_air, signers) dari state dan query string, atau (None, None) bila belum ada data."""
    with _state_lock:
        upper_air = _state.get('upper_air')
    if not upper_air:
        return None, None
    signers = {
        role: {f: request.args.get(f"{role}_{f}", "") for f in ("nama", "gelar", "nip")}
        for role in AE31_SIGNERS
    }
    return upper_air, signers


NO_DATA_MSG = 'Belum ada data. Jalankan proses fetch terlebih dahulu.'


@app.route('/api/download/ae31')
def download_ae31():
    upper_air, signers = _ae31_request_data()
    if not upper_air:
        return jsonify({'error': NO_DATA_MSG}), 404
    buf, filename = build_ae31_xlsx(upper_air, signers)
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


@app.route('/api/download/ae31pdf')
def download_ae31_pdf():
    upper_air, signers = _ae31_request_data()
    if not upper_air:
        return jsonify({'error': NO_DATA_MSG}), 404
    try:
        buf, filename = build_ae31_pdf(upper_air, signers)
    except RuntimeError as e:
        return jsonify({'error': str(e)}), 500
    return send_file(buf, as_attachment=True, download_name=filename,
                     mimetype='application/pdf')


if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5004)
