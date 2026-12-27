import json
import sys
from pathlib import Path
from patchright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
from datetime import date, timedelta
import pandas as pd

URL_LOGIN  = "https://bmkgsatu.bmkg.go.id/login"
URL_EXPORT = "https://bmkgsatu.bmkg.go.id/exportdata"
ROOT       = Path(__file__).resolve().parent.parent   # folder utama proyek
ENV_FILE   = ROOT / ".env"   # kredensial BMKGSatu, tidak masuk git
DATA_PIBAL = ROOT / "data" / "pibal"
DEBUG      = False  # True -> simpan screenshot tiap langkah

sys.stdout.reconfigure(encoding="utf-8")


# ── Helpers ───────────────────────────────────────────────────────────────────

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
    today     = date.today()
    first_cur = date(today.year, today.month, 1)
    last_prev = first_cur - timedelta(days=1)
    return date(last_prev.year, last_prev.month, 1), last_prev


def screenshot(page, name):
    if DEBUG:
        page.screenshot(path=name)


def click_one(page, selectors, timeout=3000):
    """Coba klik selector satu per satu, kembalikan True jika berhasil."""
    for sel in selectors:
        try:
            page.click(sel, timeout=timeout)
            return True
        except Exception:
            continue
    return False


def fill_first(page, selectors, value, timeout=3000):
    """Isi field pertama yang ditemukan, kembalikan selector yang berhasil."""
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


# ── v-select ──────────────────────────────────────────────────────────────────

def _click_option(page, text, timeout=3000):
    return click_one(page, [
        f"li.vs__dropdown-option:has-text('{text}')",
        f"[role='option']:has-text('{text}')",
    ], timeout)


def select_vselect(page, label_text, option_text, wait_after=800):
    print(f"  [{label_text}] -> '{option_text}'")
    close_dropdown(page)

    toggle_xp = (
        f"xpath=//label[contains(normalize-space(),'{label_text}')]"
        f"/following-sibling::div[contains(@class,'v-select')]"
        f"//div[contains(@class,'vs__dropdown-toggle')]"
    )
    try:
        page.locator(toggle_xp).first.click(timeout=5000)
    except Exception as e:
        print(f"    [WARN] {str(e)[:80]}")
        return False

    try:
        page.wait_for_selector("ul.vs__dropdown-menu:visible", timeout=5000)
    except PlaywrightTimeoutError:
        page.wait_for_timeout(600)

    if _click_option(page, option_text, 2000):
        page.wait_for_timeout(wait_after)
        print("    OK")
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
        print("    OK (via search)")
        return True

    try:
        opts = [t.strip() for t in page.locator("li.vs__dropdown-option").all_text_contents() if t.strip()]
        print(f"    [WARN] '{option_text}' tidak ada. Tersedia: {opts[:10]}")
    except Exception:
        print(f"    [WARN] '{option_text}' tidak ditemukan")
    close_dropdown(page)
    return False


# ── Tanggal ───────────────────────────────────────────────────────────────────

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
            print(f"  Tanggal: {result}")
            return True
        print(f"  [WARN] flatpickr: {result}")
    except Exception as e:
        print(f"  [WARN] flatpickr: {e}")

    # Fallback: ketik manual
    try:
        inp = page.locator("input.flatpickr-input").first
        inp.click(timeout=3000)
        page.wait_for_timeout(300)
        inp.press("Control+a")
        inp.type(f"{date_start:%d/%m/%Y} to {date_end:%d/%m/%Y}", delay=50)
        page.keyboard.press("Enter")
        page.wait_for_timeout(400)
        val = inp.input_value(timeout=1000)
        print(f"  Tanggal (keyboard): {val or 'kosong'}")
        return bool(val and val.strip())
    except Exception as e:
        print(f"  [WARN] tanggal fallback: {e}")
    return False


# ── Scrape tabel + pagination ─────────────────────────────────────────────────

def scrape_table_all_pages(page):
    all_rows, headers, page_num = [], [], 1

    while True:
        try:
            if not headers:
                th_els = page.locator("table[role='table'] thead th div").all()
                if not th_els:
                    th_els = page.locator("table[role='table'] thead th").all()
                headers = [th.inner_text(timeout=2000).strip() for th in th_els]

            rows = page.locator("table[role='table'] tbody tr[role='row']").all()
            print(f"  Halaman {page_num}: {len(rows)} baris")
            for row in rows:
                all_rows.append([
                    c.inner_text(timeout=2000).strip()
                    for c in row.locator("td[role='cell']").all()
                ])

            nxt = page.locator(
                f"button[role='menuitemradio'][aria-label='Go to page {page_num + 1}']"
            ).first
            if nxt.count() > 0:
                nxt.click(timeout=3000)
                page.wait_for_timeout(1200)
                page_num += 1
            else:
                break
        except Exception as e:
            print(f"  [WARN] Halaman {page_num}: {e}")
            break

    if not headers or not all_rows:
        return None
    ncols = len(headers)
    return pd.DataFrame(
        [r[:ncols] + [""] * (ncols - len(r)) for r in all_rows],
        columns=headers,
    )


# ── Summary CSV ───────────────────────────────────────────────────────────────

def _last_ribuan(s):
    """Ambil nilai ribuan terakhir dari string 'a,b,c,...' (misal 6000 dari '-1,1000,...,6000')."""
    if not s or str(s).strip().lower() in ("", "null"):
        return ""
    parts = str(s).split(",")
    for p in reversed(parts):
        try:
            return int(p.strip())
        except ValueError:
            continue
    return ""


def build_summary_csv(df, date_start, date_end):
    """
    Dari DataFrame pibal, buat tabel ringkasan harian:
    Tanggal | Lapisan 06:00 | Terminasi 06:00 | Lapisan 18:00 | Terminasi 18:00
    """
    tmp = df.copy()
    tmp["ts"]      = pd.to_datetime(tmp["Data Timestamp"], errors="coerce")
    tmp["tanggal"] = tmp["ts"].dt.date
    tmp["jam"]     = tmp["ts"].dt.strftime("%H:%M")
    tmp["lap_val"] = tmp["Lapisan"].apply(_last_ribuan)

    # Satu baris per hari, urut dari tanggal_awal s/d tanggal_akhir
    records = []
    d = date_start
    while d <= date_end:
        hari = tmp[tmp["tanggal"] == d]
        r06  = hari[hari["jam"] == "06:00"]
        r18  = hari[hari["jam"] == "18:00"]

        records.append({
            "Tanggal"        : d.strftime("%d/%m/%Y"),
            "Lapisan 06:00"  : r06.iloc[0]["lap_val"]                  if not r06.empty else "",
            "Terminasi 06:00": r06.iloc[0]["Penghentian Pengamatan"]    if not r06.empty else "",
            "Lapisan 18:00"  : r18.iloc[0]["lap_val"]                  if not r18.empty else "",
            "Terminasi 18:00": r18.iloc[0]["Penghentian Pengamatan"]    if not r18.empty else "",
        })
        d += timedelta(days=1)

    summary  = pd.DataFrame(records)
    out_file = DATA_PIBAL / f"pibal_summary_{date_start:%Y%m}.csv"
    summary.to_csv(out_file, index=False, encoding="utf-8-sig")

    print(f"\n[SUMMARY] {out_file} ({len(summary)} hari)")
    print(summary.to_string(index=False))
    return summary


# ── Login ─────────────────────────────────────────────────────────────────────

def login(page):
    print(f"  Membuka: {URL_LOGIN}")
    page.goto(URL_LOGIN, timeout=60000, wait_until="domcontentloaded")
    page.wait_for_timeout(1500)

    username, password = baca_kredensial()
    sel_u = fill_first(page, ["input[name='login-email']", "input[name='username']", "input[type='text']"], username)
    sel_p = fill_first(page, ["input[name='login-password']", "input[name='password']", "input[type='password']"], password)
    sel_s = None
    if click_one(page, ["button[type='submit']", "button:has-text('Login')", "button:has-text('Masuk')"]):
        sel_s = "submit"
    print(f"  user={sel_u}  pass={sel_p}  submit={sel_s}")

    # Login BMKGSatu (Vue) dikirim di latar belakang lalu halaman berpindah sendiri:
    # tunggu sampai URL tidak lagi memuat "login" (maks. 30 detik).
    try:
        page.wait_for_url(lambda u: "login" not in u.lower(), timeout=30000)
    except PlaywrightTimeoutError:
        pass
    page.wait_for_timeout(1000)
    screenshot(page, "01_after_login.png")

    url  = page.url
    body = page.inner_text("body")
    if "login" not in url.lower() or any(k in body.lower() for k in ["logout", "keluar", "dashboard"]):
        print(f"  [OK] Login berhasil -> {url}")
        return True
    print(f"  [GAGAL] Login gagal -> {url}")
    return False


# ── Export Data ───────────────────────────────────────────────────────────────

def export_data(page):
    date_start, date_end = get_last_month_range()
    print(f"  Tanggal: {date_start:%d/%m/%Y} s/d {date_end:%d/%m/%Y}")
    print(f"  Navigasi -> {URL_EXPORT}")
    page.goto(URL_EXPORT, timeout=60000, wait_until="domcontentloaded")
    page.wait_for_timeout(2000)
    screenshot(page, "02_export_awal.png")

    # ── Dropdown ──────────────────────────────────────────────────────────────
    for step, label, option in [
        ("[1]", "Kategori",       "Meteorologi"),
        ("[2]", "Form",           "Pibal"),
    ]:
        print(f"\n{step} {label}")
        select_vselect(page, label, option)

    print("\n[3] Group Parameter")
    try:                                          # clear multi-select dulu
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
        print(f"\n{step} {label}")
        select_vselect(page, label, option)

    screenshot(page, "03_setelah_dropdown.png")

    # ── Tanggal ───────────────────────────────────────────────────────────────
    print("\n[8] Tanggal Awal-Akhir")
    fill_date_range(page, date_start, date_end)
    page.wait_for_timeout(600)
    screenshot(page, "04_setelah_tanggal.png")

    # ── Check All ─────────────────────────────────────────────────────────────
    print("\n[9] Check All")
    if click_one(page, [
        "button:has-text('Check All')",
        "xpath=//button[contains(normalize-space(),'Check All')]",
    ]):
        page.wait_for_timeout(400)
        print("  'Check All' diklik")
    else:
        print("  [WARN] 'Check All' tidak ditemukan")
    page.wait_for_timeout(400)
    screenshot(page, "05_sebelum_fetch.png")

    # ── Per page = 50 ─────────────────────────────────────────────────────────
    print("\n[10] Per Page -> 50")
    try:
        page.select_option("select#perPageSelect", "50", timeout=5000)
        page.wait_for_timeout(400)
        print("  Per page = 50")
    except Exception as e:
        print(f"  [WARN] perPageSelect: {str(e)[:80]}")

    # ── Fetch ─────────────────────────────────────────────────────────────────
    print("\n[11] Klik Fetch")
    if not click_one(page, [
        "button:has-text('Fetch')",
        "xpath=//button[contains(normalize-space(),'Fetch')]",
    ], timeout=5000):
        print("  [GAGAL] Tombol Fetch tidak ditemukan!")
        screenshot(page, "06_fetch_gagal.png")
        return None

    print("  Menunggu hasil server (maks. 120 detik)...")
    # Sebelum data datang, tabel hanya berisi satu sel placeholder
    # "Data tidak tersedia untuk filter terpilih".
    try:
        page.wait_for_function(
            """() => [...document.querySelectorAll("table[role='table'] tbody tr")]
                      .some(tr => tr.querySelectorAll('td').length > 1)""",
            timeout=120000)
    except PlaywrightTimeoutError:
        print("  [INFO] Tabel tetap kosong setelah 120 detik (tidak ada data?)")
    page.wait_for_timeout(1000)
    screenshot(page, "06_hasil_fetch.png")

    # ── Scrape -> DataFrame ───────────────────────────────────────────────────
    print(f"\n{'='*50}\nHASIL FETCH\nURL: {page.url}")

    df = scrape_table_all_pages(page)
    if df is not None and not df.empty:
        DATA_PIBAL.mkdir(parents=True, exist_ok=True)
        csv_file = DATA_PIBAL / f"pibal_{date_start:%Y%m}.csv"
        df.to_csv(csv_file, index=False, encoding="utf-8-sig")
        print(f"\n[SUCCESS] {len(df)} baris data.")
        print(f"  Kolom   : {list(df.columns)}")
        print(f"  Disimpan: {csv_file}")
        print(f"\n{df.head(3).to_string(index=False)}")
        build_summary_csv(df, date_start, date_end)
    else:
        body = page.inner_text("body").lower()
        if any(k in body for k in ["no data", "tidak ada data", "kosong"]):
            print("[INFO] Tidak ada data untuk periode ini.")
        else:
            print("[WARN] Tabel tidak ditemukan — cek 06_hasil_fetch.png")

    print("=" * 50)
    return df


# ── Main ──────────────────────────────────────────────────────────────────────

def run():
    with sync_playwright() as p:
        # Setelan anjuran patchright: Chrome asli, profil persisten, headless=False,
        # no_viewport, tanpa user_agent/header kustom.
        matikan_pengelola_sandi(ROOT / ".patchright-profile")
        context = p.chromium.launch_persistent_context(
            user_data_dir=str(ROOT / ".patchright-profile"),
            channel="chrome",
            headless=False,
            no_viewport=True,
            args=["--window-size=1280,900"],
        )
        page = context.pages[0] if context.pages else context.new_page()

        print("=" * 50)
        print("STEP 1 : LOGIN")
        print("=" * 50)
        if not login(page):
            context.close()
            return

        print("\n" + "=" * 50)
        print("STEP 2 : EXPORT DATA")
        print("=" * 50)
        export_data(page)

        context.close()


if __name__ == "__main__":
    run()
