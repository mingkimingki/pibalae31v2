# Pibal Fetcher AE31

Aplikasi web untuk menyusun laporan bulanan AE31 (data udara atas) Stasiun
Meteorologi Frans Kaisiepo, Biak. Aplikasi ini:

1. mengambil data Pibal satu bulan dari menu Export Data BMKGSatu,
2. membaca ketinggian dan kode terminasi Rason dari berkas alat MGPS2 di NAS,
3. menggabungkan keduanya menjadi laporan AE31 dalam format `.xlsx` atau PDF.

## Cara pakai

1. Buka `http://<alamat-server>:5004`.
2. Pilih **Periode**. Pilihan awalnya bulan lalu; bulan berjalan juga bisa
   dipilih, dan data Pibal diambil sampai hari ini.
3. Klik **Mulai Fetch**. Jendela Chrome akan terbuka di desktop server; jangan
   ditutup sampai proses selesai. Kemajuannya tampil di **Log Proses**.
4. Buka tab **Hasil** untuk memeriksa tabel. Data bisa disalin per kolom atau
   sekaligus dengan **Salin Semua**.
5. Isi panel **Penandatangan Laporan AE31** bila perlu. Jika nama dikosongkan,
   nama, gelar, dan NIP bawaan yang dipakai.
6. Klik **Download AE31 (.xlsx)** atau **Download AE31 (PDF)**.

Hasil fetch untuk halaman web hanya disimpan di memori. Setelah layanan dimulai
ulang, lakukan fetch lagi sebelum mengunduh laporan.

## Kebutuhan sistem

- Linux dengan sesi desktop aktif. Chrome harus tampil di layar (tidak headless)
  agar lolos verifikasi Cloudflare BMKGSatu.
- Python 3 (saat ini dipakai 3.12).
- Google Chrome.
- LibreOffice Calc (`libreoffice-calc`), hanya untuk unduhan PDF.
- NAS Rason ter-mount di `/home/stametbiak/NAS-BIAK-RASON`.

## Pemasangan

```bash
cd /home/stametbiak/py_script/pibalae31v2
python3 -m venv .venv
.venv/bin/pip install flask gunicorn openpyxl pandas patchright
```

Buat berkas `.env` di folder proyek berisi akun BMKGSatu, lalu batasi aksesnya
dengan `chmod 600 .env`. Berkas ini tidak disimpan di git.

```
BMKGSATU_USERNAME=<username>
BMKGSATU_PASSWORD=<password>
```

`.env` dibaca setiap kali login, jadi penggantian password tidak memerlukan restart.

Lokasi NAS dan penandatangan bawaan diatur lewat konstanta di `app.py`:
`RASON_NAS_BASE` dan `AE31_SIGNERS`.

### Menjalankan sebagai layanan

Layanan berjalan sebagai systemd *user service* agar Chrome dapat tampil di sesi
desktop. Jika lokasi proyek berbeda, sesuaikan dulu path di berkas `.service`.

```bash
mkdir -p ~/.config/systemd/user
cp deploy/pibal-fetcher.service ~/.config/systemd/user/
systemctl --user daemon-reload
systemctl --user enable --now pibal-fetcher
```

Perintah sehari-hari:

```bash
systemctl --user status pibal-fetcher
systemctl --user restart pibal-fetcher    # setelah mengubah app.py
```

Pertahankan `--workers 1` pada gunicorn. Status dan hasil fetch disimpan di memori
satu proses, sehingga tidak terbagi antar-worker.

### Menjalankan manual

Hentikan dulu layanannya, karena keduanya memakai port 5004.

```bash
systemctl --user stop pibal-fetcher
.venv/bin/python app.py
```

## Struktur direktori

| Lokasi | Isi |
|---|---|
| `app.py` | Seluruh logika: fetch, ekstrak Rason, pembuatan laporan, dan rute web |
| `templates/index.html` | Halaman web |
| `AE31.xlsx` | Template laporan; wajib ada |
| `.env` | Akun BMKGSatu; dibuat sendiri, tidak ada di git |
| `deploy/` | Berkas layanan systemd |
| `arsip/` | Skrip lama yang berdiri sendiri; tidak dipakai `app.py` |
| `data/pibal/` | CSV hasil fetch Pibal |
| `data/rason/` | CSV hasil ekstrak Rason |
| `logs/` | Log akses dan galat gunicorn |
| `.patchright-profile/` | Profil Chrome khusus aplikasi, berisi sesi BMKGSatu |

`.env`, `data/`, `logs/`, `.venv/`, dan `.patchright-profile/` tidak disimpan di git.

## Berkas data

Setiap fetch menimpa CSV periode yang sama (`YYYYMM` = tahun dan bulan):

- `data/pibal/pibal_YYYYMM.csv`: data mentah dari BMKGSatu.
- `data/pibal/pibal_summary_YYYYMM.csv`: ringkasan harian pukul 06:00 dan 18:00.
- `data/rason/rason_height_YYYYMM.csv`: ketinggian (meter) dan kode terminasi.

Data Rason dibaca dari `Data/YYYY/MM/` di NAS: ketinggian dari baris data terakhir
`OBS/*.TWN`, kode terminasi dari `EVT/*EVT.log`.

## Isi laporan AE31

| Kolom laporan | Sumber |
|---|---|
| Rason 00:00 | Berkas MGPS2 berjam `08` |
| Pibal 06:00 | Data BMKGSatu pukul 06:00 |
| Rason 12:00 | Berkas MGPS2 berjam `20` |
| Pibal 18:00 | Data BMKGSatu pukul 18:00 |

- Ketinggian Rason dikonversi dari meter ke feet, lalu dibulatkan ke bawah ke
  kelipatan 100.
- Ketinggian Pibal diambil dari angka terakhir pada kolom Lapisan.
- Kolom Pibal 00:00 dan 12:00 dibiarkan kosong karena datanya tidak tersedia.
- Arti kode alasan tercetak di bawah tabel laporan.

## Mengatasi masalah

| Gejala | Yang diperiksa |
|---|---|
| `Login gagal` | Akun di `.env`, dan apakah jendela Chrome tertahan di verifikasi Cloudflare |
| Peringatan data Pibal gagal diambil | Baris `[WARN]`/`[GAGAL]` di Log Proses, lalu fetch ulang |
| `OBS_DIR tidak ditemukan`, kolom Rason kosong | NAS ter-mount dan folder bulan tersebut ada |
| Chrome tidak terbuka | Layanan berjalan dengan `systemctl --user` dan sesi desktop aktif |
| Unduhan PDF gagal | `libreoffice-calc` terpasang |
| Halaman web tidak terbuka | `systemctl --user status pibal-fetcher` dan `logs/error.log` |
