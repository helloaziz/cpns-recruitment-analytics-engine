# CPNS 2026 Formasi Scraper & Monitor

Alat pemantau, penyaring, dan pengekspor data formasi **CPNS 2026 (SSCASN BKN)** berbasis Python dan SQLite. Proyek ini dirancang khusus untuk memantau katalog formasi publik secara aman tanpa menyentuh endpoint pasca-login (aman bagi akun/NIK pribadi).

## Ringkasan Fitur

* **Pemantauan Katalog Publik BKN & Auto-Discovery UUID:** Mengunduh seluruh dataset formasi dari endpoint publik SSCASN (`/portal/api/spf/<uuid>`) dalam satu permintaan terkompresi (`gzip`), serta otomatis mendeteksi URL UUID terbaru dari portal `daftar-formasi` apabila server BKN membalas `HTTP 404`.
* **Perlindungan Anti-Ban WAF:** Dilengkapi jeda acak (*jitter*), rotasi `User-Agent`, *cache* HTTP (`ETag` / `If-Modified-Since` -> `HTTP 304`), *cooldown* 30 menit, serta *circuit breaker* otomatis (`data/.waf_lock`) selama 3–4 jam jika terkena `HTTP 403`/`429`.
* **Pelacakan Riwayat SQLite (`data/pemantau.db`):** Mencatat setiap *snapshot* pembaruan dari BKN, mendeteksi formasi baru (`+baru`), menonaktifkan formasi yang ditarik (`-dihapus`), dan memperbarui perubahan kuota/gaji secara otomatis.
* **Ringkasan Instan di Terminal (`./cek_ringkasan.sh`):** Menampilkan rekap kuota per instansi, jabatan, dan wilayah dalam <0,1 detik langsung dari database lokal (`0 request` ke server BKN).
* **Ekspor Excel Interaktif (`scripts/export_excel.py`):** Menghasilkan workbook `.xlsx` lengkap dengan tab `Dashboard` (KPI & grafik dinamis), `Semua Formasi`, tab **`Prioritas - <Wilayah>`** yang menyesuaikan input terminal, tab per instansi, penanda wilayah ambigu `Cek PDF`, serta pengarsipan otomatis file Excel lama ke `exports/archive/`, serta tabel statistik pelamar nasional resmi IG BKN (`scripts/ig_bkn_stats.py`) di bagian bawah `Dashboard`.
* **Dashboard Web Lokal (`web/`):** Antarmuka pencarian lokal berbasis `http.server` di `http://127.0.0.1:8080`.

## Struktur Proyek

```text
.
├── config.json             # Konfigurasi URL endpoint API, interval, & jadwal CPNS
├── cek_ringkasan.sh        # Pintasan CLI untuk cek rekap kuota lokal (offline)
├── update_dan_export.sh    # Skrip utama: tarik data API BKN + ekspor ke Excel
├── requirements.txt        # Daftar dependensi Python
├── pemantau/               # Mesin inti scraper, scheduler, HTTP server, & SQLite store
├── scripts/
│   ├── cek_ringkasan.py    # Query ringkasan cepat dari SQLite
│   ├── export_excel.py     # Generator laporan Excel multi-sheet & dashboard
│   └── build_pages.py      # Pembangun aset JSON statis
├── tests/                  # Unit test suite
└── web/                    # Aset frontend dashboard web lokal
```

## Instalasi & Dependencies

Modul inti pemantau (`pemantau/`) berjalan menggunakan **Python 3 Standard Library** (`urllib`, `sqlite3`, `json`, `http.server`), sedangkan skrip ekspor Excel (`scripts/export_excel.py`) membutuhkan pustaka **`openpyxl`**.

1. **Pastikan Python 3.10+ terpasang:**
   ```bash
   python3 --version
   ```

2. **Install dependensi (`openpyxl`):**
   * **Ubuntu / Debian / WSL (disarankan):**
     ```bash
     sudo apt update && sudo apt install -y python3-openpyxl
     ```
   * **Alternatif via `pip` (Virtual Environment):**
     ```bash
     python3 -m venv .venv
     source .venv/bin/activate
     pip install -r requirements.txt
     ```

3. **Beri izin eksekusi pada skrip shell (jika baru *clone*):**
   ```bash
   chmod +x cek_ringkasan.sh update_dan_export.sh
   ```

## Cara Menjalankan (Quick Start)

1. **Tarik data terbaru BKN ke SQLite dan langsung ekspor ke Excel:**
   ```bash
   ./update_dan_export.sh
   ```
2. **Cek ringkasan kuota di terminal tanpa mengunduh ulang API:**
   ```bash
   ./cek_ringkasan.sh
   ```

---

## Cheat Sheet Perintah Harian

### 1. Masuk ke Folder Proyek
```bash
cd ~/pemantau-cpns-2026
```

### 2. Cek Ringkasan Cepat di Terminal (0,1 Detik | 0 Request API BKN)
```bash
# Rekap global S-1 Sistem Informasi & D-III Teknik Komputer Kontrol:
./cek_ringkasan.sh

# Bandingkan instansi & jabatan khusus wilayah tertentu:
./cek_ringkasan.sh --jatim
./cek_ringkasan.sh --madiun
./cek_ringkasan.sh --jakarta
./cek_ringkasan.sh --cekpdf
./cek_ringkasan.sh --wilayah "Ponorogo"

# Cek jurusan lain (bisa digabung dengan filter wilayah):
./cek_ringkasan.sh "S-1 Teknik Informatika"
./cek_ringkasan.sh --jatim "S-1 Teknik Informatika"
```

### 3. Perintah Utama (Update Database BKN + Ekspor ke Excel)
```bash
# Normal (aman: otomatis skip unduh API jika belum lewat 30 menit / sedang kena lock WAF):
./update_dan_export.sh

# Paksa tarik data terbaru dari server BKN sekarang juga (lewati cooldown 30 menit):
./update_dan_export.sh --force
```

### 4. Ekspor Excel Saja (Tanpa Internet / 0 Request ke API BKN)
```bash
python3 scripts/export_excel.py
```
*Catatan fitur Excel:*
* Nama file otomatis menyertakan wilayah (tidak saling menimpa).
* File Excel lama otomatis dirapikan ke folder `exports/archive/`.
* Tab `Prioritas - <Wilayah>` otomatis dibuat sesuai input `3a`/`3b` & urut ketikan.
* Kode wilayah ambigu (`Wilayah I/II/III`) dilabeli `Cek PDF` (sorotan kuning).
* Kolom `Jumlah Pelamar` & `Rasio (1 : X)` tersedia untuk pengisian data rasio manual.

### 5. Update Database BKN Saja (Tanpa Ekspor Excel)
```bash
# Cek sekali (menghormati cooldown 30 menit):
python3 -m pemantau --once

# Paksa cek ulang sekarang juga:
python3 -m pemantau --once --force
```

### 6. Buka Hasil Excel & Folder di Windows Explorer (WSL)
```bash
# Buka folder proyek di Windows Explorer:
explorer.exe .

# Buka folder arsip file Excel lama:
explorer.exe exports/archive
```

### 7. Dashboard Web Lokal (Opsional)
```bash
# Jalankan web lokal di [http://127.0.0.1:8080](http://127.0.0.1:8080) (cek otomatis tiap 30 menit):
python3 -m pemantau

# Buka web lokal hanya untuk lihat data tanpa request ke API BKN:
python3 -m pemantau --no-monitor
# (Tekan Ctrl + C di terminal untuk mematikan server web lokal)
```

### 8. Cek Keamanan WAF & Unit Test
```bash
# Cek apakah kunci pengaman WAF (3-4 jam) sedang aktif:
cat data/.waf_lock

# Hapus kunci WAF manual jika perlu (atau langsung pakai flag --force):
rm -f data/.waf_lock

# Pastikan seluruh kode proyek berjalan normal tanpa error:
python3 -m unittest discover -s tests
```

### Panduan Pengisian Filter Saat Ekspor Excel
| No | Kolom Filter | Cara Pengisian |
| :--- | :--- | :--- |
| **1** | **Nama Instansi** | `[Enter]` = Semua instansi |
| **2** | **Nama Jabatan** | `[Enter]` = Semua jabatan (atau ketik: `Pranata Komputer`) |
| **3a** | **Tingkat Pemerintah** | `[Enter]` = Semua \| Pilihan: `PUSAT`, `PEMPROV`, `KAB-KOTA`, `PROVINSI`, `PULAU` |
| **3b** | **Nama Wilayah** | `[Enter]` = Seluruh Indonesia \| Contoh: `Jawa Timur, Ponorogo, Jakarta` (urutan menentukan prioritas) |
| **4** | **Jenis Formasi** | `UMUM, LULUSAN TERBAIK` |
| **5** | **Nama Pendidikan** | `S-1 Sistem Informasi` (atau `D-III Teknik Komputer Kontrol`) |
## Fitur Analisis Excel & Simulasi Peluang

- **Grafik Top 10 Gaji Tertinggi Aktual**: Mengurutkan grafik *Estimasi Gaji Tertinggi per Instansi* di sheet `Dashboard` berdasarkan nominal gaji maksimal tertinggi lintas instansi.
- **Rekap Pelamar Nasional IG BKN (`@bkngoidofficial`)**: Membandingkan jumlah pelamar, submit berkas, kuota instansi, rasio kursi (`1 : X`), tiket SKB (`3x kuota`), dan status keketatan (`RENDAH`, `SEDANG`, `KETAT`).
- **Analisis Tiket SKB & Irisan Prodi**: Menampilkan kuota lolos SKD (`3x`), jumlah prodi pesaing, dan rekomendasi strategi per formasi.
- **Indeks Filter Alami (`0-5`) & Skor Peluang & Gaji (`0-100`)**: Skor hambatan syarat administrasi (TOEFL, sertifikat/STR, IPK >= 3,25, akreditasi, usia < 35) serta indeks komposit bobot gaji (40%), tiket SKB (30%), eksklusivitas prodi (20%), dan filter alami (10%).
- **Peta Potensi Optimalisasi (Pasal 40 PermenPANRB 18/2026)**: Memetakan alokasi *Cum Laude*, *Disabilitas*, dan kebutuhan khusus lain pada unit yang sama sebagai potensi limpahan kursi.
- **Ekstraksi Struktur SKB, Batas Usia & Ikatan Dinas**: Mendeteksi komponen tes non-CAT (Wawancara, Psikotes, Praktik Kerja), batas usia maksimal, dan durasi wajib mengabdi.
- **Tab `Simulasi Pilihan`**: Perbandingan 5 formasi incaran dengan dropdown baris dari `Semua Formasi` serta kalkulator integrasi nilai akhir **SKD (40%) + SKB (60%)**.

### Instalasi & Ekspor Default

```bash
pip install -r requirements.txt
./update_dan_export.sh
# atau ekspor langsung dari database lokal:
python3 scripts/export_excel.py
```
