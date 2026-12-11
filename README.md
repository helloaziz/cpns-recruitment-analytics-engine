# CPNS 2026 Formasi Scraper & Recruitment Analytics Engine

Sistem **ETL (*Extract, Transform, Load*)**, pemantau perubahan katalog formasi secara historis, serta mesin analitik peluang berbasis **Python**, **SQLite**, dan **OpenPyXL** untuk data seleksi CPNS 2026 (SSCASN BKN).

Proyek ini dirancang khusus untuk mengunduh katalog formasi publik secara aman tanpa menyentuh endpoint pasca-login (aman bagi akun maupun NIK pribadi), menyimpan rekam jejak perubahan data di SQLite, serta menghasilkan laporan analitik multi-sheet Excel siap pakai.

---

## Arsitektur & Fitur Utama

### 1. Mesin Scraper Publik & Perlindungan Anti-Ban (`pemantau/`)
* **Auto-Discovery UUID Katalog Publik:** Mengunduh seluruh dataset formasi nasional (`28.683` paket formasi / `142.954` kuota) dari endpoint publik SSCASN (`/portal/api/spf/<uuid>`) dalam satu permintaan terkompresi (`gzip`), serta otomatis mendeteksi UUID terbaru apabila endpoint berubah (`HTTP 404`).
* **WAF & Rate-Limit Safeguard:** Dilengkapi *random jitter*, rotasi `User-Agent`, validasi cache HTTP (`ETag` / `If-Modified-Since` -> `HTTP 304`), jeda *cooldown* 30 menit, serta *circuit breaker* otomatis (`data/.waf_lock`) selama 3-4 jam apabila server membalas `HTTP 403/429`.
* **Zero-Credential Design:** Seluruh alur kerja hanya mengakses metadata publik tanpa menyimpan kredensial akun, sesi login, maupun data identitas pribadi.

### 2. Data Warehouse & Pelacakan Historis SQLite (`data/pemantau.db`)
* **Change Data Capture (CDC):** Mencatat setiap eksekusi pengambilan data pada tabel `runs` dan `changes`, mendeteksi formasi baru (`+baru`), menonaktifkan formasi yang ditarik (`-dihapus`), serta melacak perubahan kuota dan rentang gaji.
* **Penyimpanan Snapshot Pelamar Nasional (`ig_bkn_history`):** Menyimpan data rilis statistik pelamar nasional resmi BKN lintas tanggal untuk analisis laju pendaftaran (*time-series*).
* **Kueri Instan Offline (`./cek_ringkasan.sh`):** Menampilkan rekap kuota per instansi, jabatan, dan wilayah dalam `< 0,1 detik` langsung dari SQLite tanpa mengirim permintaan ke server BKN.

### 3. Mesin Analitik Lanjutan & Laporan Excel (`scripts/`)
Menghasilkan workbook `.xlsx` interaktif yang dilengkapi grafik dinamis, *conditional formatting*, *data validation*, serta pemodelan kuantitatif berikut:
* **Estimasi Persaingan Riil (`Est. Rasio SKB Riil` & `Pangsa Kuota Instansi`):** Menghitung rasio pelamar yang *sudah submit* berkas dibagi kuota tiket SKB (`3x kuota`), dibobot dengan pangsa kursi formasi terhadap total kursi instansi dan tingkat keterbukaan program studi pesaing.
* **Time-Series *Applicant Velocity* & *Sleeping Giant* Detector:** Menghitung laju pertambahan pelamar harian (`+Pelamar/Hari`) dan kecepatan submit (`+Submit/Hari`) antar-rilis BKN, menandai instansi dengan rasio submit `< 20%` (*Sleeping Giant*), serta memproyeksikan rasio akhir hingga penutupan pendaftaran.
* **NLP / Regex *Text-Mining* Persyaratan (`Skor Filter Alami 0-100`):** Mengekstrak ambang IPK minimal, syarat bahasa asing (`TOEFL/IELTS/TOEIC`), peringkat akreditasi (`Unggul/A`), sertifikasi kompetensi/STR, batas usia maksimal, ikatan dinas, serta struktur tes SKB (CAT BKN vs Non-CAT).
* **Indeks ROI Formasi (`0-100`) & Arbitrase Regional:** Menyusun peringkat *Hidden Gem* berdasarkan skor komposit gaji tengah, tiket SKB, eksklusivitas prodi, filter alami, dan kelonggaran instansi, serta membandingkan peluang penempatan **Pusat (Jakarta)** vs **Daerah**.
* **Exact Unit Matching Pasal 40 (PermenPANRB 18/2026):** Mencocokkan alokasi formasi Umum dengan alokasi Kebutuhan Khusus (*Cum Laude*, Disabilitas, Putra/Putri Daerah) pada instansi, jabatan, lokasi unit, dan kualifikasi pendidikan yang persis sama sebagai indikator potensi limpahan kursi.
* **Tab `Simulasi Pilihan`:** Perbandingan interaktif hingga 5 formasi incaran via dropdown baris disertai kalkulator integrasi nilai akhir **SKD (40%) + SKB (60%)**.

---

## Struktur Proyek

```text
.
├── config.json                  # Konfigurasi endpoint publik API, interval, & jadwal CPNS
├── cek_ringkasan.sh             # Pintasan CLI untuk cek rekap kuota lokal (offline)
├── update_dan_export.sh         # Skrip utama: tarik data API BKN + ekspor ke Excel
├── requirements.txt             # Daftar dependensi Python
├── data/
│   └── pemantau.db              # Database SQLite berisi katalog formasi, syarat, & riwayat BKN
├── pemantau/                    # Mesin inti scraper, scheduler, & SQLite store
├── scripts/
│   ├── cek_ringkasan.py         # Kueri ringkasan cepat dari SQLite
│   ├── export_excel.py          # Generator workbook Excel multi-sheet & Dashboard
│   ├── ig_bkn_stats.py          # Modul statistik pelamar nasional resmi BKN
│   └── advanced_analytics.py    # Mesin ROI, Applicant Velocity, Arbitrase Regional & Pasal 40
└── tests/                       # Unit test suite
```

---

## Instalasi & Dependencies

Modul inti pemantau (`pemantau/`) berjalan menggunakan **Python 3.10+ Standard Library** (`urllib`, `sqlite3`, `json`), sedangkan generator laporan Excel (`scripts/export_excel.py`) membutuhkan pustaka `openpyxl`.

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
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
```
3. **Beri izin eksekusi pada skrip shell (jika baru *clone*):**
```bash
chmod +x cek_ringkasan.sh update_dan_export.sh
```

---

## Cara Menjalankan (Quick Start)

1. **Tarik data terbaru BKN ke SQLite dan langsung ekspor ke Excel:**
```bash
./update_dan_export.sh
```
2. **Ekspor laporan Excel langsung dari database lokal (0 request ke server BKN):**
```bash
python3 scripts/export_excel.py
```
3. **Cek ringkasan kuota di terminal tanpa mengunduh ulang API:**
```bash
./cek_ringkasan.sh
```

---

## Cheat Sheet Perintah Harian

```bash
# 1. Cek ringkasan cepat di terminal (< 0,1 detik | 0 request API BKN)
./cek_ringkasan.sh
./cek_ringkasan.sh --jatim
./cek_ringkasan.sh --madiun
./cek_ringkasan.sh --jakarta
./cek_ringkasan.sh --wilayah "Ponorogo"
./cek_ringkasan.sh --jatim "S-1 Teknik Informatika"

# 2. Update database BKN + ekspor ke Excel
./update_dan_export.sh          # Menghormati cooldown 30 menit & WAF lock
./update_dan_export.sh --force  # Lewati cooldown 30 menit

# 3. Update database SQLite saja (tanpa ekspor Excel)
python3 -m pemantau --once

# 4. Jalankan unit test
python3 -m unittest discover -s tests
```

### Panduan Pengisian Filter saat Ekspor Excel (`scripts/export_excel.py`)

| No. | Kolom Filter | Contoh Pengisian |
| :---: | :--- | :--- |
| **1** | **Nama Instansi** | `[Enter]` = Semua instansi (atau ketik nama instansi tertentu) |
| **2** | **Nama Jabatan** | `[Enter]` = Semua jabatan (contoh: `Pranata Komputer`) |
| **3a** | **Tingkat Pemerintah** | `[Enter]` = Semua \| Pilihan: `PUSAT`, `PEMPROV`, `KAB-KOTA`, `PROVINSI`, `PULAU` |
| **3b** | **Nama Wilayah** | `[Enter]` = Nasional \| Contoh: `Jawa Timur, Ponorogo, Jakarta` |
| **4** | **Jenis Formasi** | `UMUM, LULUSAN TERBAIK` |
| **5** | **Nama Pendidikan** | `S-1 Sistem Informasi` (atau gabung koma untuk beberapa prodi) |
