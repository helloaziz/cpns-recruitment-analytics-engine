# CPNS 2026 Formasi Scraper & Decision Science Analytics Engine

Sistem **ETL (*Extract, Transform, Load*)**, pelacakan historis berbasis *Change Data Capture*, serta mesin **Decision Science & Multi-Criteria Decision Analysis (MCDA)** menggunakan **Python**, **SQLite**, dan **OpenPyXL** untuk seleksi CPNS 2026 (SSCASN BKN).

Proyek ini dirancang untuk mengunduh katalog formasi publik secara aman tanpa menyentuh endpoint pasca-login (aman bagi akun maupun NIK pribadi), menyimpan rekam jejak perubahan data di SQLite, serta menghasilkan workbook analitik interaktif siap pakai.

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

### 3. Mesin Decision Science & Laporan Excel (`scripts/`)
Menghasilkan workbook `.xlsx` interaktif dengan grafik dinamis, *conditional formatting*, *data validation*, serta pemodelan kuantitatif berikut:
* **Estimasi Persaingan Riil (`Est. Rasio SKB Riil` & `Pangsa Kuota Instansi`):** Menghitung rasio pelamar yang *sudah submit* berkas dibagi kuota tiket SKB (`3x kuota`), dibobot dengan pangsa kursi formasi terhadap total kursi instansi dan tingkat keterbukaan program studi pesaing.
* **Dynamic MCDA Weights (`Indeks ROI 0-100`):** Panel parameter bobot interaktif pada tab `Analisis Strategis` yang terhubung langsung lewat rumus Excel ke seluruh sheet, memungkinkan simulasi sensitivitas skenario (*Seimbang* vs *Fokus Peluang Lolos*) secara real-time.
* **Pareto Frontier Optimization & Scatter Plot:** Mengidentifikasi formasi `PARETO OPTIMAL` yang tidak terdominasi secara bersamaan pada dimensi **Gaji Tengah tertinggi** dan **Est. Rasio SKB Riil terendah**, lengkap dengan peta visual *XY Scatter Chart*.
* **Time-Series *Applicant Velocity* & Pita Proyeksi (`P10 - P50 - P90`):** Menghitung laju pertambahan pelamar harian (`+Pelamar/Hr`), mendeteksi instansi *Sleeping Giant* (`% Submit < 20%`), serta memproyeksikan rentang rasio penutupan skenario konservatif (`P10`), baseline linear (`P50`), dan lonjakan konversi *draft* (`P90`).
* **NLP / Regex *Text-Mining* Persyaratan (`Skor Filter Alami 0-100`):** Mengekstrak ambang IPK minimal, syarat bahasa asing (`TOEFL/IELTS/TOEIC`), peringkat akreditasi (`Unggul/A`), sertifikasi kompetensi/STR, batas usia maksimal, ikatan dinas, serta struktur tes SKB (CAT BKN vs Non-CAT).
* **Arbitrase Regional & Exact Unit Matching Pasal 40:** Membandingkan peluang penempatan **Pusat (Jakarta)** vs **Daerah** per jabatan serta mencocokkan kursi Umum dengan Kebutuhan Khusus pada unit lokasi dan kualifikasi pendidikan yang identik.
* **Data Quality & Coverage Audit Scorecard:** Mengukur kelengkapan gaji, presisi geokoding wilayah, cakupan rilis BKN, dan integritas metadata secara transparan di setiap laporan.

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
│   └── advanced_analytics.py    # Mesin MCDA, Pareto Frontier, Velocity P10-P90 & Data Quality
└── tests/                       # Unit test suite
```

---

## Instalasi & Cara Menjalankan

```bash
# 1. Install dependensi (Ubuntu / Debian / WSL)
sudo apt update && sudo apt install -y python3-openpyxl
chmod +x cek_ringkasan.sh update_dan_export.sh

# 2. Tarik data terbaru BKN ke SQLite & ekspor ke Excel
./update_dan_export.sh

# 3. Ekspor laporan Excel langsung dari database lokal (0 request ke server BKN)
python3 scripts/export_excel.py

# 4. Cek ringkasan kuota instan di terminal (< 0,1 detik | offline)
./cek_ringkasan.sh
./cek_ringkasan.sh --jatim
./cek_ringkasan.sh --madiun
```
