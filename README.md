# CPNS 2026 Formasi Scraper & Decision Science Analytics Engine

![CI](https://github.com/helloaziz/cpns-recruitment-analytics-engine/actions/workflows/ci.yml/badge.svg)
![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![SQLite](https://img.shields.io/badge/SQLite-Data%20Warehouse-003B57?logo=sqlite&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/Excel-Decision%20Science%20Workbook-217346?logo=microsoftexcel&logoColor=white)

Sistem **ETL (*Extract, Transform, Load*)**, pelacakan historis berbasis *Change Data Capture*, serta mesin **Decision Science & Multi-Criteria Decision Analysis (MCDA)** menggunakan **Python**, **SQLite**, dan **OpenPyXL** untuk data seleksi CPNS 2026 (SSCASN BKN).

Proyek ini dirancang khusus untuk mengunduh katalog formasi publik secara aman tanpa menyentuh endpoint pasca-login (aman bagi akun maupun NIK pribadi), mencatat riwayat perubahan formasi lintas waktu di SQLite, serta menghasilkan workbook analitik interaktif siap pakai.

---

## Arsitektur Sistem

```mermaid
flowchart LR
    A[SSCASN Public API<br/>/portal/api/spf/uuid] -->|Gzip + ETag / HTTP 304<br/>Auto-Discovery + WAF Lock| B[(SQLite Data Warehouse<br/>data/pemantau.db)]
    C[Statistik Pelamar BKN<br/>scripts/ig_bkn_stats.py] -->|Time-Series Snapshots<br/>ig_bkn_history| B
    B -->|SQL + Custom UDF<br/>EDU_EXACT_MATCH| D[CLI Summary<br/>./cek_ringkasan.sh]
    B -->|Feature Engineering| E[Decision Science Engine<br/>scripts/advanced_analytics.py]
    E -->|MCDA, Pareto Frontier,<br/>Velocity P10-P90, Pasal 40| F[Interactive Excel Workbook<br/>Dashboard + Analisis Strategis]
```

---

## Fitur Utama & Metodologi *Decision Science*

### 1. Mesin Scraper Publik & Perlindungan Anti-Ban (`pemantau/`)
* **Auto-Discovery UUID Katalog Publik:** Mengunduh seluruh dataset formasi nasional (`28.683` paket formasi / `142.954` kuota) dari endpoint publik SSCASN dalam satu permintaan terkompresi (`gzip`), serta otomatis mendeteksi UUID terbaru apabila server membalas `HTTP 404`.
* **WAF & Rate-Limit Safeguard:** Dilengkapi *random jitter*, rotasi `User-Agent`, validasi cache HTTP (`ETag` / `If-Modified-Since` -> `HTTP 304`), jeda *cooldown* 30 menit, serta *circuit breaker* otomatis (`data/.waf_lock`) selama 3–4 jam apabila server membalas `HTTP 403/429`.
* **Zero-Credential Design:** Seluruh alur kerja hanya mengakses metadata publik tanpa menyimpan kredensial akun, sesi login, maupun data identitas pribadi.

### 2. Pemodelan Kuantitatif & *Decision Science* (`scripts/advanced_analytics.py`)
* **Estimasi Persaingan Riil (`Est. Rasio SKB Riil` & `Pangsa Kuota Instansi`):** Mengalokasikan jumlah pelamar *submit* instansi ke tingkat unit kerja berdasarkan pangsa kursi formasi ($Q_i / Q_{\text{instansi}}$), tingkat keterbukaan prodi pesaing, dan jalur formasi (*Umum* vs *Khusus*), lalu membaginya dengan kuota tiket SKB ($3 \times Q_i$).
* **Dynamic MCDA Composite Index (`Indeks ROI 0–100`):** Menghitung skor kelayakan komposit dengan bobot dinamis yang terhubung langsung via rumus Excel ke panel parameter di tab `Analisis Strategis`:
  $$\text{ROI} = 100 \times \left(w_1 C_{\text{gaji}} + w_2 C_{\text{tiket}} + w_3 C_{\text{prodi}} + w_4 C_{\text{filter}} + w_5 C_{\text{kepadatan}}\right)$$
* **Pareto Frontier Optimization & XY Scatter Chart:** Mengidentifikasi kandidat `PARETO OPTIMAL` (tidak terdominasi secara bersamaan pada gaji tengah tertinggi dan rasio persaingan riil terendah) serta memetakannya pada grafik sebar (*Scatter Plot*).
* **Time-Series *Applicant Velocity* & Pita Proyeksi (`P10 – P50 – P90`):** Menghitung laju pertambahan pelamar harian (`+Pelamar/Hr`), mendeteksi instansi *Sleeping Giant* (`% Submit < 20%`), dan memproyeksikan rentang rasio akhir penutupan pada skenario konservatif (`P10`), baseline linear (`P50`), dan lonjakan konversi *draft* (`P90`).
* **NLP / Regex *Text-Mining* Persyaratan (`Skor Filter Alami 0–100`):** Mengekstrak ambang IPK minimal, syarat bahasa asing (`TOEFL/IELTS/TOEIC`), akreditasi (`Unggul/A`), sertifikasi kompetensi/STR, batas usia, ikatan dinas, dan struktur tes SKB (CAT BKN vs Non-CAT).
* **Arbitrase Regional & Exact Unit Matching Pasal 40:** Membandingkan peluang **Pusat (Jakarta)** vs **Daerah** per jabatan serta mencocokkan kursi *Umum* dengan *Kebutuhan Khusus* (*Cum Laude*, Disabilitas, Putra/Putri Daerah) pada unit lokasi dan kualifikasi pendidikan yang persis sama.
* **Data Quality & Coverage Audit Scorecard:** Mengukur kelengkapan nominal gaji, presisi geokoding wilayah, cakupan rilis statistik BKN, dan kelengkapan metadata secara transparan di setiap laporan.

---

## Skema Database SQLite (`data/pemantau.db`)

| Tabel | Peran dalam Pipeline | Kolom Kunci |
| :--- | :--- | :--- |
| **`formasi`** | Master katalog posisi aktif & nonaktif | `formasi_id`, `instansi`, `nama_jabatan`, `lokasi`, `nama_pendidikan`, `jenis_formasi`, `jumlah`, `gaji_min`, `gaji_max`, `usia_max`, `active` |
| **`syarat`** | Dokumen & persyaratan kualifikasi per formasi | `formasi_id`, `syarat_json`, `jobdesc`, `butuh_str` |
| **`runs`** | Log audit setiap eksekusi ETL | `id`, `started_at`, `http_status`, `etag`, `total_records` |
| **`changes`** | *Change Data Capture* (`+baru`, `-dihapus`, perubahan kuota/gaji) | `run_id`, `formasi_id`, `change_type`, `field_name`, `old_value`, `new_value` |
| **`ig_bkn_history`** | Snapshot historis rilis statistik pelamar nasional BKN | `snapshot_date`, `updated_label`, `instansi`, `pelamar`, `submit` |

---

## Struktur Proyek

```text
.
├── .github/workflows/ci.yml       # GitHub Actions CI (bytecode check & unittest)
├── config.json                    # Konfigurasi endpoint publik API, interval, & jadwal CPNS
├── cek_ringkasan.sh               # Pintasan CLI untuk cek rekap kuota lokal (offline)
├── update_dan_export.sh         # Skrip utama: tarik data API BKN + ekspor ke Excel
├── requirements.txt               # Daftar dependensi Python
├── data/
│   └── pemantau.db                # Database SQLite berisi katalog formasi, syarat, & riwayat BKN
├── pemantau/                      # Mesin inti scraper, scheduler, & SQLite store
├── scripts/
│   ├── cek_ringkasan.py           # Kueri ringkasan cepat dari SQLite
│   ├── export_excel.py            # Generator workbook Excel multi-sheet & Dashboard
│   ├── ig_bkn_stats.py          # Modul statistik pelamar nasional resmi BKN
│   └── advanced_analytics.py      # Mesin MCDA, Pareto Frontier, Velocity P10-P90 & Data Quality
└── tests/
    └── test_advanced_analytics.py # Unit test suite modul analitik & Decision Science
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

# 5. Jalankan seluruh unit test
python3 -m unittest discover -s tests -v
```

### Contoh Output Kueri Instan Offline (`./cek_ringkasan.sh`)

```text
================================================================================
RINGKASAN FORMASI CPNS 2026 — FILTER PENDIDIKAN: S-1 Sistem Informasi
Sumber: SQLite Lokal (data/pemantau.db) | Waktu Eksekusi: 0,04 detik
================================================================================
Total Paket Formasi : 1.072 paket
Total Kuota Kursi   : 3.418 formasi
Rentang Gaji        : Rp 5.200.000 — Rp 18.450.000
================================================================================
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
