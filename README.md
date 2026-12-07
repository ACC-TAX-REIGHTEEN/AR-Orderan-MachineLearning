# 🤖 AR Orderan — Machine Learning Pipeline

> **Sistem orkestrasi dan sinkronisasi data piutang (*Accounts Receivable*) ke Google Sheets Order Tracker secara real-time dengan resolusi nama pelanggan berbasis Machine Learning hybrid, normalisasi multi-cabang/depo, integrasi riwayat performa kredit (AVG), status faktur owing/giro, dan backup otomatis laporan lokal.**

## 📋 Daftar Isi

* [Gambaran Umum & Konteks Masalah](#-gambaran-umum--konteks-masalah)

* [Fitur Utama](#-fitur-utama)

* [Arsitektur & Alur Kerja Pipeline](#-arsitektur--alur-kerja-pipeline)

* [Struktur Direktori & File](#-struktur-direktori--file)

* [Teknologi & Pustaka Dependensi](#-teknologi--pustaka-dependensi)

* [Prasyarat Sistem & Berkas Wajib](#-prasyarat-sistem--berkas-wajib)

* [Panduan Instalasi & Persiapan](#-panduan-instalasi--persiapan)

* [Panduan Pengoperasian](#-panduan-pengoperasian)

  * [Fase 1: Persiapan Data Training (`LookupData.py`)](#fase-1-persiapan-data-training-lookupdatapy)

  * [Fase 2: Pelatihan Model ML Resolusi Pelanggan (`TrainingModel.py`)](#fase-2-pelatihan-model-ml-resolusi-pelanggan-trainingmodelpy)

  * [Fase 3: Menjalankan Automasi Utama (`Jalankan Automasi.py`)](#fase-3-menjalankan-automasi-utama-jalankan-automasipy)

* [Bedah Detail Teknis Tiap Modul](#-bedah-detail-teknis-tiap-modul)

  * [`Jalankan Automasi.py` — Master Orchestrator](#jalankan-automasipy--master-orchestrator)

  * [`0_DownloaderData.py` — Pengunduh Data Cloud Primer](#0_downloaderdatapy--pengunduh-data-cloud-primer)

  * [`0_HDownloaderData.py` — Pengunduh Cadangan / Failover](#0_hdownloaderdatapy--pengunduh-cadangan--failover)

  * [`1_CopyData.py` — Ekstraktor Data AR & ML Bridge](#1_copydatapy--ekstraktor-data-ar--ml-bridge)

  * [`2_AdjDateFormat.py` — Standardisasi Format Tanggal](#2_adjdateformatpy--standardisasi-format-tanggal)

  * [`3_InjectDataToSS.py` — Daemon & Sinkronisasi Google Sheets](#3_injectdatatosspy--daemon--sinkronisasi-google-sheets)

  * [`LookupData.py` — Harvester Data Order Historis](#lookupdatapy--harvester-data-order-historis)

  * [`TrainingModel.py` — Pelatihan Model Klasifikasi Hybrid](#trainingmodelpy--pelatihan-model-klasifikasi-hybrid)

* [Logika Resolusi Nama & Pencegahan False-Positive](#-logika-resolusi-nama--pencegahan-false-positive)

* [Format Output: Nilai Sel, Note, & Arsip Lokal](#-format-output-nilai-sel-note--arsip-lokal)

* [Referensi Parameter Konfigurasi (`config.conf`)](#-referensi-parameter-konfigurasi-configconf)

* [Setup Autentikasi Google Cloud Service Account](#-setup-autentikasi-google-cloud-service-account)

* [Penanganan Masalah Umum (Troubleshooting)](#-penanganan-masalah-umum-troubleshooting)

* [Lisensi & Narahubung](#-lisensi--narahubung)

## 🗂️ Gambaran Umum & Konteks Masalah

Dalam alur administrasi penjualan dan kontrol piutang (*Accounts Receivable*), sales order pada Google Sheets sering diisi dengan penulisan nama pelanggan yang disingkat, variasi kota, atau penamaan non-standar (contoh: `"Sumo Godong"`, `"Toko Rejeki Mgl IRC"`). Di sisi lain, sistem pembukuan resmi (seperti Accurate Desktop / `ARVIEWER.xlsm`) menggunakan nama entitas resmi lengkap (contoh: `"CV. SUMO SUKSES SENTOSA GODONG"`) atau kode pelanggan resmi per depo (`MGL-102`).

Ketidaksesuaian ini menimbulkan tantangan:

1. Pengecekan limit piutang berjalan lambat dan rentan salah hitung.

2. Risiko tertukarnya riwayat performa antar-pelanggan grup atau cabang.

3. Ketergantungan pada pemetaan manual yang rapuh terhadap perubahan nama.

**AR Orderan ML Pipeline** memecahkan masalah ini dengan menghubungkan:

* **Pelatihan Machine Learning Offline** berbasis data transaksi historis untuk mempelajari ragam variasi penamaan pelanggan.

* **Dynamic Stopwords Extraction & Token Validation** yang memfilter nama wilayah/kata generik frekuensi tinggi secara dinamis dari korpus data, mencegah terjadinya *false positive*.

* **Pipeline Data Terotomasi** yang mengunduh data pendukung (analisis kredit AVG, invoice owing), mengekstrak data transaksi AR terkini, menormalisasi kode cabang, menyuntikkan ringkasan + rincian faktur ke Google Sheets secara berkala (*real-time daemon*), serta mengarsipkan rincian piutang ke file Excel lokal per pelanggan.

## ✨ Fitur Utama

* **Orkestrasi Terpusat 5-Tahap**: Eksekusi end-to-end terkoordinasi via `Jalankan Automasi.py` dengan validasi integritas struktur folder dan file sebelum proses dimulai.

* **Dual-Engine Downloader & Failover**:

  * `0_DownloaderData.py` mengunduh data sheet utama (`OWING`, `ARAVG`, `FBACK`).

  * `0_HDownloaderData.py` bertindak sebagai failover: mengunduh sheet cadangan (`FBACKOW`, `FBACKARAVG`) jika URL utama kosong.

* **Performa Ekstraksi Berkecepatan Tinggi (Calamine Engine)**:

  * Pembacaan file Excel besar didukung oleh *Rust-based calamine engine* dengan fallback otomatis ke *openpyxl*.

* **Standardisasi Format Tanggal Indonesia**:

  * `2_AdjDateFormat.py` mengubah format tanggal mentah pada `Tgl Faktur` dan `Jatuh Tempo` menjadi format seragam `D MMM YYYY` (contoh: `15 Jan 2026`).

* **Resolusi Nama Pelanggan Multi-Layer**:

  1. *Branch Rules Mapping* (`kata_kunci_induk|kata_kunci_cabang`).

  2. *Exact Master Match* dari kamus hasil pelatihan ML.

  3. *RapidFuzz Token-Set & Weighted Ratio* (cutoff 65%) dengan validasi cakupan token.

  4. *Dynamic Stopwords Guard* untuk mengabaikan kata wilayah/generik yang frekuensinya tinggi di dataset.

* **Standardisasi Multi-Depo Otomatis**:

  * Membaca dan menormalisasi kode pelanggan lintas depo (`SL|YY|MKS|MGL|PW|PWT|PLU|SG|SMG|TGL|PA|KDI`) menjadi format seragam (misal: `MGL-102`).

* **Pengelompokan Pelanggan Grup (Group Keywords)**:

  * Mendukung konsolidasi piutang untuk grup bisnis/depo yang sama (misal: `Manis Group`) melalui parameter `[GROUP_KEYWORDS]`.

* **Integrasi Metrik Performa AVG & Owing**:

  * Menyematkan data plafon kredit, rata-rata umur piutang, rata-rata nominal faktur, histori bayar, hingga status *Tiering* pelanggan dari `Avg_temp.xlsx`.

  * Menandai nomor invoice berstatus khusus dengan tag `(OWING)`.

* **Ekspor Otomatis Backup Excel Lokal**:

  * Menghasilkan file Excel rincian piutang terformat untuk setiap pelanggan yang diproses ke folder lokal (`save_to_local`) lengkap dengan formula `=SUM(...)` dan tipografi rapi.

* **Deteksi Pelanggan Baru (NOO)**:

  * Mengenali entri *New Opening Outlet* / *NOO* dan membuat catatan awal piutang Rp 0 secara otomatis.

* **Batch Update Google Sheets Terkelompok**:

  * Mengirim payload perubahan per 300 baris untuk efisiensi transfer data dan kepatuhan kuota Google Sheets API.

* **Siklus Loop Standby (Daemon Mode)**:

  * Berjalan berulang tanpa henti dengan interval waktu yang dapat diatur via konfigurasi (`ar_time_interval`).

## 🔄 Arsitektur & Alur Kerja Pipeline

```
╔══════════════════════════════════════════════════════════════════════════════╗
║                          FASE OFFLINE: MODUL ML (/ML)                        ║
╚══════════════════════════════════════════════════════════════════════════════╝

 [File Arsip Historis Order]            [TheTrainningData.xlsx]
      (E:\ADM IRC AND ZN\2026)                      │
                  │                                 │
                  └────────► LookupData.py ◄────────┘
                                   │
                                   ▼
             TheTrainningData.xlsx (Terisi Kolom E, F, G, H)
                                   │
                                   ▼
                            TrainingModel.py
               - Bersihkan kode kotor (IRC, ZN, MC, TL, dst)
               - TF-IDF Vectorizer (char_wb, n-gram 2-4)
               - NearestNeighbors (Cosine Metric) + RapidFuzz
                                   │
                                   ▼
                        Hasil_Latihan_temp.xlsx


╔══════════════════════════════════════════════════════════════════════════════╗
║                    FASE ONLINE: PIPELINE UTAMA (/Dapur)                      ║
║                     Orkestrator: Jalankan Automasi.py                        ║
╚══════════════════════════════════════════════════════════════════════════════╝

 [1] 0_DownloaderData.py      --> Unduh OWING, ARAVG, FBACK (Google Sheets -> .xlsx)
 [2] 0_HDownloaderData.py     --> Cek failover: Unduh cadangan FBACKOW / FBACKARAVG
 [3] 1_CopyData.py            --> Ekstrak ARClean_temp.xlsx dari ARVIEWER.xlsm
                                  Salin Hasil_Latihan_temp.xlsx ke lingkungan kerja
 [4] 2_AdjDateFormat.py       --> Normalisasi kolom tanggal ke format baku Indonesia
 [5] 3_InjectDataToSS.py      --> DAEMON ENGINE (Looping berkala per interval):
       │
       ├─► Preload ke RAM (ARClean, Hasil_Latihan, Avg_temp, Owing_temp)
       ├─► Deteksi Dynamic Stopwords (Kata generik/kota dari korpus data)
       ├─► Pemindaian baris kosong pada Google Sheets order (IRC & ZN)
       ├─► Resolusi Entitas:
       │     ├─ Deteksi NOO (New Opening Outlet) -> Flag 0
       │     ├─ Branch Rules (kata_kunci_induk|kata_kunci_cabang)
       │     ├─ Exact Match ML Dict
       │     └─ RapidFuzz Token-Set/WRatio + Validasi Token Coverage
       ├─► Tarik Metrik AVG (Plafon, Umur, Histori Bayar, Tiering)
       ├─► Deteksi Tag Khusus: (OWING), (Tanggal JT / Giro), (CASE/FRAUD)
       ├─► Ekspor Backup Excel Lokal ke direktori save_to_local
       └─► Kirim Batch Update (300 cells/request) ke Google Sheets

```

## 📁 Struktur Direktori & File

```
📦 AR-Orderan-MachineLearning/
│
├── 📄 Jalankan Automasi.py          ← Master Orchestrator: Validasi kelengkapan & eksekusi 5 tahap
│
├── 📁 Dapur/                        ← Lingkungan operasional pipeline (Data Engine)
│   ├── 📄 __init__.py               ← Identitas package (me@ihfandica.com)
│   ├── 📄 0_DownloaderData.py       ← Modul unduh data sheet cloud primer
│   ├── 📄 0_HDownloaderData.py      ← Modul unduh cadangan (failover downloader)
│   ├── 📄 1_CopyData.py             ← Ekstraksi sheet AR dari ARVIEWER & salin file ML
│   ├── 📄 2_AdjDateFormat.py        ← Normalisasi format tanggal faktur & jatuh tempo
│   ├── 📄 3_InjectDataToSS.py       ← Mesin utama sinkronisasi AR ke Google Sheets (Daemon)
│   ├── 📄 config.conf               ← Berkas konfigurasi terpusat (URL, Path, Filter, Flag)
│   ├── 📄 credentials.json          ← Kredensial Google Service Account (Rahasia!)
│   ├── 📄 ARClean_temp.xlsx         ← [TEMP] Data AR hasil ekstraksi & pembersihan
│   ├── 📄 Hasil_Latihan_temp.xlsx   ← [TEMP] Salinan kamus resolusi model ML
│   ├── 📄 Avg_temp.xlsx             ← [TEMP] Data performa rata-rata debitur
│   └── 📄 Owing_temp.xlsx           ← [TEMP] Data daftar faktur berstatus owing
│
└── 📁 ML/                           ← Modul Machine Learning (Persiapan & Pelatihan Offline)
    ├── 📄 LookupData.py             ← Utilitas pemetaan nominal order historis ke customer detail
    ├── 📄 TrainingModel.py          ← Pelatihan model hybrid (TF-IDF, k-NN, RapidFuzz)
    ├── 📄 TheTrainningData.xlsx     ← [INPUT] Dataset historis orderan & label referensi
    └── 📄 Hasil_Latihan_temp.xlsx   ← [OUTPUT] Matriks rekomendasi hasil pelatihan

```

## 🛠️ Teknologi & Pustaka Dependensi

### Bahasa & Runtime

* **Python 3.8+** (Direkomendasikan Python 3.10 atau 3.11).

### Pustaka Pihak Ketiga

```
pip install pandas openpyxl python-calamine requests rapidfuzz scikit-learn gspread google-auth

```

| Pustaka | Modul Pengguna | Fungsi Utama | 
| ----- | ----- | ----- | 
| `pandas` | Semua modul | Transformasi DataFrame, filtering, sorting, dan pembersihan data tabular. | 
| `python-calamine` | `1_CopyData`, `2_AdjDateFormat`, `3_InjectDataToSS`, `TrainingModel` | Engine pembaca file Excel berbasis Rust berkecepatan tinggi dengan memory-footprint rendah. | 
| `openpyxl` | `1_CopyData`, `2_AdjDateFormat`, `3_InjectDataToSS`, `TrainingModel` | Engine pembacaan cadangan, penulisan workbook Excel, dan pembuatan laporan lokal berformat. | 
| `requests` | `0_DownloaderData`, `0_HDownloaderData` | HTTP client untuk mengunduh file ekspor XLSX langsung dari Google Sheets. | 
| `rapidfuzz` | `3_InjectDataToSS`, `TrainingModel` | Perhitungan kemiripan string (*Token Set Ratio*, *WRatio*) berbasis C++ teroptimasi. | 
| `scikit-learn` | `TrainingModel` | Ekstraksi fitur n-gram teks (`TfidfVectorizer`) dan klasifikasi tetangga terdekat (`NearestNeighbors`). | 
| `gspread` | `3_InjectDataToSS` | Klien resmi interaksi API Google Sheets (baca/tulis/batch update). | 
| `google-auth` | `3_InjectDataToSS` | Manajemen autentikasi berbasis Service Account OAuth2. | 

## 📦 Prasyarat Sistem & Berkas Wajib

Sebelum menjalankan pipeline, pastikan berkas-berkas berikut tersedia pada jalurnya masing-masing:

1. **`Dapur/credentials.json`**:

   * Berkas kunci Service Account Google Cloud dengan hak akses Editor ke seluruh Google Sheets order yang dituju.

2. **`Dapur/config.conf`**:

   * Berkas konfigurasi operasional yang berisi path lokal, URL Google Sheets, mapping cabang, dan flag tampilan.

3. **`ARVIEWER.xlsm`**:

   * File master AR terkini. Jalur file dikonfigurasi pada section `[DIR] arvi`.

4. **`ML/TheTrainningData.xlsx`**:

   * Dataset referensi pelatihan model resolusi nama pelanggan.

5. **Folder Arsip Laporan Historis**:

   * Folder penyimpanan file Excel transaksi masa lalu untuk rujukan `LookupData.py` (dikonfigurasi pada variabel `FOLDER_BASE`).

## 🚀 Panduan Pengoperasian

Operasional sistem terbagi menjadi dua ranah: **Pelatihan Model ML** (dilakukan secara berkala atau jika ada perubahan/penambahan nama pelanggan baru) dan **Automasi Harian Pipeline** (dieksekusi setiap hari kerja).

### Fase 1: Persiapan Data Training (`LookupData.py`)

> Jalankan fase ini jika terdapat penambahan data transaksi historis baru untuk melengkapi kolom referensi (E, F, G, H) di `TheTrainningData.xlsx`.

1. Buka berkas `ML/LookupData.py` dan sesuaikan jalur folder transaksi historis Anda:

   ```
   FOLDER_BASE = r"E:\ADM IRC AND ZN\2026"
   
   ```

2. Pastikan file `ML/TheTrainningData.xlsx` berada di folder `ML/` dengan kolom A–D terisi.

3. Buka terminal dan jalankan:

   ```
   cd ML
   python LookupData.py
   
   ```

4. Skrip akan mencocokkan nilai nominal pada kolom D terhadap seluruh file di folder referensi dan mengisikan kolom:

   * `Ekstrak_Sales (E)`

   * `Ekstrak_Customer_Detail (F)` *(Referensi nama resmi)*

   * `Ekstrak_SR (G)`

   * `Ekstrak_Tgl_Nota (H)`

### Fase 2: Pelatihan Model ML Resolusi Pelanggan (`TrainingModel.py`)

> Jalankan fase ini setelah `TheTrainningData.xlsx` siap atau saat terdapat entri nama pelanggan yang perlu diperbarui modelnya.

1. Jalankan proses pelatihan:

   ```
   cd ML
   python TrainingModel.py
   
   ```

2. Proses ini akan:

   * Membersihkan prefiks/sufiks kotor seperti `IRC`, `ZN`, `TT`, `TL`, `MC`, dsb.

   * Melatih representasi teks `TF-IDF` (n-gram karakter 2–4).

   * Membangun model indeks `NearestNeighbors` berbasis *cosine metric*.

   * Mengeksekusi pencocokan hybrid bertingkat (Local Match → Memori Historis → RapidFuzz → k-NN Cosine Similarity).

3. Berkas keluaran `ML/Hasil_Latihan_temp.xlsx` akan terbuat secara otomatis.

### Fase 3: Menjalankan Automasi Utama (`Jalankan Automasi.py`)

Cukup jalankan satu berkas orkestrator dari root repositori:

```
python "Jalankan Automasi.py"

```

**Mekanisme Eksekusi Otomatis:**

1. **Validasi Struktur**: Memeriksa kelengkapan 8 file wajib di folder `Dapur/` dan 4 file wajib di folder `ML/`.

2. **Tahap 1**: Menjalankan `0_DownloaderData.py` untuk mengunduh master data `Owing`, `Avg`, dan `FallbackCash` via Google Sheets export URL.

3. **Tahap 2**: Menjalankan `0_HDownloaderData.py` untuk mengunduh sheet cadangan jika URL utama kosong.

4. **Tahap 3**: Menjalankan `1_CopyData.py` untuk mengekstrak lembar AR dari `ARVIEWER.xlsm` dan memindahkan file model ML ke direktori kerja `Dapur/`.

5. **Tahap 4**: Menjalankan `2_AdjDateFormat.py` untuk menstandardisasi format penanggalan pada file temporer.

6. **Tahap 5**: Menjalankan `3_InjectDataToSS.py` yang akan langsung bekerja dalam **mode standby (looping terus menerus)** sesuai interval waktu pada `config.conf`.

> 💡 **Tips Operasional**: Untuk menghentikan siklus automasi pada Tahap 5, tekan kombinasi tombol **`Ctrl + C`** pada terminal.

## 🔍 Bedah Detail Teknis Tiap Modul

### `Jalankan Automasi.py` — Master Orchestrator

* Menggunakan `pathlib.Path` untuk resolusi direktori absolut independen terhadap lokasi eksekusi terminal.

* Mendefinisikan kamus `FILE_WAJIB` guna memverifikasi kelengkapan seluruh modul, konfigurasi, kredensial, dan model sebelum proses diizinkan berjalan.

* Menjalankan setiap subproses secara sekuensial dengan parameter `check=True` pada tahap persiapan (menghentikan eksekusi jika terjadi kegagalan) dan `check=False` pada tahap injeksi utama yang beroperasi secara siklik.

### `0_DownloaderData.py` — Pengunduh Data Cloud Primer

* Mengurai URL Google Sheets yang terdaftar pada seksi `[OWING]`, `[ARAVG]`, dan `[FBACK]` di `config.conf`.

* Mengekstrak *Spreadsheet ID* dari format URL Google Sheets standar dan menyusun tautan ekspor biner:
  

  $$
  \text{https://docs.google.com/spreadsheets/d/}\{base\_id\}/\text{export?format=xlsx}
  $$

* Menyimpan hasil unduhan langsung menjadi file kerja lokal: `Owing_temp.xlsx`, `Avg_temp.xlsx`, dan `FallbackCash_temp.xlsx`.

### `0_HDownloaderData.py` — Pengunduh Cadangan / Failover

* Melindungi pipeline dari kegagalan ketika URL utama pada `config.conf` sengaja dikosongkan.

* Mengevaluasi keberadaan URL utama:

  * Jika `[OWING] url` kosong, memeriksa `[FBACKOW] url` dan mengunduh data cadangan ke `Owing_temp.xlsx`.

  * Jika `[ARAVG] url` kosong, memeriksa `[FBACKARAVG] url` dan mengunduh data cadangan ke `Avg_temp.xlsx`.

* Dilengkapi header *User-Agent* peramban dan penanganan batas waktu (*timeout* 15 detik) untuk mencegah proses menggantung (*freeze*).

### `1_CopyData.py` — Ekstraktor Data AR & ML Bridge

* Membaca konfigurasi jalur file `ARVIEWER.xlsm` dan lembar sumbernya (`arvi_ar_sheet`).

* Menggunakan algoritma **`auto_detect_header_row`**:

  * Memindai setiap baris file mentah untuk mencocokkan kata kunci: `NAMA PELANGGAN`, `NAMA CUSTOMER`, `NO. FAKTUR`, `NO FAKTUR`, `TGL FAKTUR`, `SISA PIUTANG`.

  * Mengabaikan baris kop judul dinamis pada Excel Accurate.

* Membersihkan kolom kosong (`dropna(how="all", axis=1)`) dan menyimpannya sebagai `ARClean_temp.xlsx`.

* Mengambil berkas hasil latihan model ML dari jalur `ml_trainning` dan menyalinnya ke `Hasil_Latihan_temp.xlsx` di lingkungan kerja lokal `Dapur/`.

### `2_AdjDateFormat.py` — Standardisasi Format Tanggal

* Membaca `ARClean_temp.xlsx` secara cepat menggunakan engine `calamine` (dengan fallback `openpyxl`).

* Melakukan konversi format string tanggal pada kolom `Tgl Faktur` dan `Jatuh Tempo` menjadi format seragam bahasa Indonesia:
  

  $$
  \text{Hari} + \text{" "} + \text{Nama Bulan Singkat} + \text{" "} + \text{Tahun (YYYY)}
  $$

  
  *(Contoh: `15 Jan 2026`, `03 Mar 2026`).*

* Menulis ulang pembaruan ke `ARClean_temp.xlsx` untuk mempermudah pemrosesan penanggalan downstream.

### `3_InjectDataToSS.py` — Daemon & Sinkronisasi Google Sheets

Inti operasional sinkronisasi data yang mengintegrasikan seluruh komponen:

1. **Pustaka Data RAM Terpadu**:

   * Membaca konfigurasi `MAP.depo` untuk pola kode cabang (`SL|YY|MKS|MGL|...`).

   * Memuat `Hasil_Latihan_temp.xlsx` ke dalam `ml_dict` dan `ml_list`.

   * Memuat `ARClean_temp.xlsx` dan memfilter transaksi:

     * Wajib memiliki `Nama Penjual` yang mengandung kata `"SR"`.

     * Filter spesifik produk (`ar_key_filter`) pada kolom `Nama Kontak`, `Nama Penjual`, atau `Nama Pelanggan`.

     * Filter pencegahan fraud jika `ar_data_fraud = No`.

     * Mengurutkan faktur secara kronologis berdasarkan tanggal faktur dan nomor faktur.

     * Menyusun indeks memori `ar_memory` berdasarkan nama pelanggan, nama kontak, dan kode pelanggan terstandarisasi (`CODE_...`).

2. **Koneksi Google Sheets API (gspread)**:

   * Terhubung menggunakan Service Account dari `credentials.json`.

   * Mengambil seluruh data sheet order secara sekaligus (*single read*) per produk yang aktif (`irc`, `zn`, dst.).

3. **Logika Pemrosesan Baris Per Baris**:

   * Mendeteksi baris dengan kolom target yang masih kosong.

   * Mengevaluasi entri *New Opening Outlet* (NOO) berdasarkan `[GENERAL] gen_new_cust`.

   * Menyelesaikan nama resmi pelanggan (`resolve_target_name_fast`).

   * Menarik seluruh faktur aktif pelanggan (`get_ar_rows_fast`).

   * Membuat arsip laporan Excel lokal per pelanggan via `simpan_ar_ke_local_excel`.

   * Mencocokkan metrik kredit dari `Avg_temp.xlsx` berdasarkan kode pelanggan resmi.

   * Menyusun catatan sel (*cell note*) terstruktur dengan format blok bulanan dan penanda status khusus.

4. **Batch Updating**:

   * Mengelompokkan modifikasi sel dan catatan ke dalam batch maksimal 300 pembaruan per panggilan API untuk stabilitas jaringan.

5. **Mode Standby**:

   * Menghitung waktu tunggu berdasarkan `ar_time_interval` dan melakukan eksekusi berkala secara otomatis.

### `LookupData.py` — Harvester Data Order Historis

* Memindai direktori `FOLDER_BASE` secara rekursif untuk seluruh berkas `.xlsx` dan `.xls` non-temporary.

* Membedah nama file arsip dengan pola: `Sales, CustomerDetail, SRCode, TglNota.xlsx`.

* Membaca nilai nominal pada tabel arsip untuk membangun kamus memori nominal unik:
  

  $$
  \text{kamus\_nominal}[\text{Nominal}] = (\text{Sales}, \text{CustomerDetail}, \text{SRCode}, \text{TglNota})
  $$

* Mengisi kembali kolom E sampai H pada `TheTrainningData.xlsx` secara instan.

### `TrainingModel.py` — Pelatihan Model Klasifikasi Hybrid

* Menghapus derau kode barang (`KODE_BARANG_KOTOR` seperti `IRC`, `ZN`, `TT`, `BD`, `TL`, `MC`, `TC`, `FL`, `SL`, `HD`) dari nama pelanggan resmi.

* Memprioritaskan sumber referensi data: **F2** (Koreksi manual admin) $\rightarrow$ **F** (Hasil ekstraksi Lookup) $\rightarrow$ **F3** (Referensi alternatif).

* Membangun model machine learning berbasis Scikit-Learn:

  * `TfidfVectorizer(analyzer="char_wb", ngram_range=(2, 4))` untuk menangkap kemiripan sub-kata dan singkatan.

  * `NearestNeighbors(n_neighbors=1, metric="cosine")` untuk pencarian kedekatan vektor.

* Menyusun 4 tingkatan resolusi (*Local Match*, *Exact History Memory*, *RapidFuzz Match*, dan *ML Cosine Prediction*) dengan ambang batas yang ketat.

## 🧠 Logika Resolusi Nama & Pencegahan False-Positive

Sistem ini menerapkan serangkaian lapisan validasi untuk memastikan bahwa variasi nama di Google Sheets tidak tertukar dengan pelanggan lain:

```
[Nama Mentah dari Google Sheets]
       │
       ▼
1. Pengecekan Cache Resolusi (In-Memory)
       │  (Jika sudah pernah diselesaikan pada iterasi ini, ambil langsung)
       ▼
2. Evaluasi [BRANCH_RULES] di config.conf
       │  (Contoh: kata kunci "sumo" DAN "godong" -> "CV. SUMO SUKSES SENTOSA GODONG")
       ▼
3. Pencocokan Exact pada ml_dict (Hasil Pelatihan ML)
       │  (Jika string bersih cocok sempurna dengan data pelatihan)
       ▼
4. Fuzzy Matching RapidFuzz (Token Set Ratio & WRatio >= 65.0)
       │
       ▼
5. Dynamic Stopwords & Token Coverage Verification (validate_ml_match)
       │
       ├─► Ekstraksi Stopwords Dinamis:
       │     Menganalisis seluruh korpus nama di ARClean dan Data ML.
       │     Kata/wilayah yang muncul >= 1.5% dari total entri diklasifikasikan
       │     sebagai stopwords (misal: "toko", "motor", "jaya", "semarang").
       │
       └─► Verifikasi Coverage:
             Setiap kata inti (non-stopwords) dari input target WAJIB memiliki
             pasangan atau prefiks yang valid pada kandidat nama.
             Jika tidak lolos -> MATCH DITOLAK!
       │
       ▼
Fallback: Jika tidak ada yang lolos, gunakan string mentah asli.

```

## 📤 Format Output: Nilai Sel, Note, & Arsip Lokal

### 1. Nilai Sel Google Sheets (`userEnteredValue`)

Nilai sel diisi dengan total **Sisa Piutang** seluruh faktur aktif dalam format numerik IDR bersih tanpa desimal (misal: `1.234.567`). Jika pelanggan berstatus **NOO**, sel akan diisi dengan angka `0` (apabila `ar_data_calc = Ya`).

### 2. Format Catatan Sel (`note`)

Catatan sel disusun rapi dengan struktur blok multi-kolom yang mudah dibaca oleh admin dan tim sales:

```
MGL-102	TOKO MAJU JAYA MOTOR	IRC
Tanggal Order: 15/12/2026

========================================
RINGKASAN PERFORMA PIUTANG
========================================
Piutang					 :  1.234.567 
Tiering					 : TIER 1
Avg Umur Piutang		 : 32
Avg Nilai Faktur			 : 4.500.000
Avg Jumlah Faktur		 : 5
Total Faktur Aktif (Inv)	 :  3 

Plafon Kredibilitas		 :  25.000.000 
Rata-Rata Bayar			 :  5.200.000 
Rata-Rata History Bayar	 :  28 Hari

========================================
DAFTAR RINCIAN FAKTUR AKTIF
========================================
INV-2026-0891	12 Okt 2026	12 Nov 2026	5.000.000	500.000	Ttp Byr: 4.500.000	64	HR (OWING)

INV-2026-1102	02 Nop 2026	02 Des 2026	3.500.000	3.500.000	43	HR (15 Des 2026)
INV-2026-1145	20 Nop 2026	20 Des 2026	2.000.000	2.000.000	25	HR

```

**Karakteristik Tampilan Note:**

* **Baris Header**: Menampilkan `[Kode Pelanggan] [Tab] [Nama Resmi Rekomendasi ML] [Tab] [Produk]`.

* **Pemisah Antar-Bulan**: Rincian faktur secara otomatis dipisahkan dengan baris kosong apabila terjadi pergantian bulan/tahun terbit faktur.

* **Tag Khusus Faktur**:

  * `(OWING)`: Ditambahkan jika nomor faktur terdaftar pada file `Owing_temp.xlsx`.

  * `(DD MMM YYYY)`: Menampilkan tanggal jatuh tempo giro bilyet jika terdapat informasi pada kolom `Tanggal JT`.

  * `(CASE)` atau `(FRAUD)`: Ditambahkan jika nama penjual memuat indikasi akun pengawasan khusus.

### 3. Arsip Laporan Excel Lokal (`save_to_local`)

Untuk setiap pelanggan yang memiliki faktur aktif, sistem membuat file Excel resmi secara otomatis pada folder `save_to_local`:

* **Format Penamaan**: `[Nama Pelanggan Resmi], [Nama Kontak], [Nama Penjual] , [DD MMM YY].xlsx`

* **Tipografi & Styling**: Menggunakan font Arial 10pt dengan header bercetak tebal berwarna biru gelap (`#000266`).

* **Formula Otomatis**: Menyertakan baris total pada baris akhir dengan formula bawaan Excel `=SUM(F2:F...)` dan `=SUM(G2:G...)` dengan format angka `#,##0`.

## ⚙️ Referensi Parameter Konfigurasi (`config.conf`)

Berkas `config.conf` menggunakan format INI standar dengan penanganan komentar (`#` atau `;`):

### 1. `[GROUP_KEYWORDS]` & `[BRANCH_RULES]`

Digunakan untuk menangani pelanggan berstatus grup atau pencabangan khusus:

```
[GROUP_KEYWORDS]
manis = manis
depo = manis
kw_1 = mugi
nusa indah = nusa indah

[BRANCH_RULES]
sumo|godong = CV. SUMO SUKSES SENTOSA GODONG
sumo|purwodadi = CV. SUMO SUKSES SENTOSA

```

### 2. `[GENERAL]` & `[MAP]`

```
[GENERAL]
gen_new_cust = NOO, Noo

[MAP]
depo = SL|YY|MKS|MGL|PW|PWT|PLU|SG|SMG|TGL|PA|KDI

```

* `gen_new_cust`: Daftar kata kunci penanda outlet baru (dipisahkan tanda koma).

* `depo`: Pola regex prefiks kode cabang/depo untuk standardisasi format kode pelanggan.

### 3. `[OWING]`, `[ARAVG]`, `[FBACKOW]`, `[FBACKARAVG]`

```
[OWING]
url = https://docs.google.com/spreadsheets/d/.../edit

[ARAVG]
url = https://docs.google.com/spreadsheets/d/.../edit

[FBACKOW]
url = https://docs.google.com/spreadsheets/d/.../edit

[FBACKARAVG]
url = https://docs.google.com/spreadsheets/d/.../edit

```

* Menampung URL Google Sheets untuk unduhan master data owing dan rata-rata performa kredit. Jika seksi utama kosong, modul downloader otomatis mengalihkan unduhan ke URL cadangan (`FBACK...`).

### 4. `[OWCOLKEY]` & `[AVG]`

```
[OWCOLKEY]
ow_excel_sheet = SOLO
ow_excel_col = Nomor Invoice

[AVG]
avg_excel_sheet = IRCZN
avg_excel_key = NO. PELANGGAN
avg_excel_age = AVG UMUR PIUTANG
avg_excel_val = AVG NILAI FAKTUR
avg_excel_inv = JUMLAH INVOICE
avg_excel_plaf = PLAFON
avg_excel_pay = AVG BAYAR
avg_excel_his = AVG HISTORY BAYAR (HARI)
avg_excel_tier = TIERING

```

* Mendefinisikan nama sheet dan nama kolom target yang akan diekstrak dari `Owing_temp.xlsx` dan `Avg_temp.xlsx`.

### 5. `[DIR]`

```
[DIR]
arvi = E:\ADM IRC AND ZN\ARVIEWER.xlsm
arvi_ar_sheet = Source
arvi_name_out = Nama Pelanggan SS
ml_trainning = E:\ADM IRC AND ZN\AR Pusat Machine Learning\ML\Hasil_Latihan_temp.xlsx
save_to_local = E:\ADM IRC AND ZN\2026\DES\

```

* `arvi`: Jalur absolut file master `ARVIEWER.xlsm`.

* `arvi_ar_sheet`: Nama sheet tabel AR utama di ARVIEWER.

* `ml_trainning`: Jalur sumber file model hasil pelatihan ML.

* `save_to_local`: Direktori penyimpanan otomatis arsip file Excel per pelanggan.

### 6. `[AR]` — Konfigurasi Produk & Tampilan

Parameter per produk dikonfigurasi melalui sufiks (contoh: `_irc`, `_zn`):

| Parameter | Contoh Nilai | Keterangan | 
| ----- | ----- | ----- | 
| `ar_url_[suffix]` | `https://docs.google.com/...` | URL Google Sheets order target. | 
| `ar_sheet_[suffix]` | `Sheet1` / `Form Responses 1` | Nama sheet/tab pada Google Sheets. | 
| `ar_key_col_[suffix]` | `Nama Customer dan Kota` | Nama kolom pencarian pelanggan di Google Sheets. | 
| `ar_target_col_[suffix]` | `Nominal Nota Belum Lunas` | Nama kolom target yang akan diisi nilai piutang. | 
| `ar_key_filter_[suffix]` | `IRC` / `ZN` | Kata kunci filter produk pada kolom Kontak/Penjual. | 
| `ar_time_interval` | `5` | Durasi jeda antar-eksekusi sinkronisasi (dalam menit). | 
| `ar_data_fraud` | `No` / `Ya` | Menyaring atau menandai faktur berindikasi fraud. | 
| `ar_data_codecus` | `Ya` / `No` | Menampilkan kode pelanggan resmi pada header note. | 
| `ar_data_namecus` | `Ya` / `No` | Menampilkan nama resmi hasil ML pada header note. | 
| `ar_data_calc` | `Ya` / `No` | Mengisi sel target dengan total nominal sisa piutang. | 
| `ar_data_avg_plaf` | `Ya` / `No` | Menampilkan nilai Plafon Kredit dari data AVG. | 
| `ar_data_avg_pay` | `Ya` / `No` | Menampilkan Rata-Rata Bayar dari data AVG. | 
| `ar_data_avg_his` | `Ya` / `No` | Menampilkan Histori Lama Pembayaran (Hari). | 
| `ar_data_owing` | `Ya` / `No` | Memeriksa dan menandai status invoice owing. | 
| `ar_data_giro` | `Ya` / `No` | Mengurai dan menampilkan tanggal jatuh tempo bilyet giro. | 

## 🔑 Setup Autentikasi Google Cloud Service Account

1. Buka [Google Cloud Console](https://console.cloud.google.com/) dan buat project baru (atau gunakan project yang ada).

2. Aktifkan API berikut pada menu **APIs & Services > Library**:

   * **Google Sheets API**

   * **Google Drive API**

3. Masuk ke menu **IAM & Admin > Service Accounts**, lalu klik **Create Service Account**.

4. Berikan nama (misalnya: `ar-sheets-sync-bot`), lalu selesaikan pembuatan akun.

5. Pada daftar Service Account, klik titik tiga di samping akun yang baru dibuat > **Manage Keys** > **Add Key** > **Create new key** > pilih format **JSON**.

6. Simpan file yang terunduh ke direktori `Dapur/` dengan nama tepat: **`credentials.json`**.

7. Buka file JSON tersebut, salin alamat email pada baris `"client_email"` (misal: `ar-sheets-sync-bot@nama-project.iam.gserviceaccount.com`).

8. Buka seluruh Google Sheets target yang tercantum pada `config.conf`, klik tombol **Bagikan (Share)**, dan tambahkan email Service Account tersebut sebagai **Editor**.

## 🛠️ Penanganan Masalah Umum (Troubleshooting)

### 1. `File 'config.conf' tidak ditemukan!` atau `File 'credentials.json' TIDAK ditemukan`

* **Penyebab**: Menjalankan skrip dari subfolder tanpa path absolut atau file kredensial belum ditaruh di folder `Dapur/`.

* **Solusi**: Selalu jalankan pipeline melalui `Jalankan Automasi.py` di folder root, dan pastikan file kredensial berada di `Dapur/credentials.json`.

### 2. `File ARVIEWER tidak ditemukan pada path: ...`

* **Penyebab**: Konfigurasi `arvi` pada section `[DIR]` mengarah ke drive atau jalur folder yang salah/terputus.

* **Solusi**: Periksa kembali penamaan path absolut pada `config.conf`. Jika menggunakan penyimpanan eksternal, pastikan huruf drive (*drive letter* seperti `E:\`) tidak berubah.

### 3. `Kolom target '...' tidak ditemukan di baris manapun pada file '...'`

* **Penyebab**: Format nama header kolom pada file Excel `ARClean_temp.xlsx`, `Avg_temp.xlsx`, atau `Owing_temp.xlsx` tidak sesuai dengan konfigurasi.

* **Solusi**: Periksa apakah nama kolom pada lembar sumber berubah. Sesuaikan parameter pada seksi `[AVG]` (`avg_excel_key`, `avg_excel_plaf`, dll.) atau `[OWCOLKEY]` di `config.conf`.

### 4. Permintaan Terhenti dengan Pesan `Koneksi terlalu lama (Timeout)`

* **Penyebab**: Jaringan internet lambat atau Google Sheets memblokir unduhan langsung.

* **Solusi**: Periksa koneksi internet Anda. Modul `0_HDownloaderData.py` telah dilengkapi batas waktu 15 detik dan tautan failover untuk mengatasi kendala ini.

### 5. Nama Pelanggan Tidak Dikenali / Tidak Ada Faktur yang Masuk

* **Penyebab**: Nama yang diinput di Google Sheets terlalu menyimpang dan model ML belum pernah mempelajarinya.

* **Solusi**: Buka `ML/TheTrainningData.xlsx`, tambahkan baris baru dengan nama pelanggan tersebut pada kolom `Nama Customer dan Kota`, isi nama resminya pada kolom `Ekstrak_Customer_Detail (F2)`, lalu jalankan ulang `python TrainingModel.py`.

### 6. Nilai Piutang Tidak Bertambah Padahal Faktur Belum Lunas

* **Penyebab**: Faktur tidak memenuhi kriteria filter hardcoded: kolom `Nama Penjual` wajib memuat kata `"SR"`, atau nama kontak tidak memuat filter produk (`IRC`/`ZN`).

* **Solusi**: Periksa pembukuan di Accurate/ARVIEWER untuk memastikan bahwa faktur tersebut memang terdaftar di bawah salesman rayon/SR terkait.

## 📜 Lisensi

Proyek ini dikembangkan untuk keperluan internal perusahaan. Silakan sesuaikan dengan kebutuhan organisasi Anda.

---

*Dikembangkan oleh [ACC-TAX-REIGHTEEN](https://github.com/ACC-TAX-REIGHTEEN)*
