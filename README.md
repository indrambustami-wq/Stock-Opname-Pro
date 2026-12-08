# Stock-Opname-Pro

Aplikasi berbasis web menggunakan **Python** dan **Streamlit** untuk analisis *stock-opname*, konsolidasi data scan multi-file, pencocokan Master Data SKU (`.zip`), koreksi cepat hasil kroscek secara *real-time*, perhitungan pemotongan (*deduction*), manajemen akses pengguna, serta pembuatan laporan otomatis dalam format Excel, Word, dan Email.

## Fitur Utama
* **Analisis & Kategorisasi Otomatis:** Mengelompokkan data stok ke dalam kategori `KLOP`, `UNIFORM` (khusus Gaudi), `SHOPBAG`, `TERTUKAR` (otomatis mendeteksi pasangan selisih & kemiripan nomor barcode), `MINUS`, dan `PLUS`.
* **Integrasi Master Data SKU (`.zip`):**
  * Mendukung unggah file arsip `.zip` berisi master stok (`.txt`, `.csv`, `.xlsx`, `.xls`) dengan pembersihan karakter otomatis pada barcode.
  * Menambahkan kolom **`SKU`** di sebelah `Artikel` pada laporan Excel Analisa SO (disembunyikan secara bawaan agar tampilan ringkas dan dapat di-*unhide* kapan saja).
  * Membuat sheet **`REPORT`** otomatis pada hasil Konsolidasi Excel berisi rekap per `Artikel` dan `Detail` per `Barcode` lengkap dengan konversi **Category Name**, **Description**, **Price (`HJ`)**, dan **Total Price**.
* **Koreksi Cepat Data di Web:** Mengedit angka `Qty Fisik` secara langsung di antarmuka web saat kroscek lapangan (dilengkapi baris `TOTAL` dinamis), dengan perhitungan ulang otomatis ke seluruh rekap, KPI, *deduction*, serta file laporan.
* **Konsolidasi Excel Multi-File & Multi-Sheet:** Menggabungkan berbagai format file scan (`1 kolom`, `2 kolom`, maupun pasangan multi-kolom seperti `WALL 1 | QTY`) menjadi ringkasan `PIVOT`, `REKAP SHEET`, dan `REPORT`, serta dapat langsung disisipkan sebagai sheet **`SCAN`** (lengkap dengan tabel pivot ringkasan per file dan per rak/sheet) pada laporan analisa.
* **Perhitungan Pemotongan (Deduction):** Menghitung denda persentase dan kompensasi secara otomatis untuk laporan **SO IC (Sementara & Final)**, serta mode khusus tanpa *deduction* untuk **SO Mandiri (Toko)**.
* **Ekspor Laporan 3 Format:**
  * **Microsoft Excel (`.xlsx`):** Dilengkapi rumus aktif, format Rupiah/warna otomatis, *grouping* baris `KLOP`, kolom `SKU` tersembunyi, dan sheet `SCAN`.
  * **Berita Acara Word (`.docx`):** Dokumen formal lengkap dengan kop surat, tabel rekap, perhitungan *deduction*, dan kolom tanda tangan.
  * **Format Email HTML:** Siap salin (*one-click copy*) dengan tabel dan warna yang tetap rapi saat ditempel ke Gmail atau Outlook.
* **Manajemen Akun & Riwayat Aktivitas:** Sistem autentikasi dengan enkripsi PBKDF2-SHA256, persetujuan pendaftaran user oleh admin, sesi login otomatis, dan pencatatan riwayat aktivitas WIB terintegrasi dengan database **Supabase**.

## Persiapan & Instalasi Lokal

1. **Clone repository ini:**
   ```bash
   git clone https://github.com
   cd Stock-Opname-Pro
   ```

2. **Install library yang dibutuhkan:**
   ```bash
   pip install -r requirements.txt
   ```

3. **Konfigurasi Secrets (Database Supabase & Password Awal Admin):**
   Buat folder `.streamlit` di dalam direktori proyek, lalu buat file `.streamlit/secrets.toml` dengan isi berikut:
   ```toml
   SUPABASE_URL = "https://supabase.co"
   SUPABASE_KEY = "isi-dengan-secret-atau-service-role-key"
   ADMIN_INITIAL_PASSWORD = "password-awal-admin-minimal-6-karakter"
   ```
   *(Catatan: Jika `secrets.toml` tidak diatur saat dijalankan lokal, aplikasi menggunakan penyimpanan cadangan `auth_users.json` dan `auth_history.json` apabila sudah tersedia).*

4. **Jalankan aplikasi:**
   ```bash
   streamlit run app18new_mobile.py
   ```

## Struktur Repository
```text
Stock-Opname-Pro/
├── .devcontainer/          # Konfigurasi environment container
├── .gitignore              # Daftar file sensitif, lokal, & cache yang diabaikan Git
├── app18new_mobile.py      # Kode utama aplikasi Streamlit
├── requirements.txt        # Daftar dependensi library Python
└── README.md               # Dokumentasi proyek
```
