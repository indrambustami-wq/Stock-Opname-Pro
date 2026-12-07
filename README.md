# Stock-Opname-Pro

Aplikasi berbasis web menggunakan **Python** dan **Streamlit** untuk analisis *stock-opname*, rekapitulasi selisih stok, perhitungan pemotongan (*deduction*), manajemen akses pengguna, serta pembuatan laporan otomatis dalam format Excel dan Word.

## Fitur Utama
* **Analisis & Rekap Stok:** Membandingkan data stok sistem dengan hasil hitung fisik secara cepat dan akurat.
* **Perhitungan Pemotongan (Deduction):** Menghitung selisih dan nominal pemotongan sesuai aturan yang berlaku.
* **Manajemen Akun & Hak Akses:** Sistem login, pendaftaran akun baru dengan persetujuan admin, dan penyimpanan data akun berbasis database cloud (**Supabase**) maupun cadangan lokal.
* **Ekspor Laporan Otomatis:** Menghasilkan dokumen laporan siap pakai dalam format **Excel (`.xlsx`)** dan **Word (`.docx`)**.
* **Tampilan Responsif:** Antarmuka dioptimalkan untuk penggunaan pada perangkat *desktop* maupun *mobile*.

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

3. **Konfigurasi Secrets (Untuk Database Supabase):**
   Buat folder `.streamlit` lalu buat file `.streamlit/secrets.toml` dan isi kredensial berikut:
   ```toml
   SUPABASE_URL = "https://xxxx.supabase.co"
   SUPABASE_KEY = "isi-dengan-service-role-atau-secret-key"
   ADMIN_INITIAL_PASSWORD = "password-awal-admin"
   ```
   *(Catatan: Jika `secrets.toml` tidak diatur saat dijalankan secara lokal, aplikasi akan otomatis menggunakan penyimpanan lokal `auth_users.json` dan `auth_history.json`).*

4. **Jalankan aplikasi:**
   ```bash
   streamlit run app18new_mobile.py
   ```

## Struktur Repository
```text
Stock-Opname-Pro/
├── .devcontainer/          # Konfigurasi environment container
├── .gitignore              # Daftar file sensitif & cache yang diabaikan Git
├── app18new_mobile.py      # File utama aplikasi Streamlit (aktif)
├── app19new_mobile.py      # Versi pengembangan lanjutan aplikasi
├── requirements.txt        # Daftar dependensi library Python
└── README.md               # Dokumentasi proyek
```

