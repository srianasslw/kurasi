# KURASI (Smart Accuracy System)

**KURASI** adalah aplikasi web berbasis **Python** dan **Streamlit** yang dirancang untuk mengoptimalkan pengelolaan data **By Name By Address (BNBA)** indikator **Standar Pelayanan Minimal (SPM)** melalui proses penyaringan dan validasi otomatis. Sistem ini memilah data masuk, mendeteksi anomali serta NIK ganda, mengunci hasil rekap Excel dengan kata sandi, dan mencetak **Lembar Verifikasi Data SPM** dalam format Word (`.docx`) ukuran A4.

---

## ✨ Fitur Utama

* **Validasi & Scrubbing NIK Otomatis:** Membersihkan karakter non-digit pada kolom `NIK`, mendeteksi format *scientific notation* (`E+`), dan menyaring data berdasarkan kriteria **16 digit**, **tidak ganda**, serta **awalan `3277` (Kota Cimahi)**.
* **Klasifikasi 4 Kategori Data:**
1. **Lolos (3277 Kota Cimahi):** NIK 16 digit berawalan `3277` dan unik.
2. **Luar Wilayah (Domisili):** NIK 16 digit unik di luar kode wilayah `3277`.
3. **Anomali:** NIK kosong, kurang/lebih dari 16 digit, berkarakter ilegal, atau format `E+`.
4. **Ganda:** NIK 16 digit duplikat (baris kemunculan berikutnya).


* **Dashboard & Pratinjau Aman:** Menampilkan metrik capaian terhadap target sasaran serta pratinjau tabel dengan penyamaran sebagian digit NIK (`mask_nik`).
* **Ekspor Excel Terproteksi Password:** Menggabungkan 4 sheet (`1_LOLOS_CIMAHI`, `2_LUAR_WILAYAH`, `3_ANOMALI_REVISI`, `4_GANDA_DUPLIKAT`) ke dalam satu file `.xlsx` terenkripsi.
* **Generator Dokumen Word A4 (`Lembar Verifikasi Data SPM`):** Menyusun rekap per wilayah (ternormalisasi), total capaian Kota Cimahi, kop surat di *header*, pilihan tanggal pengesahan (kalender dengan *default* hari ini), serta blok tanda tangan Penanggung Jawab Program dan Kepala Bidang (dengan opsi gambar tanda tangan).

---

## 📁 Struktur Direktori Proyek

```text
kurasi/
├── app.py                      # Aplikasi utama Streamlit
├── .streamlit/
│   └── secrets.toml            # Konfigurasi kredensial login [users]
└── image/
    ├── kurasi-icon.png         # Favicon & ikon sidebar
    ├── kurasi.png              # Logo utama aplikasi
    ├── data.png                # Ilustrasi halaman login
    ├── kop_surat_dinkes.png    # Kop surat resmi untuk header dokumen Word A4
    └── ttd_kabid.png           # Gambar tanda tangan (opsional / fallback)

```

---

## 🚀 Langkah-Langkah Instalasi & Menjalankan

Ikuti panduan berikut untuk menyiapkan lingkungan kerja di perangkat Anda.

### 1. Instalasi Git

* Unduh Git di [git-scm.com](https://git-scm.com/downloads).
* Jalankan *installer* dan klik **Next** hingga selesai.
* Verifikasi dengan mengetik perintah berikut di Terminal/CMD:
```bash
git --version

```



### 2. Instalasi Python

* Unduh Python 3.12 atau versi terbaru di [python.org](https://www.python.org/downloads/).
* **PENTING:** Saat instalasi, centang kotak **"Add Python to PATH"**.
* Verifikasi dengan mengetik perintah berikut di Terminal/CMD:
```bash
py --version

```



### 3. Clone Repositori & Instalasi Dependensi

Buka Terminal atau PowerShell, arahkan ke folder kerja Anda, lalu lakukan *clone* repositori:

```bash
cd C:\xampp\htdocs
git clone https://github.com/srianasslw/kurasi.git
cd kurasi

```

Instal seluruh *library* yang dibutuhkan oleh `app.py`:

```bash
py -m pip install streamlit pandas openpyxl xlsxwriter msoffcrypto-tool python-docx Pillow

```

### 4. Konfigurasi Kredensial Login (`secrets.toml`)

Buat folder `.streamlit` di dalam direktori proyek `kurasi`, lalu buat file `secrets.toml` dengan format:

```toml
[users]
admin = "password_anda"

```

### 5. Menjalankan Aplikasi

Jalankan perintah berikut untuk membuka aplikasi di peramban (*browser*):

```bash
py -m streamlit run app.py

```

---

## 📋 Panduan Singkat Penggunaan

1. **Login:** Masuk menggunakan akun `username` dan `password` yang terdaftar di `st.secrets["users"]`.
2. **Siapkan File Excel:** Pastikan *header* kolom berada di **baris pertama** dan memiliki kolom **`NIK`** (disarankan format kolom `NIK` berupa *Text* agar tidak berubah menjadi notasi ilmiah `E+`). Anda juga dapat mengunduh template contoh langsung dari menu panduan di aplikasi.
3. **Atur Target & Unggah File:** Masukkan **Target Sasaran (Jiwa)** lalu unggah file BNBA berekstensi `.xlsx`.
4. **Unduh Hasil:**
* **Laporan Excel (.xlsx):** Klik **Proteksi Excel BNBA** untuk mengunci file gabungan 4 sheet lalu unduh.
* **Lembar Verifikasi Word (.docx):** Pilih jenis indikator SPM, periode triwulan, kolom wilayah, tempat, dan tanggal pengesahan, lengkapi data penandatangan, lalu hasilkan dokumen Word ukuran A4.