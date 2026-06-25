# 🍊 Scraping Toko Oren

Tool scraper otomatis untuk mengambil data produk dari Shopee Indonesia. Tool ini dapat mencari produk berdasarkan kata kunci (keyword) atau langsung menggunakan URL pencarian yang memiliki filter kompleks.

Proses scraping dibagi menjadi dua tahap yang berjalan secara otomatis:
1. **Scrape Link**: Mengambil semua link produk dari halaman pencarian (maksimal 60 produk per halaman) dan membuang bagian "Toko Berkaitan" agar data bersih.
2. **Scrape Detail**: Membuka setiap link produk untuk mengambil detail lengkap seperti nama, kategori, deskripsi, harga terupdate (termasuk rentang harga varian), stok, berat, dimensi paket, jasa pengiriman, SKU, kondisi, dan foto produk.

---

## 🛠️ Persiapan Sistem (Untuk Pemula / Orang Awam)

Ikuti langkah-langkah di bawah ini untuk menyiapkan komputer Anda agar bisa menjalankan script ini.

### 1. Install Python & Google Chrome
* Pastikan komputer Mac/Windows Anda sudah terinstall **Python** (versi `3.13` atau lebih baru direkomendasikan).
* Pastikan browser **Google Chrome** resmi sudah terinstall di komputer Anda. Script ini menggunakan browser Chrome asli Anda agar proses bypass bot dan login berjalan lancar.

### 2. Install `uv` (Python Package Manager Cepat)
`uv` adalah alternatif pip yang sangat cepat untuk mengelola library Python. Buka aplikasi **Terminal** (di Mac) atau **Command Prompt** (di Windows), lalu jalankan perintah berikut:

* **Di Mac / Linux:**
  ```bash
  curl -LsSf https://astral.sh/uv/install.sh | sh
  ```
  *(Atau jika menggunakan Homebrew: `brew install uv`)*

* **Di Windows (PowerShell):**
  ```powershell
  powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
  ```

Setelah instalasi selesai, restart Terminal / Command Prompt Anda.

### 3. Masuk ke Folder Project & Install Dependency
Buka terminal dan navigasikan ke folder tempat Anda menyimpan script ini, contoh:
```bash
cd /Users/kemalzulfiqar/Documents/scraping
```

Jalankan perintah berikut untuk membuat virtual environment dan mengunduh semua library yang diperlukan (seperti `patchright`, `rich`, `openpyxl`):
```bash
uv sync
```

### 4. Install Browser Driver Chrome
Jalankan perintah berikut untuk mengunduh driver browser Chrome yang kompatibel dengan patchright:
```bash
uv run patchright install chrome
```

---

## 🚀 Cara Menjalankan Scraper

Ada 2 cara utama untuk menggunakan scraper ini sesuai dengan kebutuhan Anda:

### Cara 1: Scrape Lengkap (Link + Detail Otomatis) — *Sangat Direkomendasikan!* 🌟
Cukup jalankan script `scrape_links.py`. Script ini akan mencari produk/link, lalu **otomatis melanjutkan** scrape detail produk secara berurutan.

* **Opsi A: Menggunakan Kata Kunci (Keyword)**
  Mencari produk berdasarkan keyword dan membatasi jumlah halaman pencarian (misal: 2 halaman = maks 120 produk).
  ```bash
  uv run python scrape_links.py -s "iphone 17" --pages 2
  ```

* **Opsi B: Menggunakan URL Langsung dengan Filter (Sangat Fleksibel!)**
  Buka shopee.co.id di browser Anda, atur filter pencarian sesuka hati Anda (lokasi, tipe toko, metode pembayaran, dll.), lalu copy URL dari address bar dan gunakan sebagai input:
  ```bash
  uv run python scrape_links.py "https://shopee.co.id/search?fe_filter_options=%5B%7B%22group_name%22%3A%22LOCATIONS%22%2C%22values%22%3A%5B%22Jabodetabek%22%5D%7D%5D&keyword=mac%20mini%20m4" --pages 3
  ```

---

### Cara 2: Scrape Detail Saja (Dari List URL yang Ada)
Jika Anda sudah memiliki file daftar link produk di folder `input/` (baik hasil dari scrape sebelumnya atau file CSV/Excel buatan sendiri):

* **Proses semua file di folder `input/` secara otomatis:**
  ```bash
  uv run python scrape_details.py
  ```
* **Proses satu file spesifik:**
  ```bash
  uv run python scrape_details.py nama_file.csv
  ```
  *(Mendukung format `.csv` dan `.xlsx` / Excel).*

#### 📝 Format File Input Mandiri
Jika Anda membuat file daftar link sendiri (baik di Excel maupun Notepad), pastikan file tersebut memenuhi kriteria berikut:
1. **Header Kolom**: Baris pertama harus berupa nama kolom.
2. **Kolom Link**: Salah satu kolom harus bernama **`url`**, **`link`**, atau **`contents href`** (tidak sensitif huruf besar/kecil) yang berisi tautan produk Shopee. Kolom inilah yang akan dibaca oleh script untuk mengunjungi halaman detail produk.
3. Kolom lain bersifat opsional (seperti kolom nama/harga jika ingin dijadikan fallback cadangan).

*Contoh format CSV minimal:*
```csv
url,nama
https://shopee.co.id/Nama-Produk-i.12345.67890,Gantungan Lucu
https://shopee.co.id/Nama-Produk-i.11111.22222,Obeng Set
```

---

## 🔑 Alur Proses Login (Penting)

Shopee mewajibkan user untuk login agar bisa mencari produk dan melihat detail produk dengan stabil. 

1. Saat Anda pertama kali menjalankan script, browser Google Chrome akan otomatis terbuka di layar Anda.
2. Script akan mendeteksi apakah browser tersebut sudah login ke akun Shopee Anda.
3. **Jika belum login**: Script akan menjeda proses selama **120 detik** (2 menit). Silakan lakukan login secara manual pada jendela browser tersebut (bisa menggunakan nomor HP, scan QR Code, atau OTP).
4. Setelah Anda berhasil masuk, script akan mendeteksi login tersebut secara otomatis dan langsung melanjutkan proses scraping.
5. Session login Anda akan disimpan dengan aman di folder lokal `.shopee_profile/`. Untuk scraping selanjutnya, **Anda tidak perlu login kembali** selama session tersebut belum kedaluwarsa.

---

## 📁 Struktur Folder & File

* **`input/`**: Tempat menyimpan file daftar link produk (format `.csv` atau `.xlsx`). Kolom link akan dideteksi secara otomatis.
* **`output/`**: Tempat menyimpan file detail produk hasil scrape. Format file output akan mengikuti format file input (misal input `.csv` menghasilkan output `.csv`, input `.xlsx` menghasilkan output `.xlsx`).
* **`.shopee_profile/`**: Folder profile browser lokal untuk menyimpan data login (cookies & cache). **Jangan menghapus folder ini agar session login tetap terjaga.**

---

## 📊 Format Data Output

File hasil scrape di folder `output/` memiliki kolom-kolom berikut yang siap diunggah ke e-commerce lain atau digunakan untuk analisis data:

| Nama Kolom | Deskripsi |
| :--- | :--- |
| **Nama Produk** | Nama lengkap produk |
| **Kategori** | Jalur kategori lengkap (contoh: *Komputer & Aksesoris > Mini PC*) |
| **Deskripsi** | Penjelasan detail produk (maksimal 8000 karakter) |
| **Harga** | Harga terupdate (jika ada variasi, akan menampilkan rentang harga: *RpX - RpY*) |
| **Stok** | Jumlah stok yang tersedia atau status ketersediaan |
| **Berat** | Berat produk/paket (jika dicantumkan oleh penjual) |
| **Jasa Pengiriman** | Daftar kurir pengiriman yang didukung beserta kota asal pengiriman |
| **URL Foto** | Kumpulan link foto produk resolusi tinggi (dipisahkan oleh tanda `\|`) |
| **SKU** | ID unik produk dari Shopee |
| **Kondisi** | Kondisi produk (*Baru* atau *Bekas*) |
| **Dimensi** | Ukuran dimensi paket (*Panjang x Lebar x Tinggi*) |
| **URL Asli** | Link URL produk asal Shopee |

---

## 💡 Fitur Pintar & Tips Sukses

* **Auto-Trim "Toko Berkaitan"**: Shopee menampilkan 3 produk promosi berbayar dari toko berkaitan di bagian atas hasil pencarian. Script ini secara otomatis mendeteksi dan menghapus produk tersebut agar list data Anda murni hasil pencarian keyword.
* **Fitur Resume Otomatis**: Jika koneksi internet Anda terputus atau scraping terhenti di tengah jalan, cukup jalankan perintah yang sama lagi. Script akan membaca data yang sudah tersimpan di file output dan **otomatis melewati link yang sudah sukses**, sehingga menghemat waktu dan kuota.
* **Human-like Delay**: Script ini dilengkapi dengan jeda waktu dinamis (scroll per viewport dan wait delay) untuk meniru perilaku manusia, sehingga mengurangi risiko akun Anda terkena blokir atau pembatasan dari Shopee.
