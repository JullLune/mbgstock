# MBG Stock

Aplikasi web Flask untuk pencatatan stok barang secara kumulatif berdasarkan tanggal. Kode memakai MongoDB untuk data dan menyertakan dependensi untuk pengolahan laporan spreadsheet.

## Coba secara lokal

1. Siapkan lingkungan Python virtual.
2. Jalankan `python -m pip install -r requirements.txt`.
3. Konfigurasikan koneksi MongoDB lokal sesuai konfigurasi yang dibaca `app.py`. Simpan kredensial di environment, bukan di Git.
4. Jalankan `python -m flask --app app run` dan buka alamat lokal yang ditampilkan Flask.

Gunakan data contoh untuk pengujian. Instalasi lokal, akses database, dan deploy produksi belum diverifikasi dalam audit dokumentasi ini.
