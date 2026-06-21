# Deposit Import System

Aplikasi web untuk mengimpor data deposit dari CSV ke Google Sheets, dengan deteksi duplikat dan laporan gap ticket.

## Persiapan

1. Buat project di [Google Cloud Console](https://console.cloud.google.com/).
2. Aktifkan **Google Sheets API** dan **Drive API**.
3. Buat **OAuth 2.0 Client ID** (tipe **Desktop app** atau **Web application**).
4. Tambahkan **Authorized JavaScript origins** dengan URL tempat aplikasi dijalankan (misal `https://username.github.io/repo` untuk GitHub Pages atau `http://localhost:5500` untuk development).
5. Copy `config.example.js` menjadi `config.js` dan isi CLIENT_ID dan API_KEY Anda.

## Cara Menjalankan

- Untuk development: jalankan dengan Live Server di VS Code atau `python -m http.server`.
- Untuk production: deploy ke GitHub Pages (lihat petunjuk di bawah).

## Fitur

- Login dengan Google.
- Pilih spreadsheet dan sheet master.
- Upload CSV deposit.
- Analisis perbedaan (gap ticket) dan append data baru ke master.

## Catatan

- Data di-append ke kolom F (username), G (ticketid), H (amount).
- Ticket ID acak, sistem membaca semua CSV untuk menentukan gap.
- Baris kosong di kolom F/G akan digunakan untuk append (skip background non-putih).
