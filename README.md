# Lesehan Asri POS

Aplikasi admin internal (kasir & laporan bon) untuk Lesehan Asri, dibangun dengan
Google Apps Script sebagai Web App di atas Google Sheets sebagai database.

## Fitur

- Input pesanan (multi-menu per transaksi) dengan nomor pesanan otomatis (`LSA-000001`, dst.)
- Pembayaran Cash atau Bon (piutang customer)
- Dashboard harian: total Cash, Bon, Omzet, dan jumlah transaksi
- Manajemen piutang: daftar customer bon, riwayat transaksi, tandai lunas
- Laporan piutang per customer

## Struktur Repo

```
src/
├── Code.gs          # Backend (Apps Script) — logic & akses Spreadsheet
├── Index.html       # Frontend (UI admin internal)
└── appsscript.json  # Manifest project Apps Script
```

## Setup

1. Buat Google Sheet baru untuk database transaksi, catat Spreadsheet ID-nya
   (bagian di URL antara `/d/` dan `/edit`).
2. Buat project Apps Script baru (via [script.google.com](https://script.google.com)
   atau `clasp create`), lalu salin isi `src/Code.gs`, `src/Index.html`, dan
   `src/appsscript.json` ke project tersebut.
3. Di Apps Script editor, buka **Project Settings** (ikon gerigi) → **Script Properties**,
   lalu tambahkan:

   | Property         | Value                              |
   |------------------|-------------------------------------|
   | `SPREADSHEET_ID` | ID Spreadsheet dari langkah 1       |
   | `ADMIN_USERNAME` | Username login admin pilihan Anda   |
   | `ADMIN_PASSWORD` | Password login admin pilihan Anda   |

   Kredensial sengaja tidak disimpan di kode — hanya di Script Properties — supaya
   tidak ikut ter-commit ke repository ini.
4. Deploy sebagai **Web App** (Deploy → New deployment → Web app), execute as
   "Me", access "Anyone" (atau sesuai kebutuhan).

## Development dengan clasp (opsional)

Jika menggunakan [clasp](https://github.com/google/clasp) untuk sinkronisasi lokal:

```bash
npm install -g @google/clasp
clasp login
clasp clone <SCRIPT_ID>   # atau clasp create untuk project baru
```

`.clasp.json` (berisi Script ID milik masing-masing environment) sudah di-ignore
lewat `.gitignore` dan tidak perlu di-commit.
