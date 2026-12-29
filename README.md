# Meeting Room Booking System

Halaman booking di Netlify, data dan email di Google Sheet.

| Fail | Kegunaan |
|---|---|
| `public/` | Halaman yang dipaparkan oleh Netlify |
| `public/config.js` | Link Google Apps Script |
| `apps-script/Code.gs` | Kod untuk ditampal ke dalam Google Apps Script |

## 1. Google Sheet

1. Buka [sheets.new](https://sheets.new), kemudian **Extensions > Apps Script**.
2. Padam isi `Code.gs` di situ dan tampal isi `apps-script/Code.gs`. Simpan.
3. Pilih fungsi **setup**, tekan **Run**, dan benarkan akses.
4. Dalam Sheet, isi email admin di tab **Admins** dan semak tab **Holidays**.
   Kongsi Sheet dengan admin sebagai **Editor**. Setiap admin hanya boleh mengubah tab subsidiary mereka.
5. **Deploy > New deployment > Web app**. Execute as: **Me**. Who has access: **Anyone**.
6. Salin link yang berakhir dengan `/exec`. Buka link itu: ia patut memaparkan "OK".

## 2. Sambungkan halaman

Tampal link itu dalam `public/config.js` dan commit.

## 3. Netlify

**Add new project > Import an existing project > GitHub**, pilih repo ini, dan tekan **Deploy**.
Tetapan sudah ada dalam `netlify.toml`. Setiap commit selepas ini dikemas kini secara automatik.

## Ubah kod Google kemudian

Tampal kod baru, simpan, jalankan **setup**, kemudian **Deploy > Manage deployments > Edit > New version > Deploy** supaya link kekal sama.
