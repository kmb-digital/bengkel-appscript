# Daftar Bengkel: From Sheet to Web App

Borang pendaftaran bengkel Google Apps Script + AI (Rabu, 30 Disember 2026, 9.00 pagi – 1.00 petang).
Had 15 tempat. Orang ke-16 dan seterusnya masuk senarai menunggu secara automatik.

Developed by **Digitalization in Teaching & Learning Unit**, Kolej MARA Banting.

## Kandungan

| Fail | Kegunaan |
|---|---|
| `index.html` | Borang pendaftaran (GitHub Pages) |
| `Code.gs` | Backend Apps Script + Google Sheet |
| `manifest.json`, `sw.js`, `icons/` | Pasang di skrin utama |
| `og-image.png` | Thumbnail bila link dikongsi di WhatsApp |

## Panduan pemasangan

1. **Buat Google Sheet baharu** di akaun `admin@kmb-digital-unit.net`, namakan "Pendaftaran Bengkel Apps Script".
2. Dalam Sheet itu: **Extensions › Apps Script**. Padam kod asal, tampal semua isi `Code.gs`, kemudian **Save**.
3. Di bahagian atas `Code.gs`, semak tetapan:
   - `CAPACITY = 15`
   - `REG_DEADLINE`: tarikh tutup pendaftaran (kosongkan `''` jika tiada had tarikh)
   - `WORKSHOP.venue`: tukar `[VENUE]` kepada tempat sebenar
4. Pilih fungsi **setup** dalam menu atas, tekan **Run** dan benarkan akses (Allow). Tab `PENDAFTARAN` akan dicipta dengan header.
5. **Deploy › New deployment** › jenis **Web app** › Execute as: **Me** › Who has access: **Anyone** › Deploy. Salin URL yang berakhir dengan `/exec`.
6. Dalam `index.html`, tampal URL itu di `const API_URL = '';`. Tukar juga `[VENUE]` dalam `index.html`.
7. Cipta repo **`kmb-digital/bengkel-appscript`** di GitHub. Upload semua fail, termasuk folder `icons/`. Kemudian buka **Settings › Pages** › Branch: `main` › Save.
8. Link siap: `https://kmb-digital.github.io/bengkel-appscript/`

## Semakan

- Kongsi link dalam WhatsApp: thumbnail patut keluar. Kalau thumbnail lama yang keluar, tambah `?v=2` di hujung link.
- Buat satu pendaftaran ujian, semak baris baharu dalam Sheet, kemudian taip `YA` di lajur **Batal** untuk baris ujian itu.

## Cara urus peserta

- **Status** (lajur I) dikira automatik: `BERJAYA (#n)` atau `MENUNGGU (#n)`.
- **Peserta tarik diri:** taip `YA` di lajur **Batal**. Orang pertama dalam senarai menunggu akan naik ke `BERJAYA` serta-merta. Maklumkan kepada mereka melalui WhatsApp.
- Peserta boleh semak status sendiri di tab **Semak status** menggunakan emel mereka.
- Jangan ubah susunan atau nama lajur dalam Sheet.

## Bila ubah Code.gs

Pergi ke **Deploy › Manage deployments › Edit (ikon pensel) › Version: New version › Deploy**, supaya URL kekal sama.
