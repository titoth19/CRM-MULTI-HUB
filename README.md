# Central CRM Hub

Aplikasi web **CRM multi-brand** berbasis **Google Apps Script** dan **Google Sheets** untuk mengelola prospek, follow-up WhatsApp, pipeline penjualan, hingga *repeat closing* dalam satu dashboard terpusat tanpa biaya server bulanan (*zero-server cost*).

> **Catatan Privasi:** Repositori ini adalah versi publik yang sudah disanitasi. Seluruh `spreadsheetId` asli, ID gambar Drive, dan data pelanggan telah diganti dengan *placeholder*.

---

## Ringkasan Dampak (Data Agregat)

Digunakan untuk mengonsolidasikan operasional 3 brand (**Bolphis**, **Risolna**, dan **Nano's Bakery**) dalam satu antarmuka *mobile-first*:

| Metrik | Nilai Agregat |
| --- | --- |
| Workspace Brand | 3 brand (spreadsheet terpisah) |
| Total Prospek Terkelola | 12.489 record (contoh snapshot Bolphis) |
| Rasio Konversi Closing | 75% |
| Customer Loyal (*Repeat Closing*) | 20 customer · 89 total repeat (4,5× rata-rata) |

*(Seluruh data pribadi pelanggan seperti nama dan nomor WhatsApp tidak dipublikasikan di repositori ini.)*

---

## Arsitektur & Keputusan Teknis

```text
Browser (Mobile-First SPA)
  ├─ Local Cache (localStorage: crm_v4) + Optimistic UI
  ├─ Chart.js v4.4.0 (Closing per Wilayah & Distribusi Pipeline)
  ├─ SheetJS / XLSX v0.18.5 (4-Step Import Wizard & CSV Export)
  │
  ▼  google.script.run
Google Apps Script Backend (kode.gs)
  ├─ _withLock_()       → LockService mencegah race condition saat edit bersamaan
  ├─ _findRowIndexById_ → TextFinder API mencari ID tanpa memuat seluruh sheet ke memori
  ├─ Utilities.getUuid()→ Primary key unik menggantikan timestamp
  ├─ _logHistory_()     → Pencatatan riwayat terstruktur di sheet `Riwayat`
  │
  ▼  Multi-Tenant Isolation
Google Sheets (1 spreadsheet terpisah per brand)
  ├─ Sheet `Customers` (10 kolom: ID, Waktu Input, Nama, No WA, Alamat, Status, Jumlah FU, Terakhir Kontak, Total Repeat, Riwayat Transaksi)
  ├─ Sheet `Templates` (6 template WA: fu1, fu2, fu3, testi, retensi, repeat)
  └─ Sheet `Riwayat`   (log transaksi closing & repeat terstruktur)
```

### Mengapa Keputusan Ini Diambil?
- **Multi-tenant per Spreadsheet:** Memisahkan data **Bolphis**, **Risolna**, dan **Nano's Bakery** di spreadsheet berbeda mencegah tercampurnya data antar-brand serta menjaga batas kuota sel per file Google Sheets.
- **`LockService` (`waitLock(15000)`):** Melindungi operasi tulis (`addCustomer`, `bulkAddCustomers`, `updateCustomer`, `deleteCustomer`, `updateFU`, `updateStatus`, `addRepeatClosing`, `saveTemplates`) dari *race condition* ketika beberapa admin mengedit bersamaan.
- **`createTextFinder` (`matchEntireCell`):** Mencari baris customer berdasarkan UUID langsung di sisi server Google Sheets sehingga tetap ringan pada ribuan hingga belasan ribu baris.
- **`localStorage` Cache + Optimistic UI:** Mengurangi waktu tunggu *cold start* Apps Script saat berpindah halaman dan menjaga pengalaman tetap responsif di perangkat mobile.
- **Import Wizard 4 Langkah:** Mendukung `.xlsx`, `.xls`, dan `.csv` dengan *auto-mapping* kolom, normalisasi nomor WA (`62...`), normalisasi status, deteksi duplikat terhadap database maupun sesama file, dan pengiriman bertahap (`BATCH = 100`).

---

## Fitur Utama

1. **Multi-Brand Workspace Selector:** Berpindah cepat antara Bolphis, Risolna, dan Nano's Bakery dari satu URL.
2. **Dashboard KPI & Visualisasi:** Ringkasan prospek real-time, daftar *Terlama Tanpa Kontak* (>3 hari / >7 hari), grafik *Closing per Wilayah*, dan *Distribusi Pipeline*.
3. **Input Customer Baru:** Validasi nomor WhatsApp sebagai *primary key* agar tidak terjadi duplikasi.
4. **Master Data (Infinite Scroll):** Memuat 40 baris per *chunk* dengan `IntersectionObserver`, pencarian *debounced*, filter status, aksi CRUD, dan export CSV.
5. **Kanban Pipeline (5 Kolom):** *Baru Masuk*, *Follow Up 1×*, *Follow Up 2×*, *Persisten 3×+*, dan *Closing*.
6. **Repeat Closing:** Pelacakan pelanggan loyal, rata-rata transaksi berulang, filter *2× / 3× Closing / Top Customer*, serta modal riwayat transaksi.
7. **Promo & Retensi + Template WhatsApp Dinamis:** 6 template dengan variabel `[Nama]` & `[Sapaan]` berbasis waktu, *picker* 1-klik, dan broadcast massal segmen Closing.
8. **Dark & Light Mode:** Tema adaptif dengan palet warna unik per brand.

---

## Tech Stack

- **Backend:** Google Apps Script (`HtmlService`, `SpreadsheetApp`, `LockService`, `Utilities`)
- **Database:** Google Sheets (Multi-tenant)
- **Frontend:** Vanilla HTML5, CSS3 (CSS Variables, Glassmorphism), Vanilla JavaScript
- **Library CDN:** `Chart.js v4.4.0`, `SheetJS/XLSX v0.18.5`, `Font Awesome v6.5.0`, Google Fonts (`Plus Jakarta Sans`, `Sora`, `JetBrains Mono`)

---

## Cara Deploy (Self-Hosted)

1. Buat **3 Google Spreadsheet** baru (satu per brand). Salin masing-masing `spreadsheetId` dari URL.
2. Buka [Google Apps Script](https://script.google.com/) dan buat proyek baru.
3. Buat file **`Code.gs`** lalu salin isi `kode.gs`. Ganti seluruh placeholder `YOUR_BRAND*_SPREADSHEET_ID` dengan ID spreadsheet Anda.
4. Buat file HTML bernama **`Index`** (huruf kapital `I` agar cocok dengan `createHtmlOutputFromFile('Index')`) lalu salin isi `index.html`.
   - *(Opsional)* Ganti placeholder `YOUR_BRAND*_LOGO_DRIVE_ID` dengan ID file logo di Google Drive. Jika dikosongkan, aplikasi otomatis menampilkan avatar inisial brand.
5. Jalankan fungsi **`initSheets()`** satu kali secara manual dari Apps Script Editor untuk membuat sheet `Customers`, `Templates`, dan `Riwayat` beserta header dan template default.
6. Klik **Deploy → New deployment → Web app**, atur akses sesuai kebutuhan tim, lalu salin URL web app.

---

## Demo

- **Video Demo (Landscape):** *(tambahkan link video demo LinkedIn / YouTube / Drive di sini)*
- **Screenshot UI:** *(tambahkan screenshot yang sudah disamarkan data pribadinya ke folder `docs/` jika ingin ditampilkan)*

---

## Lisensi

Dirilis dengan lisensi [MIT](./LICENSE).

**Dibuat oleh:** Muhammad Athaillah Baharuddin — D4 Teknik Informatika / TKJ, Politeknik Negeri Ujung Pandang.
