# Dompet Insight v1

Aplikasi web sederhana untuk menganalisis export Excel/CSV dari Realbyte Money Manager.

## Fungsi utama

- Upload file Realbyte `.xlsx`, `.xls`, atau `.csv`
- Normalisasi transaksi:
  - Real Income
  - Real Expense
  - Internal Transfer
  - Cash Denomination Transfer
  - Investment Movement
  - IPO Refund
  - Investment Income / Realized Gain
  - Investment Loss/Expense
  - PayLater Accrued Expense
  - PayLater Settlement
  - Needs Review
- Dashboard KPI:
  - Pendapatan asli
  - Pengeluaran asli
  - Surplus/defisit
  - Saving rate
  - Transfer yang dikecualikan
  - PayLater terdeteksi
  - Investasi terdeteksi
  - Financial score
- Grafik tren bulanan dan top kategori pengeluaran
- Ledger PayLater dan investasi
- Export CSV hasil normalisasi dan ringkasan bulanan

## Cara menjalankan

### Opsi 1 — Langsung buka di browser

1. Extract ZIP.
2. Buka `index.html`.
3. Pastikan internet aktif karena aplikasi memakai CDN untuk membaca Excel dan membuat grafik.
4. Upload file export dari Realbyte.

### Opsi 2 — Upload ke GitHub Pages

1. Buat repository baru.
2. Upload semua file di folder ini.
3. Buka Settings → Pages.
4. Pilih branch `main` dan folder `/root`.
5. Buka link GitHub Pages.

### Opsi 3 — CodePen

1. Buat Pen baru.
2. Masukkan isi `index.html` bagian dalam `<body>` ke panel HTML.
3. Masukkan isi `styles.css` ke panel CSS.
4. Masukkan isi `app.js` ke panel JS.
5. Di Settings → JS, tambahkan external scripts:
   - `https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js`
   - `https://cdn.jsdelivr.net/npm/chart.js@4.4.9/dist/chart.umd.min.js`

## Catatan penting untuk data kamu

- Transfer uang kertas ke uang receh tidak dihitung sebagai pengeluaran.
- Transfer investasi, pembelian saham/BTC, dan refund IPO tidak langsung dianggap income/expense.
- Dividen, bonus warrant, dan realized gain dianggap income investasi.
- PayLater lama yang masih cash basis dan PayLater baru yang accrual basis bisa bercampur. Cek transaksi PayLater besar secara manual.
- Baris dengan label `Needs Review` perlu diperiksa ulang karena aturan otomatis belum yakin.

## Pengembangan versi berikutnya

- Simpan aturan custom ke localStorage.
- Tambah halaman koreksi manual per transaksi.
- Tambah laporan net worth per akun.
- Tambah rekonsiliasi PayLater antara transaksi akrual dan pelunasan.
- Tambah modul investasi dengan daftar saham/BTC, modal, harga jual, dan realized gain/loss.
- Tambah export ke Excel.
