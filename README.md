# Brankas Keluarga: financial planning Alam & Icha (Google Apps Script + Google Sheets)

Database = Google Sheets. Aplikasi = Apps Script Web App.

## Cara pasang (±5 menit)
1. Buat Google Spreadsheet baru (mis. "DB Finplan Keluarga").
2. Menu **Extensions → Apps Script**.
3. Buat file: `Code.gs` (isi dari `Code.gs`), `Index.html` (isi dari `Index.html`).
   Di Project Settings centang **Show "appsscript.json" manifest file**, lalu isi dengan `appsscript.json`.
4. Pilih fungsi `setup` → **Run** (izinkan akses). Ini membuat sheet: Berangkas, Pendapatan, Kantong, Mutasi, Pengaturan.
5. **Deploy → New deployment → Web app**. Execute as: *User accessing the web app*, Who has access: *Anyone with Google account*.
6. **Share spreadsheet** ke email Icha (Editor). Hanya yang punya akses spreadsheet yang bisa memakai app.
7. Buka URL web app, bagikan ke Icha. Setiap pengguna menyetujui izin sekali.

Ubah jenis pendapatan / kategori pengeluaran lewat sheet **Pengaturan**.

## Konsep
- **Berangkas** (Alam, Icha, Keluarga): tempat pendapatan masuk. Saat tambah pendapatan, ketiganya langsung tampil dan kamu atur persentasenya (harus 100%); sisa pembulatan masuk ke Keluarga.
- **Kantong**: amplop milik satu berangkas, **target opsional** (mis. Liburan Rp 5 jt dari Berangkas Alam).
- Aksi kantong: **Setor** (berangkas → kantong), **Belanja** (dari kantong), **Tarik** (kantong → berangkas). Ada juga **pengeluaran langsung** dari berangkas.
- Saldo tidak boleh minus; menghapus transaksi yang membuat saldo minus ditolak.
- Dashboard: KPI, kartu per berangkas, grafik bulanan, per kategori, per jenis pendapatan, progres target. Filter: periode, berangkas, jenis pendapatan.

## Hutang
- **Antar berangkas**: mis. Berangkas Keluarga berhutang ke Berangkas Alam. Saldo bebas kreditur berkurang, debitur bertambah. Cicilan membalik arah. Tanpa bunga.
- **Pihak luar** (bank, exchange crypto, fintech/pinjol, keluarga/teman, lainnya): uang pinjaman bisa masuk ke berangkas (default) atau tidak, mis. cicilan barang. Cicilan = pokok + bunga/biaya; bunga dihitung sebagai pengeluaran (kategori "Bunga & Biaya Pinjaman").
- **Sumber dana cicilan** dipilih tiap kali bayar (default: berangkas yang berhutang). Hutang pihak luar: saldo berangkas sumber dipotong (pokok + bunga). Hutang antar berangkas: uang pindah dari berangkas sumber ke berangkas pemberi pinjaman (sumber tidak boleh sama dengan pemberi pinjaman). Kolom `sumber` di sheet `CicilanHutang` ditambahkan otomatis; cicilan lama dianggap dibayar oleh berangkas yang berhutang.
- Jatuh tempo opsional dengan penanda "N hari lagi" / "Terlambat". Kekayaan bersih = total saldo - hutang pihak luar.
- Validasi: pinjaman antar berangkas dan cicilan tidak boleh melebihi saldo bebas; pokok cicilan tidak boleh melebihi sisa; hutang yang sudah punya cicilan harus dihapus cicilannya dulu.
- Sheet `Hutang` dan `CicilanHutang` dibuat otomatis saat pertama dipakai, tanpa perlu menjalankan `setup()` ulang.

## Neraca: Hutang & Investasi

Menu **Neraca** berisi ringkasan kekayaan bersih (kas + investasi + piutang − hutang) dan dua tab: **Hutang** dan **Investasi**.

### Investasi
- Sheet `Aset`, `InvTrx`, `InvHarga` dibuat otomatis saat pertama dipakai.
- **Aset baru**: pilih kelas (Saham / Crypto / Obligasi / Lainnya), berangkas pemilik, kode, dan posisi awal (jumlah + harga rata-rata). Posisi awal hanya saldo pembuka, tidak memotong kas.
- **Beli**: harga rata-rata dihitung ulang `(jumlah lama × avg + nilai beli + fee) / jumlah baru`. **Jual**: PnL terealisasi `(hasil − fee) − jumlah × avg`.
- Opsi **pakai kas**: beli memotong dan jual menambah saldo bebas berangkas pemilik. Matikan jika dana tidak lewat berangkas.
- **Update harga** (tombol *Harga*): isi harga pasar terbaru dan koreksi avg untuk semua aset sekaligus, mis. di akhir bulan. Setiap update menyimpan snapshot untuk grafik.
- PnL belum terealisasi = nilai pasar − modal. Grafik: nilai vs modal per bulan, PnL % per bulan, alokasi per kelas, dan riwayat harga per aset.
- Hanya transaksi **terakhir** pada sebuah aset yang bisa dibatalkan.
