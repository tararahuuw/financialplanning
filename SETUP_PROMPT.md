# Prompt setup Apps Script (untuk Claude Code yang terhubung ke Chrome)

Salin semua isi di bawah garis ini ke Claude Code.

---

Tolong pasang aplikasi web "Brankas Keluarga" ke proyek Google Apps Script milikku, sampai bisa dibuka lewat URL `/exec`. Kerjakan sendiri langkah demi langkah, dan berhenti untuk bertanya hanya jika butuh login atau persetujuan di browser.

## Bahan
- Repo (private): `https://github.com/tararahuuw/financialplanning`, branch `main`. Berisi `Code.gs`, `Index.html`, `appsscript.json`. Clone dengan `gh repo clone tararahuuw/financialplanning` (atau `git clone`). Jika tidak punya akses, minta aku mengunduh ZIP-nya.
- Spreadsheet database: `https://docs.google.com/spreadsheets/d/1ODEp61J5yJ12f70csYfCioQBxPYH-ykO8Z2WOUBW3Dk/edit` (namanya "Brankas Keluarga DB", sekarang masih kosong).
- Di Chrome-ku sudah terbuka proyek Apps Script yang terikat ke spreadsheet itu (dibuat lewat Extensions > Apps Script, namanya "Project tak berjudul"). Ambil **Script ID** dari URL tab itu: `script.google.com/.../projects/<SCRIPT_ID>/edit`. Salin persis dari URL, jangan menebak.

## Aturan penting
- Proyek HARUS tetap terikat (container-bound) ke spreadsheet di atas. Fungsi `setup()` memakai `SpreadsheetApp.getActiveSpreadsheet()`. Jangan membuat proyek standalone baru.
- Jangan mengubah isi `Code.gs`, `Index.html`, atau `appsscript.json`. Pasang apa adanya.
- Nama file HTML di proyek harus `Index` (clasp menamainya otomatis dari `Index.html`).
- Jangan menghapus atau menimpa data di spreadsheet.

## Jalur A (utama): clasp
1. Pastikan Node.js ada. Jalankan `npm i -g @google/clasp`.
2. Buka `https://script.google.com/home/usersettings` di Chrome dan aktifkan **Google Apps Script API** (toggle ON). Tanpa ini clasp akan gagal.
3. `clasp login` (buka browser, aku yang menyetujui login dengan akun Google yang sama dengan pemilik spreadsheet).
4. Di folder kosong terpisah: `clasp clone <SCRIPT_ID>` untuk mengambil proyek yang ada. Lalu salin `Code.gs`, `Index.html`, `appsscript.json` dari repo ke folder itu, menimpa file hasil clone. Pastikan `.clasp.json` tetap menunjuk ke `<SCRIPT_ID>`.
5. `clasp push -f` (ya untuk menimpa manifest).
6. Di editor Apps Script (Chrome), pilih fungsi `setup`, klik Jalankan, dan setujui otorisasi. Jika muncul "Google hasn't verified this app", klik Advanced > Go to ... (unsafe) > Allow.
7. Cek spreadsheet: harus ada sheet `Berangkas` (terisi 3 baris: alam, icha, keluarga), `Pendapatan`, `Kantong`, `Mutasi`, `Pengaturan`, `Hutang`, `CicilanHutang`, `Aset`, `InvTrx`, `InvHarga`, dengan header berwarna biru.
8. Deploy: di editor Apps Script klik Terapkan > Deployment baru > jenis **Aplikasi web**.
   - Deskripsi: `v1`
   - Jalankan sebagai: **Pengguna yang mengakses aplikasi web**
   - Yang memiliki akses: **Siapa saja**
   - Klik Terapkan dan setujui bila diminta. Catat URL aplikasi web (berakhiran `/exec`).
   (Alternatif via CLI: `clasp deploy -d v1`, tapi pastikan setelan webapp mengikuti manifest.)

## Jalur B (cadangan, jika clasp gagal): salin lewat clipboard
Di editor Apps Script (Chrome):
1. Settings (ikon gerigi) > centang "Tampilkan file manifes appsscript.json di editor".
2. Untuk tiap file, salin isinya ke clipboard dengan `pbcopy < file` (macOS) lalu fokus ke editor, Cmd+A, Cmd+V. Jangan mengetik karakter satu per satu, karena editor memakai auto-indent dan auto-close bracket yang merusak kode.
   - `Code.gs` ← isi `Code.gs`
   - `appsscript.json` ← isi `appsscript.json`
   - Tambah file HTML baru lewat tombol + > HTML, beri nama `Index`, tempel isi `Index.html`.
3. Simpan (Cmd+S), lalu lanjut dari langkah 6 di Jalur A.

## Verifikasi akhir
- Buka URL `/exec` di tab baru (login dengan akunku). Dashboard biru harus tampil tanpa pesan "Aplikasi belum siap".
- Uji cepat: tambah satu pendapatan lewat tombol +, lalu pastikan barisnya muncul di sheet `Pendapatan`. Hapus transaksi uji itu setelahnya lewat aplikasi.
- Laporkan kepadaku: URL `/exec`, daftar sheet yang terbentuk, dan error apa pun (kutip pesannya).

## Setelah selesai, ingatkan aku
- Bagikan spreadsheet ke akun Icha sebagai Editor, karena aplikasi berjalan sebagai pengguna yang mengakses.
- Untuk update kode di masa depan: edit file, `clasp push`, lalu Terapkan > Kelola deployment > Edit > Versi baru, agar URL tidak berubah.
