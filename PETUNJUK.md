# Lamaran Tracker: panduan pasang (±10 menit)

Web app ini membaca dan menulis langsung ke spreadsheet "Until 100 Companies? I'm Ready" lewat Google Apps Script. ID spreadsheet sudah terisi di `Code.gs`.

## 1. Buat proyek Apps Script
1. Buka spreadsheet-mu, lalu **Ekstensi → Apps Script**.
2. Di file `Code.gs`, hapus isinya dan tempel seluruh isi `Code.gs` dari paket ini.
3. Klik **+ (Tambah file) → HTML** empat kali, dengan nama persis: `Index`, `Style`, `App`, `Modul` (tanpa `.html`). Tempel isi file yang sesuai ke masing-masing.
4. (Opsional) Di **Project Settings**, centang "Show appsscript.json manifest file", lalu samakan isinya dengan `appsscript.json` dari paket ini.
5. Klik **Simpan**.

## 2. Beri izin
1. Di editor, pilih fungsi `setupExtras` lalu klik **Jalankan**.
2. Setujui izin akses (Spreadsheet, dan Email bila kamu mengaktifkan ringkasan harian). Bila muncul peringatan "belum diverifikasi", pilih **Lanjutan → Buka (tidak aman)**. Ini wajar karena skrip itu milikmu sendiri.
3. Fungsi ini sekaligus membuat 4 kolom tambahan di sebelah kanan tabelmu: `LINK LOWONGAN`, `KONTAK HRD`, `GAJI`, `TINDAK LANJUT`. Kolom lamamu tidak diubah.

## 3. Terbitkan sebagai web app
1. **Deploy → Deployment baru → Jenis: Aplikasi web**.
2. *Execute as*: **Saya**. *Who has access*: **Hanya saya**.
3. Klik **Deploy**, lalu salin URL-nya. Buka di browser, dan di HP pilih "Tambahkan ke layar utama".

Setelah mengubah kode, buka **Deploy → Kelola deployment → ikon pensil → Versi baru → Deploy** agar URL yang sama memakai kode terbaru.

## Fitur
- **Beranda:** hero 100 kotak (satu kotak = satu lamaran, berwarna menurut hasil), tingkat respons, rata-rata waktu balasan, proyeksi tanggal target tercapai, heatmap kebiasaan melamar.
- **Lamaran:** cari, filter, urutkan, ubah status langsung dari tabel, tambah/ubah/hapus, ekspor CSV. Semua tertulis ke sheet.
- **Papan:** kanban seret-lepas antar tahap.
- **Analisis:** corong seleksi, respons per sumber/kategori posisi/jenis, waktu balasan, hari melamar, wawasan otomatis, dan cek kualitas data (lamaran ganda, status vs catatan tidak cocok, tanggal bermasalah).
- **Tindak lanjut:** daftar follow-up dan lamaran "hangus" (aturan 21 hari dari catatanmu, bisa diubah), plus 5 template email yang terisi otomatis.
- **Belajar:** 8 modul dengan kuis dan progres tersimpan, serta alat bantu (kalkulator PPN, PPh 21, PPh 23, latihan hitung cepat).
- **Pengaturan:** target dan tenggat, ambang hari, tema terang/gelap, ringkasan email harian (±07.00 WIB).

## Catatan
- Tab dan header dicari otomatis (kolom `PERUSAHAAN` + `POSISI`). Untuk mengunci ke satu tab, isi `SHEET_NAME` di `Code.gs`.
- Tanggal ditulis ke sheet dalam format yang sama dengan milikmu, mis. `Senin, 03 Agustus 2026`.
- Baris yang menaruh status di kolom tanggal respons (seperti "Berhenti Tahap Interview") tetap terbaca.
- Tombol Hapus menghapus baris di spreadsheet. Pakai riwayat versi Google Sheets bila perlu memulihkan.
- Grafik dan font memuat dari CDN, jadi butuh internet. Konten modul pajak bersifat edukasi, cek aturan terbaru di pajak.go.id sebelum dipakai untuk pekerjaan nyata.
- Menambah modul belajar: tambahkan objek baru di array `MODULES` pada `Modul.html`.
