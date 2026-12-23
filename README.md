# Jimpitan RT 24

Aplikasi kas jimpitan RT 24: frontend `index.html` (Vercel), backend Google Apps Script `Code.gs`, data di Google Sheets.

Fitur utama: input jimpitan harian per gang (JK: J1–J13 & K1–K8; LM: L1–L16 & M1–M12; MN: M13–M23 & N1–N8; NO: N9–N15 & O1–O13), iuran bulanan/lain, tunggakan, kas keluar, pengumuman, setoran petugas berfoto dengan konfirmasi Admin, kuitansi, audit log, transparansi kas publik, versi desktop dengan sidebar dan pencarian global (Ctrl/Cmd+K).

Fitur profesional lanjutan:

- **Anggaran pengeluaran per kategori** (Admin): anggaran bulanan vs realisasi, sisa, persen terpakai, peringatan over-budget di dashboard dan tab Kas Keluar. Sheet `Anggaran`.
- **Kalender piket**: jadwal petugas per tanggal beserta gang-nya, tanpa fitur tukar jadwal.
- **Analitik tunggakan**: bucket umur tunggakan, rumah paling sering kosong (Admin), kepatuhan per blok/gang, prediksi kas akhir bulan (rata-rata pemasukan harian bulan berjalan × sisa hari + saldo).
- **Inventaris aset RT**: CRUD aset (soft-delete/nonaktif), peminjaman dan pengembalian, stok tersedia. Sheet `Aset` dan `PeminjamanAset`.
- **Pusat perhatian**: pengingat dalam aplikasi untuk Admin (petugas belum input lewat jam batas, setoran belum dikonfirmasi >1 hari, tunggakan besar, anggaran over) dan petugas (jadwal hari ini, setoran pending).
- **Tutup buku periode**: Admin menutup bulan (ketik `TUTUP`); mutasi pada periode terkunci ditolak server. Admin dapat membuka kembali (ketik `BUKA`). Sheet `PeriodeTutup`.
- **Ekspor rekap bulanan lengkap** ke Excel dari tab Bulanan (Admin).

Keamanan: login PIN ter-hash, token sesi server (maksimal 1 minggu), otorisasi role di server, rate-limit login, audit log tanpa PIN/token/foto, reset data terarsip 90 hari dan dapat dipulihkan.

## Trigger pengingat opsional (default tidak aktif)

Backend menyediakan `setupTriggerPengingatHarian()` dan `pengingatHarianOtomatis()`. Trigger ini **tidak aktif secara default** dan tidak mengirim WhatsApp/email; ia hanya mencatat ringkasan pusat perhatian ke AuditLog dan Logger sekitar pukul 21.00.

Mengaktifkan (Admin, manual, sekali saja): buka editor Apps Script, pilih fungsi `setupTriggerPengingatHarian`, klik Run, setujui izin. Menonaktifkan: menu Triggers (ikon jam) di editor Apps Script, hapus trigger `pengingatHarianOtomatis`.

## Deploy

1. Merge frontend ke `main` (Vercel deploy otomatis) lebih dulu.
2. Salin `Code.gs` terbaru ke editor Google Apps Script, simpan, lalu Deploy → Manage deployments → Edit → Version: New version → Deploy (akses tetap sama). Jangan membuat deployment baru agar URL tidak berubah.
3. Sheet baru (`Anggaran`, `Aset`, `PeminjamanAset`, `PeriodeTutup`) dibuat otomatis saat pertama dipakai.
4. Tes backend: `node tests/code-gs.test.js`.
