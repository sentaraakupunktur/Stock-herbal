# Stok Obat Herbal

Aplikasi pencatat stok obat herbal untuk Android (PWA → APK lewat PWABuilder).

- Produk: nama, kategori, satuan, harga modal, harga jual, stok, stok minimum, aktif/nonaktif
- Transaksi: Jual, Pakai, Masuk — per terapis
- Beranda: tabel stok, nilai stok, omzet, untung, biaya pakai, rekap per terapis
- Riwayat, edit transaksi, cadangan & pulihkan data, ekspor CSV
- Sinkron otomatis ke Google Sheet (lihat CARA-SAMBUNG-GSHEET.txt, kode di apps-script/Code.gs)
- Laporan bulanan: teks atau 3 foto (keuangan, daftar stok, stok keluar), bagikan ke WhatsApp / salin / file CSV

Alamat aplikasi: https://sentaraakupunktur.github.io/Stock-herbal/

Data tersimpan offline di HP masing-masing. Buat cadangan rutin dari menu Lainnya.
Setiap update aplikasi, naikkan versi cache di `sw.js` (stok-herbal-v4 → v5, dst).
