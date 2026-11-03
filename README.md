# Santani Commission Converter

Aplikasi internal PT Santani Agro Lestari untuk membaca satu file export Accurate (CSV/XLS/XLSX), memeriksa status pelunasan invoice, menghitung komisi per barang, dan menyiapkan laporan Excel.

> **Status project:** Prototype / tahap pengujian. Cocokkan hasil dengan data sumber sebelum digunakan sebagai dasar pembayaran komisi resmi.

## Fitur Utama

- Upload satu file export Accurate.
- Mendukung CSV, XLS, dan XLSX.
- Membaca invoice, pelanggan, barang, harga, dan pembayaran.
- Menghitung komisi otomatis per barang.
- Memvalidasi pembayaran dan batas 70 hari.
- Pengecualian khusus pelanggan Azalea.
- Menampilkan invoice yang perlu diperiksa.
- Menghasilkan laporan Excel dalam tiga sheet: Detail, Rekap, dan Validasi.

## Aturan Perhitungan Komisi

### Kelayakan Invoice

1. Invoice harus lunas 100%.
2. Pembayaran lunas maksimal 70 hari sejak tanggal invoice.
3. Pelunasan lebih dari 70 hari tidak dihitung, kecuali Azalea.
4. Azalea tetap memenuhi syarat meskipun lunas lebih dari 70 hari.
5. Data yang tidak lengkap atau tidak konsisten ditandai Perlu Review.

### Tarif Komisi

| Produk | Tarif |
|---|---:|
| SULPHOS 27 | 0,05% |
| AMMONIUM CHLORIDA (UREON) | 0,05% |
| ZA China / ZA Cina / ZA (Cina) | 0,05% |
| KCL | 0,05% |
| TSP | 0,05% |
| Produk lainnya | 0,20% |

Komisi dihitung dari Total Harga masing-masing barang dan dibulatkan ke rupiah terdekat.

## Cara Menggunakan

1. Download export penjualan dari Accurate.
2. Pastikan data sudah difilter untuk satu sales.
3. Buka Santani Commission Converter.
4. Upload satu file Accurate.
5. Periksa nama sales.
6. Klik Proses & Hitung Komisi.
7. Periksa hasil dan catatan validasi.
8. Download laporan Excel.

## Menjalankan Aplikasi

Persyaratan: Node.js 22.12 atau lebih baru.

Install dependency:

```bash
npm install
```

Jalankan aplikasi:

```bash
npm run dev
```

Buka URL localhost yang muncul pada terminal.

Jalankan pengujian:

```bash
npm test
```

Build produksi:

```bash
npm run build
```

Catatan: Jangan membuka index.html dengan klik dua kali untuk menjalankan React. Gunakan Vite melalui terminal.

## Privasi dan Keamanan

- File transaksi diproses di browser.
- Jangan upload file transaksi pelanggan ke GitHub.
- Jangan commit CSV, XLS, XLSX, data rekening, atau workbook komisi.
- Gunakan repository Private.
- Website yang dipublikasikan tetap perlu pengaturan akses tersendiri.

## Teknologi

- React
- Vite
- SheetJS
- ExcelJS
- lucide-react

## Status Pengembangan

Pengujian unit aturan komisi: 9 dari 9 skenario lulus pada pengujian terakhir.

Build produksi dan kesesuaian penuh dengan template Excel Saeful masih perlu diverifikasi sebelum penggunaan resmi.

## Repository

Nama repository: `santani-commission-converter`

Visibility: **Private**

---

**PT Santani Agro Lestari**  
Internal Application — Santani Commission Converter.
