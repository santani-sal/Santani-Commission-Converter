# Changelog

## v0.4.1
- Mengganti ikon daun generik dengan logo resmi Santani yang diberikan pengguna.
- Menambahkan logo sebagai aset `public/logo-santani.png` dan favicon PNG.
- Menampilkan logo pada header mobile saat sidebar disembunyikan.
- Memperbarui preview HTML dan dokumentasi project.
- Menjaga rasio logo menggunakan `object-fit: contain`.

## v0.4.2
- Mendesain ulang dashboard agar lebih dekat dengan referensi visual pengguna: sidebar hijau, header Fuji/sakura, welcome hero, panel aturan, stepper tiga tahap, dan dashboard hasil yang lebih hidup.
- Mengganti maskot vektor sederhana dengan ilustrasi chibi original berbaju hijau-putih Santani.
- Menambahkan animasi melayang dan kilau yang ringan serta mendukung `prefers-reduced-motion`.
- Memperjelas tampilan mobile: navigasi drawer, KPI dua kolom, tabel yang dapat digulir horizontal, dan tombol aksi lebar.
- Mempertahankan logo resmi Santani merah-putih yang telah dipilih pengguna.
- Memperbarui preview statis dan panduan project.


## v0.4.3 — 3 November 2026

- Refresh visual mengikuti referensi UI dari pengguna: header besar bermerek, dekorasi Fuji/torii/sakura, hero chibi di sisi kiri, aturan komisi dalam panel khusus, stepper 1–2–3, dan dashboard dengan KPI berwarna.
- Logo resmi Santani merah-putih tetap digunakan di sidebar dan header; tidak diganti kembali dengan ikon daun ilustratif.
- Tipografi, tombol, tabel, dan kartu diperbesar untuk keterbacaan; layout mobile diperbarui.
- Perbaikan CSS mobile agar sidebar drawer dan lebar konten tetap benar setelah refresh desktop.
- 9 pengujian aturan komisi lulus. Full production build belum diverifikasi karena pengunduhan dependency npm tidak berhasil di lingkungan build.


## v0.4.4
- Added a fully self-contained offline HTML dashboard preview.
- Added helpful guidance when index.html is opened directly via file:// to prevent a blank screen.
- Clarified preview-vs-app instructions in README and quick-start guide.
