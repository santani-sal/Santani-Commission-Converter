# Cara mulai dari GitHub

## 1. Siapkan repository

Buat repository baru bernama **santani-commission-converter**. Disarankan pilih **Private** untuk menyimpan source code internal.

## 2. Upload source code

Cara paling mudah untuk pengguna Windows:

1. Download dan extract `santani-commission-converter-v0.4.3-github.zip`.
2. Install dan buka GitHub Desktop.
3. Pilih **File → Add Local Repository** lalu arahkan ke folder hasil extract.
4. Jika folder belum menjadi Git repository, pilih opsi untuk membuat repository baru di folder tersebut.
5. Isi summary `Santani Commission Converter v0.4.3 — visual refresh`, klik **Commit to main**, lalu klik **Publish repository**.
6. Pastikan pilihan **Keep this code private** aktif.

Alternatif lewat Git Bash/terminal dari folder project:

```bash
git init
git add .
git commit -m "Santani Commission Converter v0.4.3 — visual refresh"
git branch -M main
git remote add origin https://github.com/USERNAME/santani-commission-converter.git
git push -u origin main
```

Ganti `USERNAME` dengan username GitHub milik perusahaan/pemilik repository.

## 3. Uji aplikasi di komputer

Install Node.js 22.12 atau yang lebih baru, kemudian jalankan:

```bash
npm install
npm test
npm run dev
```

Buka URL lokal yang ditampilkan Vite. File transaksi tidak dikirim ke server; parser dan kalkulasi berjalan di browser.

## 4. Website online

Workflow GitHub Pages disiapkan di `.github/workflows/deploy.yml` dan hanya berjalan jika dipicu manual. Sebelum menyalakannya, baca catatan privasi pada README: GitHub Pages Free memerlukan repository publik; situs Pages yang dipublikasikan secara normal dapat terlihat publik walaupun source repo private. GitHub juga memperingatkan bahwa situs Pages yang diterbitkan tetap dapat diakses publik, meskipun repository sumber bersifat private. Untuk website internal perusahaan, gunakan hosting yang memiliki kontrol akses (misalnya server/VPN perusahaan), bukan URL publik.

## Jangan upload ke GitHub

Jangan commit file transaksi customer, file `.csv`, `.xls`, `.xlsx`, data rekening, atau workbook template contoh Saeful. `.gitignore` sudah mengabaikan file transaksi umum, tetapi tetap periksa daftar file sebelum commit.
