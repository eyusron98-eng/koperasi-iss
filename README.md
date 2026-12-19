# Koperasi ISS — Sistem Bahan Dapur

Aplikasi pengelolaan pesanan, tugas beli pasar, pengiriman, dan laporan margin Koperasi Konsumen ISS.

## Konfigurasi (tanpa menyimpan rahasia di repositori)

1. Salin `config.example.js` menjadi `config.js` di folder yang sama dengan `index.html`.
2. Isi `API_URL` (alamat Web App Google Apps Script) serta data kontak operasional lokal di `config.js`. Berkas `config.js` sudah diabaikan di `.gitignore` agar tidak pernah ter-commit ke repositori publik.
3. Jika aplikasi dibuka dari hosting statis tanpa berkas `config.js`, alamat server juga dapat diisi satu kali pada menu **Pengaturan Server** di halaman masuk (disimpan lokal di browser perangkat).

## Penyiapan Backend Google Apps Script (`apps-script/Code.gs`)

- **Sheet baru**: Jalankan fungsi `inisialisasi()` secara manual dari editor Apps Script untuk membuat struktur sheet (`orders`, `order_items`, `tugas_beli`, `pengiriman`, `kerugian`, `users`, `sessions`). Tidak ada akun bawaan yang dibuat otomatis.
- **Membuat admin pertama (khusus sheet baru)**: Jalankan fungsi `buatAdminAwal(username, password, name)` secara manual di editor Apps Script (minimal 6 karakter kata sandi).
- **Migrasi kata sandi lama (khusus sheet yang sudah ada)**: Buat salinan cadangan Google Sheet terlebih dahulu, lalu jalankan fungsi `migrasiHashPassword()` sekali dari editor Apps Script untuk mengonversi seluruh kata sandi teks biasa ke hash bergaram (`h1$...`). Setelah itu segera ganti semua kata sandi lama.

## Menjalankan Uji Otomatis Lokal

Tidak memerlukan paket eksternal tambahan (cukup Node.js bawaan):

```bash
node tests/auth.test.js
```