# Autentikasi ABSENSI SISWA

## Arsitektur
- Frontend: HTMLService (index.html, Styles.html, Client.html).
- Backend: Google Apps Script (Code.gs, Auth.gs, Database.gs).
- Database: Google Spreadsheet yang hanya diakses melalui backend.
- Peran: ADMIN dan GURU.

## Keamanan
- Password di-hash menggunakan PBKDF2-HMAC-SHA256 dengan salt unik per pengguna.
- Token sesi acak tidak disimpan langsung; hanya SHA-256 token hash yang dicatat di sheet SESSIONS.
- Masa berlaku sesi: 4 jam.
- Logout mencabut sesi.
- Akun nonaktif tidak dapat login.
- Pembuatan akun guru memerlukan role ADMIN.
- Fungsi bootstrap ADMIN berakhiran underscore sehingga tidak dapat dipanggil melalui google.script.run.

## Persiapan project Apps Script
1. Buat project Google Apps Script.
2. Salin file .gs dan .html dari repository ke project Apps Script dengan nama yang sama (tanpa ekstensi .gs/.html pada editor Apps Script).
3. Di Project Settings > Script Properties, tambahkan:
   - OWNER_EMAIL: alamat Gmail pemilik project Apps Script.
   - BOOTSTRAP_USERNAME: username ADMIN pertama (4-30 karakter).
   - BOOTSTRAP_PASSWORD: password sementara minimal 12 karakter.
   - SPREADSHEET_ID: opsional; jika kosong, database baru dibuat otomatis.
4. Jalankan fungsi initializeDatabase_ dari Apps Script Editor sebagai pemilik project.
5. Jalankan fungsi setupInitialAdmin_ satu kali sebagai pemilik project.
6. Pastikan log menyatakan setup berhasil. Fungsi menghapus BOOTSTRAP_USERNAME dan BOOTSTRAP_PASSWORD setelah berhasil.
7. Hapus juga nilai bootstrap jika setup gagal, perbaiki penyebabnya, lalu isi ulang hanya saat siap mencoba lagi.
8. Deploy > New deployment > Web app. Jalankan sebagai pemilik project. Atur akses sesuai kebijakan sekolah; jangan membagikan spreadsheet database kepada guru.

## Catatan penting
- Jangan menyimpan password, token, atau ID rahasia di GitHub.
- Batasi akses editor Apps Script hanya untuk pemilik dan pengelola tepercaya.
- Batasi akses spreadsheet database hanya untuk pemilik.
- Sesi saat ini disimpan di memori browser; refresh halaman akan meminta login ulang.
- Jangan menambahkan fitur data siswa/absensi sebelum semua operasi backend menerapkan requireAuth_ dan requireRole_.
- Untuk produksi, tambahkan penggantian password, pemulihan akun, pengelolaan sesi aktif, kebijakan backup, dan audit admin.
