# ABSENSI SISWA — Versi Baru

Folder ini berisi aplikasi baru yang dibangun terpisah dari aplikasi lama.

## Prinsip keamanan
- Aplikasi lama di folder/root utama tidak diubah.
- Database tetap menggunakan Spreadsheet lama melalui Script Property `SPREADSHEET_ID`.
- Jangan menjalankan fungsi yang menghapus atau mengosongkan data selama tahap pembangunan.
- Koneksi database versi baru hanya memeriksa sheet dan header; tidak membuat ulang, menghapus, atau mengubah data.
- Akun, sesi, riwayat login, dan Audit Log lama dipertahankan.

## Tahap pembangunan
1. Fondasi aplikasi dan validasi koneksi Spreadsheet.
2. Login ADMIN/GURU menggunakan tabel akun lama.
3. Data siswa, foto profil, dan barcode internal.
4. Pengaturan jam sekolah dan jadwal piket guru.
5. Absensi masuk/pulang tanpa foto bukti.
6. WhatsApp orang tua melalui pesan siap-kirim (guru tetap menekan tombol Kirim).
7. Laporan dan pengujian.

## Pemasangan
Buat project Google Apps Script baru. Salin file dari folder ini ke project baru sesuai petunjuk yang akan diberikan setelah fondasi selesai. Atur Script Property `SPREADSHEET_ID` secara pribadi menggunakan ID Spreadsheet lama. Jangan mengirim ID atau kredensial ke chat.

**Penting:** jangan menjalankan fungsi setup ADMIN awal. Akun yang ada akan digunakan kembali setelah koneksi database diverifikasi.
