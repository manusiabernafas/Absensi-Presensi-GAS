# Presensi Karyawan GPS + Selfie (Google Apps Script)

Aplikasi presensi karyawan online berbasis Google Apps Script dan Google Sheets. Karyawan cukup membuka link dari HP, masuk dengan NIP dan PIN, lalu absen dengan validasi lokasi GPS dan foto selfie. Semua data langsung masuk ke Google Sheets, dan foto selfie tersimpan rapi di Google Drive.

Tidak perlu hosting, domain, maupun database: cukup akun Google gratis. Cocok untuk kantor kecil, toko, sekolah, klinik, proyek lapangan, organisasi, atau tugas kuliah tentang Apps Script. Tampilan karyawan dibuat seperti aplikasi HP yang bersih, sedangkan halaman admin berisi ringkasan harian, grafik, dan rekap bulanan yang bisa langsung diekspor.

## Cara kerja

Pengaturan perusahaan (koordinat kantor, radius, jam masuk/pulang, toleransi, hari kerja) dan data karyawan diisi langsung di Google Sheets. Saat karyawan membuka web app, browser membaca lokasi GPS dan menyalakan kamera depan. Tombol absen baru aktif setelah lokasi terbaca dan kamera siap.

Ketika tombol ditekan, foto dikompres menjadi JPEG kecil lalu dikirim ke server Apps Script bersama koordinat. Server menghitung ulang jarak ke kantor dengan rumus Haversine, menolak akurasi GPS yang buruk, mengecek hari kerja dan hari libur, lalu memakai LockService agar dua request bersamaan tidak sama-sama lolos. Status Tepat waktu, Terlambat (beserta menitnya), atau Pulang cepat ditentukan otomatis dari jam server. Foto disimpan ke folder Drive dan baris presensi ditambahkan ke sheet.

Sesi karyawan memakai token yang ditandatangani HMAC dan berlaku 30 hari; mengganti PIN otomatis membatalkan token lama. Halaman admin (?page=admin) dilindungi password dan menampilkan kehadiran per tanggal, grafik 14 hari kerja, foto selfie (diambil lewat server sehingga tetap privat), serta rekap bulanan yang menghitung alpa dari hari kerja tanpa catatan.

## Fitur

- Absen masuk & pulang dari HP lewat link web app, tanpa install aplikasi
- Validasi lokasi GPS: hanya bisa absen dalam radius kantor (rumus Haversine, dicek di server)
- Tolak absen jika akurasi GPS buruk (lebih dari 200 m)
- Foto selfie langsung dari kamera depan, dikompres otomatis lalu disimpan ke Google Drive
- Login karyawan dengan NIP + PIN, sesi tersimpan 30 hari (tidak perlu login tiap hari)
- Kunci otomatis 15 menit setelah 5x PIN salah
- Hitung terlambat otomatis dengan toleransi menit yang bisa diatur
- Deteksi pulang lebih awal dengan konfirmasi dua kali agar tidak terpencet
- Pengajuan izin dan sakit dari HP
- Riwayat presensi 31 hari untuk tiap karyawan
- Jam di aplikasi mengikuti waktu server (jam HP yang diubah tidak berpengaruh)
- Pengaturan hari kerja, jam masuk/pulang, jam buka absen, dan daftar hari libur di Google Sheets
- Halaman admin: hadir, terlambat, izin, belum absen, dan rata-rata jam datang
- Grafik kehadiran 14 hari kerja dan daftar karyawan paling sering terlambat
- Lihat foto selfie tiap absen dari halaman admin (foto tetap privat, tidak dibagikan publik)
- Rekap bulanan per karyawan: hadir, terlambat, total menit telat, pulang cepat, lupa absen pulang, izin, sakit, alpa, persentase kehadiran
- Simpan rekap ke sheet baru atau unduh CSV (Excel)
- Aman dari absen dobel berkat LockService
- Data contoh 20 karyawan + 30 hari presensi sekali jalankan fungsi
- Gratis tanpa hosting dan tanpa database server: semua data di Google Sheets milikmu sendiri

## Instalasi

**Kebutuhan:** akun Google (Gmail biasa atau Google Workspace). Tanpa hosting.

1. Buat **Google Spreadsheet** baru di https://sheets.new lalu beri nama, misal `Presensi Karyawan`.

2. Klik menu **Ekstensi → Apps Script**.

3. Di editor Apps Script:
   - Hapus isi `Code.gs`, lalu tempel isi file `Code.gs` dari ZIP.
   - Klik ikon **+** di samping *Files* → **HTML**, buat file bernama `Index`, `Admin`, dan `Css` (tanpa `.html`), lalu tempel isinya masing-masing.
   - Klik ikon roda gigi **Project Settings**, centang **Show "appsscript.json" manifest file in editor**, lalu ganti isi `appsscript.json` dengan file dari ZIP.

4. Pilih fungsi **setup** di dropdown atas lalu klik **Run**. Saat diminta, klik **Review permissions**, pilih akunmu, lalu **Advanced → Go to ... (unsafe) → Allow**. Ini normal untuk script milik sendiri.

5. Kembali ke spreadsheet. Sheet `Pengaturan`, `Karyawan`, `Presensi`, dan `Libur` sudah terbuat. Isi:
   - **lat_kantor** dan **lng_kantor**: buka Google Maps, klik kanan lokasi kantor, klik angka koordinat untuk menyalin.
   - **radius_meter**, **jam_masuk**, **jam_pulang**, **toleransi_menit**, dan **hari_kerja**.
   - **password_admin**: wajib diganti.
   - Data karyawan di sheet **Karyawan** (NIP, Nama, Jabatan, Unit, PIN, Aktif).

6. (Opsional) Jalankan fungsi **buatDataContoh** untuk mengisi 20 karyawan dan presensi 30 hari agar dashboard langsung terlihat. Lakukan di spreadsheet percobaan, bukan spreadsheet yang dipakai sungguhan.

7. Klik **Deploy → New deployment**, pilih tipe **Web app**:
   - *Execute as*: **Me**
   - *Who has access*: **Anyone**
   Klik **Deploy**, lalu salin **Web app URL**.

8. Bagikan URL tersebut ke karyawan (misal lewat grup WhatsApp). Halaman admin: tambahkan `?page=admin` di akhir URL.

**Setiap kali mengubah kode**, buka **Deploy → Manage deployments → Edit (ikon pensil) → Version: New version → Deploy** agar perubahan ikut tayang di URL yang sama.

**Catatan:** browser HP wajib mengizinkan akses lokasi dan kamera. Aplikasi Fake GPS tertentu masih bisa memalsukan lokasi; foto selfie membantu admin memverifikasi kehadiran.

## Isi file

| File | Fungsi |
|---|---|
| `Code.gs` | Seluruh logika server: setup, login, absen, izin, dashboard, rekap |
| `Index.html` | Halaman karyawan (absen dari HP) |
| `Admin.html` | Halaman admin (`?page=admin`) |
| `Css.html` | Gaya tampilan bersama |
| `appsscript.json` | Manifest: zona waktu Asia/Jakarta & pengaturan web app |

## Struktur sheet

- **Pengaturan**: kunci & nilai konfigurasi
- **Karyawan**: NIP, Nama, Jabatan, Unit, PIN, Aktif (YA/TIDAK)
- **Presensi**: semua catatan absen, izin, dan sakit
- **Libur**: tanggal (format `yyyy-MM-dd`) dan keterangan
- **Rekap yyyy-MM**: dibuat dari halaman admin

## Tips

- Ganti PIN karyawan di sheet Karyawan: sesi lama di HP karyawan tersebut otomatis keluar.
- Nonaktifkan karyawan yang resign dengan mengisi `TIDAK` di kolom Aktif (riwayat tetap tersimpan).
- Ubah zona waktu di `appsscript.json` jika kantor di WITA (`Asia/Makassar`) atau WIT (`Asia/Jayapura`).

---
Source code ini dibagikan gratis oleh **Papicode** — https://papicode.id
