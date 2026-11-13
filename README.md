# Koperasi Madrasah Nurul Falah — Sistem Digital

Aplikasi web koperasi berbasis **Google Apps Script** yang dijalankan di atas **Google Spreadsheet** sebagai backend/database. Dibangun khusus untuk Koperasi Madrasah MTs Nurul Falah dengan tagline *"Melayani Kebutuhan Madrasah dengan Amanah"*.

---

## Daftar Isi

- [Fitur Utama](#fitur-utama)
- [Teknologi](#teknologi)
- [Struktur File](#struktur-file)
- [Struktur Sheet (Database)](#struktur-sheet-database)
- [Role & Permission](#role--permission)
- [Cara Deploy](#cara-deploy)
- [Akun Default (Setelah Setup)](#akun-default-setelah-setup)
- [API Publik](#api-publik)
- [Konfigurasi Tambahan](#konfigurasi-tambahan)

---

## Fitur Utama

### Manajemen Anggota
- Pendaftaran anggota dengan verifikasi OTP via email
- Profil anggota (foto, kelas/jabatan, nomor HP)
- Status anggota: Aktif, Pending, Nonaktif, Dihapus
- Role-based access control (Super Admin, Admin, Bendahara, Operator, Siswa, Guru, Ortu/Wali, Masyarakat)

### Autentikasi & Keamanan
- Login dengan proteksi brute force (kunci 15 menit setelah 5x gagal)
- Hash password SHA-256 (legacy) dan HMAC-SHA256 + salt (baru)
- Lupa password via email (token reset 1 jam) atau OTP 6 digit (5 menit)
- Validasi kekuatan password (huruf besar, kecil, angka, karakter khusus)
- Sesi berbasis cache dengan TTL 4 jam

### Produk & Stok
- Kategori produk (Alat Tulis, Seragam & Atribut, Buku & LKS, Makanan & Minuman, Perlengkapan Ibadah, Elektronik)
- Manajemen stok dengan log perubahan stok
- Produk tersedia cicilan maupun tunai
- Notifikasi stok kritis (threshold default: 5 unit)
- Wishlist produk per anggota

### Transaksi
- Transaksi tunai dan cicilan
- Detail transaksi per item
- Riwayat transaksi per anggota

### Cicilan
- Pengajuan cicilan produk dengan tenor fleksibel
- Approval cicilan oleh Admin/Bendahara
- Pembayaran angsuran per bulan
- Dokumen pendukung (URL_Dokumen)

### Simpanan
- Pencatatan simpanan pokok dan simpanan wajib
- Riwayat setoran dan penarikan
- Tarif biaya tarik berjenjang (konfigurasi bracket persentase)

### Poin & Loyalitas
- Poin otomatis setiap transaksi (default: 1 poin per Rp 10.000)
- Poin bonus: bayar angsuran, referral, ulang tahun, simpanan 3 bulan
- 6 level loyalitas: Basic → Perunggu → Perak → Emas → Platinum → Diamond
- Pengganda poin sesuai level (1.0× — 1.5×)

### Voucher & Program Voucher
- Penukaran poin menjadi voucher diskon
- Program voucher otomatis (distribusi berdasarkan event/kriteria)
- Voucher dengan syarat ketentuan, minimal belanja, dan kategori berlaku
- Riwayat pemakaian voucher

### Laporan & Analitik
- Dashboard ringkasan: total transaksi, omzet, cicilan berjalan, anggota aktif
- Grafik omzet 12 bulan terakhir
- Analitik lanjutan (cohort, forecast stok)
- Export data dan laporan eksekutif bulanan via email

### Notifikasi
- Notifikasi in-app per anggota
- Notifikasi WhatsApp via API (provider: Fonnte)
- Pengumuman dengan target audiens (semua / role tertentu)

### Backup & Pengaturan
- Backup data ke Google Drive (maks. 8 backup tersimpan)
- Konfigurasi koperasi via sheet Pengaturan (nama, tagline, alamat, jam operasional, dsb.)
- Trigger otomatis: cek ulang tahun (poin & voucher), laporan bulanan, sinkronisasi program voucher

---

## Teknologi

| Komponen | Detail |
|---|---|
| Runtime | Google Apps Script (V8) |
| Database | Google Spreadsheet |
| Frontend | HTML Service (SPA) + Bootstrap 5 + Font Awesome |
| Autentikasi | Session token via CacheService |
| Email | GmailApp (Google Apps Script built-in) |
| WhatsApp | Fonnte API (konfigurasi token di sheet Pengaturan) |
| Backup | Google Drive (folder ID konfigurabel) |
| API Publik | REST sederhana via `doGet` dengan API key |

---

## Struktur File

```
├── 00_Entry.gs                    # Entry point (doGet, handleApiRequest, include)
├── 01_Konstanta.gs                # Konstanta global, permission matrix, level loyalitas
├── 10_Util.gs                     # Fungsi utilitas umum (format tanggal, token, dsb.)
├── 11_SheetRepo.gs                # Helper akses Spreadsheet (sheetToObjects, getSheet_, dsb.)
├── 20_Auth.gs                     # Autentikasi: login, logout, OTP, reset password
├── 21_Anggota.gs                  # CRUD anggota, profil, pendaftaran
├── 22_Produk.gs                   # CRUD produk, kategori, wishlist, stok
├── 23_Transaksi.gs                # Proses transaksi tunai & cicilan
├── 24_Cicilan.gs                  # Manajemen cicilan & angsuran
├── 25_Simpanan.gs                 # Simpanan pokok, wajib, penarikan
├── 26_Poin.gs                     # Sistem poin & level loyalitas
├── 27_Voucher.gs                  # Penukaran poin ke voucher
├── 28_ProgramVoucher.gs           # Program voucher otomatis
├── 29_Lain.gs                     # Fitur lain (pengumuman, notifikasi, backup, pengaturan)
├── 30_Laporan.gs                  # Laporan keuangan & operasional
├── 31_Analitik.gs                 # Analitik lanjutan (cohort, forecast)
├── 32_Notifikasi.gs               # Notifikasi WhatsApp & email
├── 90_Setup.gs                    # Inisialisasi semua sheet & data awal
├── 91_Triggers.gs                 # Registrasi time-based triggers
│
├── Index.html                     # Kerangka utama SPA (entry HTML)
├── styles.html                    # CSS global
├── js_core.html                   # JavaScript inti (routing, state, helper)
├── js_auth.html                   # JS modul autentikasi
├── js_produk_transaksi.html       # JS modul produk & transaksi
├── js_cicilan_simpanan.html       # JS modul cicilan & simpanan
├── js_poin_voucher.html           # JS modul poin & voucher
├── js_laporan_analitik_admin.html # JS modul laporan, analitik, & admin
│
├── view_landing.html              # Halaman landing / beranda publik
├── view_login.html                # Halaman login
├── view_register.html             # Halaman pendaftaran anggota baru
├── view_register_success.html     # Halaman konfirmasi pendaftaran berhasil
├── view_lupa_password_otp.html    # Halaman lupa password via OTP
├── view_reset_password.html       # Halaman reset password
│
├── view_dashboard.html            # View dashboard utama
├── view_dash_layout.html          # Layout sidebar & navigasi dashboard (partial)
├── view_dash_modals.html          # Kumpulan modal dialog dashboard (partial)
├── view_dash_admin_overview.html  # View overview admin
├── view_dash_member_overview.html # View overview anggota (member)
├── view_dash_analitik.html        # View analitik lanjutan
├── view_dash_anggota.html         # View manajemen anggota
├── view_dash_cicilan.html         # View manajemen cicilan
├── view_dash_katalog_admin.html   # View katalog produk (admin)
├── view_dash_keranjang.html       # View keranjang belanja
├── view_dash_laporan.html         # View laporan keuangan & operasional
├── view_dash_pengaturan.html      # View pengaturan aplikasi
├── view_dash_pengumuman.html      # View manajemen pengumuman
├── view_dash_poin.html            # View sistem poin & loyalitas
├── view_dash_profil.html          # View profil anggota
├── view_dash_roles.html           # View manajemen role & permission
├── view_dash_simpanan.html        # View manajemen simpanan
├── view_dash_transaksi.html       # View riwayat transaksi
├── view_dash_voucher.html         # View voucher & program voucher
├── view_dash_wa_ekspor.html       # View konfigurasi WhatsApp & ekspor data
└── view_dash_wishlist.html        # View wishlist produk anggota
```

---

## Struktur Sheet (Database)

| Sheet | Deskripsi |
|---|---|
| `Anggota` | Data anggota (ID, nama, email, password hash, role, status, dsb.) |
| `Produk` | Katalog produk (harga tunai, harga cicilan, stok, kategori) |
| `Kategori` | Kategori produk |
| `Transaksi` | Header transaksi |
| `Detail_Transaksi` | Baris item tiap transaksi |
| `Cicilan` | Pengajuan cicilan |
| `Simpanan` | Riwayat setoran & penarikan simpanan |
| `Poin_Anggota` | Riwayat poin per anggota |
| `Wishlist` | Wishlist produk per anggota |
| `Voucher` | Voucher yang diterbitkan |
| `Voucher_Pemakaian` | Log pemakaian voucher |
| `Katalog_Tukar_Poin` | Daftar opsi penukaran poin |
| `Program_Voucher` | Program distribusi voucher otomatis |
| `Notifikasi` | Notifikasi in-app per anggota |
| `Notif_WA` | Log pengiriman notifikasi WhatsApp |
| `Pengumuman` | Pengumuman koperasi |
| `Log_Aktivitas` | Audit log semua aksi pengguna |
| `Log_Stok` | Riwayat perubahan stok produk |
| `Pengaturan` | Konfigurasi aplikasi (key-value) |

---

## Role & Permission

| Permission | Super Admin | Admin | Bendahara | Operator |
|---|:---:|:---:|:---:|:---:|
| Kelola Anggota | ✅ | ✅ | | |
| Hapus Anggota | ✅ | | | |
| Kelola Produk | ✅ | ✅ | | |
| Approve Cicilan | ✅ | ✅ | ✅ | |
| Proses Transaksi | ✅ | ✅ | ✅ | ✅ |
| Kelola Simpanan | ✅ | ✅ | ✅ | |
| Lihat Laporan | ✅ | ✅ | ✅ | |
| Kelola Poin & Voucher | ✅ | ✅ | | |
| Lihat Analitik | ✅ | ✅ | ✅ | |
| Kirim WhatsApp | ✅ | ✅ | ✅ | |
| Export Data | ✅ | ✅ | ✅ | |
| Backup Data | ✅ | ✅ | | |
| Kelola Role | ✅ | | | |
| Kelola Pengaturan | ✅ | ✅ | | |

---

## Cara Deploy

1. Buka [Google Apps Script](https://script.google.com) dan buat project baru yang terhubung ke Google Spreadsheet koperasi.
2. Salin semua file `.gs` ke editor Apps Script (satu file per script file).
3. Salin semua file `.html` ke editor Apps Script.
4. Jalankan fungsi `setupSpreadsheet()` sekali untuk membuat seluruh sheet dan data awal.
5. Deploy sebagai **Web App**:
   - Execute as: *Me*
   - Who has access: *Anyone* (atau *Anyone within [organisasi]*)
6. Salin URL Web App dan bagikan ke anggota koperasi.

> **Catatan:** Pastikan akun Google yang digunakan memiliki akses ke Google Spreadsheet yang dimaksud. `SECRET_KEY` untuk HMAC password akan dibuat otomatis saat `setupSpreadsheet()` pertama kali dijalankan dan disimpan di Script Properties.

---

## Akun Default (Setelah Setup)

| Role | Email | Password |
|---|---|---|
| Admin | `admin@nurulfalah.sch.id` | `admin123` |
| Siswa | `siswa@nurulfalah.sch.id` | `anggota123` |
| Guru | `guru@nurulfalah.sch.id` | `anggota123` |
| Ortu/Wali | `ortu@nurulfalah.sch.id` | `anggota123` |
| Masyarakat | `umum@nurulfalah.sch.id` | `anggota123` |

> ⚠️ Segera ganti password default setelah deploy pertama.

---

## API Publik

Tersedia endpoint REST sederhana untuk membaca data produk dan kategori tanpa login.

**Base URL:** `<URL_WEB_APP>?api=true`

| Parameter | Nilai |
|---|---|
| `key` | API key (atur di sheet `Pengaturan`, kolom `api_key_publik`) |
| `resource` | `produk` atau `kategori` |

**Contoh request:**
```
GET <URL_WEB_APP>?api=true&key=YOUR_API_KEY&resource=produk
```

**Contoh respons:**
```json
{
  "success": true,
  "data": [...],
  "total": 12,
  "timestamp": "2026-11-13T00:00:00.000Z"
}
```

---

## Konfigurasi Tambahan

Semua konfigurasi dikelola melalui sheet **Pengaturan** (key-value). Konfigurasi penting:

| Key | Keterangan |
|---|---|
| `nama_koperasi` | Nama resmi koperasi |
| `wa_admin` | Nomor WhatsApp admin (format: 628xxx) |
| `wa_api_provider` | Provider WA (`fonnte`) |
| `wa_api_token` | Token API WhatsApp |
| `email_admin` | Email penerima notifikasi admin |
| `backup_folder_id` | ID folder Google Drive untuk backup |
| `api_key_publik` | API key untuk endpoint publik |
| `simpanan_pokok_default` | Nominal simpanan pokok (default: Rp 50.000) |
| `simpanan_wajib_default` | Nominal simpanan wajib (default: Rp 10.000) |
| `poin_per_10rb` | Poin yang didapat per Rp 10.000 transaksi |
| `stok_kritis_threshold` | Batas stok kritis (default: 5) |
| `auto_laporan_bulanan` | Kirim laporan eksekutif otomatis tiap tanggal 1 (`true`/`false`) |

---

## Lisensi

Dikembangkan untuk keperluan internal **Koperasi Madrasah MTs Nurul Falah**. Hak cipta dilindungi.
