function setupSpreadsheet() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sP = ss.getSheetByName('Pengaturan') || ss.insertSheet('Pengaturan');
        sP.clearContents();
        sP.getRange(1, 1, 1, 2).setValues([['Key', 'Value']]);
        sP.getRange(2, 1, 14, 2).setValues([
            ['nama_koperasi', 'Koperasi Madrasah Nurul Falah'],
            ['tagline', 'Melayani Kebutuhan Madrasah dengan Amanah'],
            ['alamat', 'Jl. Madrasah No. 1, Kota Anda'],
            ['telepon', '0812-3456-7890'],
            ['email', 'koperasi@nurulfalah.sch.id'],
            ['email_admin', 'admin@nurulfalah.sch.id'],
            ['wa_admin', '6281234567890'],
            ['jam_operasional', 'Senin–Jumat: 07.30–14.00 | Sabtu: 07.30–12.00'],
            ['deskripsi', 'Koperasi resmi Madrasah Nurul Falah yang menyediakan berbagai kebutuhan dengan sistem tunai maupun cicilan yang mudah.'],
            ['visi', 'Menjadi koperasi sekolah digital yang transparan, efisien, dan terpercaya bagi seluruh warga madrasah.'],
            ['tahun_berdiri', '2020'],
            ['jumlah_anggota', '350'],
            ['stok_kritis_threshold', '5'],
            ['backup_folder_id', ''],
        ]);
        var sK = ss.getSheetByName('Kategori') || ss.insertSheet('Kategori');
        sK.clearContents();
        sK.getRange(1, 1, 1, 4).setValues([['ID_Kategori', 'Nama', 'Ikon', 'Urutan']]);
        sK.getRange(2, 1, 6, 4).setValues([
            ['KAT001', 'Alat Tulis', 'fa-pencil-alt', 1],
            ['KAT002', 'Seragam & Atribut', 'fa-tshirt', 2],
            ['KAT003', 'Buku & LKS', 'fa-book', 3],
            ['KAT004', 'Makanan & Minuman', 'fa-utensils', 4],
            ['KAT005', 'Perlengkapan Ibadah', 'fa-mosque', 5],
            ['KAT006', 'Elektronik', 'fa-laptop', 6],
        ]);
        var sPr = ss.getSheetByName('Produk') || ss.insertSheet('Produk');
        sPr.clearContents();
        sPr.getRange(1, 1, 1, 13).setValues([['ID_Produk', 'Nama', 'ID_Kategori', 'Deskripsi', 'Harga_Tunai', 'Tersedia_Cicilan', 'Harga_Cicilan_Perbulan', 'Tenor_Bulan', 'Stok', 'Gambar_URL', 'Status', 'Tgl_Dibuat', 'Opsi_Cicilan']]);
        var tgl = formatTanggal();
        var produkData = [
            ['PRD001', 'Pena Pilot BallPoint (1 pcs)', 'KAT001', 'Pena berkualitas tinggi untuk menulis.', 5000, 'Tidak', 0, 0, 200, '', 'Aktif', tgl],
            ['PRD002', 'Buku Tulis 40 Lembar Sidu', 'KAT001', 'Buku tulis kertas putih bersih.', 7500, 'Tidak', 0, 0, 300, '', 'Aktif', tgl],
            ['PRD003', 'Set Alat Geometri', 'KAT001', 'Penggaris+Busur+Jangka untuk matematika.', 25000, 'Tidak', 0, 0, 80, '', 'Aktif', tgl],
            ['PRD004', 'Seragam Putih Madrasah Lengan Panjang', 'KAT002', 'Seragam katun premium resmi madrasah.', 125000, 'Ya', 15000, 9, 50, '', 'Aktif', tgl],
            ['PRD005', 'Jilbab Seragam Putih (S/M/L)', 'KAT002', 'Jilbab resmi madrasah voile lembut.', 45000, 'Tidak', 0, 0, 100, '', 'Aktif', tgl],
            ['PRD006', 'LKS Matematika Kelas 7', 'KAT003', 'LKS kurikulum terbaru kelas 7.', 35000, 'Tidak', 0, 0, 60, '', 'Aktif', tgl],
            ['PRD007', 'Paket LKS Lengkap Kelas 8', 'KAT003', 'Semua mata pelajaran kelas 8, hemat 20%.', 180000, 'Ya', 20000, 10, 30, '', 'Aktif', tgl],
            ['PRD008', 'Nasi Kotak Makan Siang', 'KAT004', 'Menu bergizi bervariasi setiap hari.', 15000, 'Tidak', 0, 0, 999, '', 'Aktif', tgl],
            ['PRD009', 'Sajadah Motif Premium 60x120cm', 'KAT005', 'Beludru halus, cocok untuk madrasah.', 85000, 'Ya', 10000, 9, 40, '', 'Aktif', tgl],
            ['PRD010', 'Mukena Anak Motif Islami', 'KAT005', 'Katun adem, motif islami cantik.', 95000, 'Ya', 12000, 9, 35, '', 'Aktif', tgl],
            ['PRD011', 'Tablet Android 10 inch (Belajar)', 'KAT006', 'Sudah terinstall aplikasi pembelajaran.', 1500000, 'Ya', 175000, 10, 10, '', 'Aktif', tgl],
            ['PRD012', 'Earphone Anti-Noise Belajar', 'KAT006', 'Kualitas baik untuk materi audio.', 75000, 'Ya', 9000, 9, 25, '', 'Aktif', tgl],
        ];
        sPr.getRange(2, 1, produkData.length, 12).setValues(produkData);
        sPr.getRange(2, 5, produkData.length, 1).setNumberFormat('#,##0');
        sPr.getRange(2, 7, produkData.length, 1).setNumberFormat('#,##0');
        var sA = ss.getSheetByName('Anggota') || ss.insertSheet('Anggota');
        sA.clearContents();
        sA.getRange(1, 1, 1, 15).setValues([['ID_Anggota', 'Nama_Lengkap', 'Email', 'Password_Hash', 'No_HP', 'Role', 'Kelas_Jabatan', 'Status', 'Tgl_Daftar', 'Tgl_Update', 'Reset_Token', 'Reset_Expiry', 'Tgl_Lahir', 'Foto_Profil', 'Edit_Locks']]);
        var hAdmin = hashPassword('admin123');
        var hAnggota = hashPassword('anggota123');
        var aData = [
            ['ANG0001', 'Administrator', 'admin@nurulfalah.sch.id', hAdmin, '0811111111', 'Admin', 'Admin Koperasi', 'Aktif', tgl, tgl, '', '', '', '', ''],
            ['ANG0002', 'Ahmad Fauzi', 'siswa@nurulfalah.sch.id', hAnggota, '0822222222', 'Siswa', 'Kelas 8A', 'Aktif', tgl, tgl, '', '', '', '', ''],
            ['ANG0003', 'Ibu Sari', 'guru@nurulfalah.sch.id', hAnggota, '0833333333', 'Guru', 'Guru Matematika', 'Aktif', tgl, tgl, '', '', '', '', ''],
            ['ANG0004', 'Pak Budiman', 'ortu@nurulfalah.sch.id', hAnggota, '0844444444', 'Ortu_Wali', 'Wali Kelas 7B', 'Aktif', tgl, tgl, '', '', '', '', ''],
            ['ANG0005', 'Hendra Wijaya', 'umum@nurulfalah.sch.id', hAnggota, '0855555555', 'Masyarakat', 'Warga sekitar madrasah', 'Aktif', tgl, tgl, '', '', '', '', ''],
            ['ANG0006', 'Putri Laila', 'pending@nurulfalah.sch.id', hAnggota, '0866666666', 'Siswa', 'Kelas 9B', 'Pending', tgl, tgl, '', '', '', '', ''],
        ];
        sA.getRange(2, 1, aData.length, 15).setValues(aData);
        sA.getRange(2, 5, aData.length, 1).setNumberFormat('@STRING@');
        setupFase1(ss);
        setupFase2(ss);
        setupFase3(ss);
        setupFase4(ss);
        setupFase5_TukarPoin_(ss);
        setupFase6_Loyalitas_(ss);
        setupFase7_Voucher_(ss);
        // Inisialisasi SECRET_KEY untuk HMAC password hash jika belum ada
        var props = PropertiesService.getScriptProperties();
        if (!props.getProperty('SECRET_KEY')) {
            var sk = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
            props.setProperty('SECRET_KEY', sk);
            Logger.log('SECRET_KEY berhasil dibuat dan disimpan ke Script Properties.');
        }
        Logger.log('Setup v3.0 berhasil!');
        return { success: true, message: 'Setup v3.0 berhasil!\nAdmin: admin@nurulfalah.sch.id / admin123\nAnggota: siswa@nurulfalah.sch.id / anggota123' };
    } catch (e) {
        Logger.log('Error setup: ' + e.message);
        return { success: false, message: e.message };
    }
}
function setupFase1(ssParam) {
    try {
        var ss = ssParam || SpreadsheetApp.getActiveSpreadsheet();
        var sLA = ss.getSheetByName('Log_Aktivitas') || ss.insertSheet('Log_Aktivitas');
        if (sLA.getLastRow() === 0 || sLA.getRange(1, 1).getValue() !== 'Waktu') {
            sLA.clearContents();
            sLA.getRange(1, 1, 1, 8).setValues([['Waktu', 'ID_Anggota', 'Nama_Anggota', 'Role', 'Aksi', 'Modul', 'Detail', 'Status']]);
        }
        var sLS = ss.getSheetByName('Log_Stok') || ss.insertSheet('Log_Stok');
        if (sLS.getLastRow() === 0 || sLS.getRange(1, 1).getValue() !== 'Tgl') {
            sLS.clearContents();
            sLS.getRange(1, 1, 1, 10).setValues([['Tgl', 'ID_Produk', 'Nama_Produk', 'Jenis_Perubahan', 'Stok_Sebelum', 'Jumlah_Perubahan', 'Stok_Sesudah', 'ID_Referensi', 'Keterangan', 'Oleh']]);
        }
        var sN = ss.getSheetByName('Notifikasi') || ss.insertSheet('Notifikasi');
        if (sN.getLastRow() === 0 || sN.getRange(1, 1).getValue() !== 'ID_Notif') {
            sN.clearContents();
            sN.getRange(1, 1, 1, 8).setValues([['ID_Notif', 'ID_Anggota', 'Judul', 'Pesan', 'Tipe', 'Dibaca', 'Tgl_Buat', 'Tgl_Baca']]);
        }
        var sPg2 = ss.getSheetByName('Pengumuman') || ss.insertSheet('Pengumuman');
        if (sPg2.getLastRow() === 0 || sPg2.getRange(1, 1).getValue() !== 'ID_Pengumuman') {
            sPg2.clearContents();
            sPg2.getRange(1, 1, 1, 9).setValues([['ID_Pengumuman', 'Judul', 'Konten', 'Penulis', 'Tgl_Posting', 'Tgl_Kadaluarsa', 'Prioritas', 'Aktif', 'Audiens']]);
            var tgl0 = formatTanggal();
            sPg2.getRange(2, 1, 2, 9).setValues([
                ['PGM001', 'Selamat Datang di Koperasi Digital NF', 'Koperasi Madrasah Nurul Falah kini hadir dalam versi digital. Nikmati kemudahan belanja dan cicilan dari smartphone Anda!', 'Administrator', tgl0, '', 'PENTING', 'Ya', 'SEMUA'],
                ['PGM002', 'Jam Operasional Koperasi', 'Koperasi melayani anggota setiap Senin–Jumat pukul 07.30–14.00 dan Sabtu pukul 07.30–12.00.', 'Administrator', tgl0, '', 'BIASA', 'Ya', 'SEMUA'],
            ]);
        }
        var sAnggota = ss.getSheetByName('Anggota');
        if (sAnggota) {
            var headA = sAnggota.getRange(1, 1, 1, sAnggota.getLastColumn()).getValues()[0];
            if (headA.indexOf('Reset_Expiry') === -1) {
                var nextCol = sAnggota.getLastColumn() + 1;
                sAnggota.getRange(1, nextCol).setValue('Reset_Expiry');
            }
            ['Tgl_Lahir', 'Foto_Profil', 'Edit_Locks'].forEach(function (kol) {
                var hCur = sAnggota.getRange(1, 1, 1, sAnggota.getLastColumn()).getValues()[0];
                if (hCur.indexOf(kol) === -1) {
                    sAnggota.getRange(1, sAnggota.getLastColumn() + 1).setValue(kol);
                }
            });
        }
        Logger.log('setupFase1 selesai.');
        return { success: true, message: 'Sheet Fase 1 berhasil dibuat/diperbarui.' };
    } catch (e) {
        Logger.log('setupFase1 error: ' + e.message);
        return { success: false, message: e.message };
    }
}
function setupFase2(ssParam) {
    try {
        var ss = ssParam || SpreadsheetApp.getActiveSpreadsheet();
        var sSp = ss.getSheetByName('Simpanan') || ss.insertSheet('Simpanan');
        if (sSp.getLastRow() === 0 || sSp.getRange(1, 1).getValue() !== 'ID_Simpanan') {
            sSp.clearContents();
            sSp.getRange(1, 1, 1, 8).setValues([['ID_Simpanan', 'ID_Anggota', 'Nama_Anggota', 'Jenis', 'Jumlah', 'Keterangan', 'Tgl', 'Oleh']]);
        }
        var sCic = ss.getSheetByName('Cicilan');
        if (sCic && sCic.getLastRow() >= 1) {
            var headC = sCic.getRange(1, 1, 1, sCic.getLastColumn()).getValues()[0];
            if (headC.indexOf('URL_Dokumen') === -1) {
                sCic.getRange(1, sCic.getLastColumn() + 1).setValue('URL_Dokumen');
            }
        }
        var sPg = ss.getSheetByName('Pengaturan');
        if (sPg) {
            var rawPg = sPg.getDataRange().getValues();
            var existKeys = rawPg.slice(1).map(function (r) { return String(r[0] || '').trim(); });
            var newKeys = [
                ['simpanan_pokok_default', '50000'],
                ['simpanan_wajib_default', '10000'],
                ['wa_admin', '6281234567890'],
                ['foto_koperasi', ''],
                ['profil_foto_folder_id', ''],
                ['biaya_tarik_brackets', '[{"maks":500000,"persen":2},{"maks":1000000,"persen":2.25},{"maks":2000000,"persen":2.5},{"maks":3500000,"persen":3},{"maks":5000000,"persen":4.5},{"maks":10000000,"persen":5},{"maks":null,"persen":6.75}]'],
            ];
            newKeys.forEach(function (kv) {
                if (existKeys.indexOf(kv[0]) === -1) { sPg.appendRow(kv); }
            });
        }
        Logger.log('setupFase2 selesai.');
        return { success: true, message: 'Sheet & kolom Fase 2 berhasil dibuat/diperbarui.' };
    } catch (e) {
        Logger.log('setupFase2 error: ' + e.message);
        return { success: false, message: e.message };
    }
}
function setupFase3(ssParam) {
    try {
        var ss = ssParam || SpreadsheetApp.getActiveSpreadsheet();
        var sPoin = ss.getSheetByName('Poin_Anggota') || ss.insertSheet('Poin_Anggota');
        if (sPoin.getLastRow() === 0 || sPoin.getRange(1, 1).getValue() !== 'ID_Poin') {
            sPoin.clearContents();
            sPoin.getRange(1, 1, 1, 8).setValues([['ID_Poin', 'ID_Anggota', 'Nama_Anggota', 'Tipe', 'Jumlah', 'Keterangan', 'Tgl', 'Oleh']]);
        }
        var sWL = ss.getSheetByName('Wishlist') || ss.insertSheet('Wishlist');
        if (sWL.getLastRow() === 0 || sWL.getRange(1, 1).getValue() !== 'ID_Anggota') {
            sWL.clearContents();
            sWL.getRange(1, 1, 1, 3).setValues([['ID_Anggota', 'ID_Produk', 'Tgl_Tambah']]);
        }
        var sVc = ss.getSheetByName('Voucher') || ss.insertSheet('Voucher');
        if (sVc.getLastRow() === 0 || sVc.getRange(1, 1).getValue() !== 'Kode_Voucher') {
            sVc.clearContents();
            sVc.getRange(1, 1, 1, 12).setValues([[
                'Kode_Voucher', 'ID_Anggota', 'Nama_Anggota', 'Tipe', 'Nilai_Diskon',
                'Poin_Ditukar', 'Status', 'Tgl_Dibuat', 'Tgl_Expired',
                'ID_Transaksi_Pakai', 'Tgl_Pakai', 'Keterangan'
            ]]);
        }
        var sPg = ss.getSheetByName('Pengaturan');
        if (sPg) {
            var rawPg = sPg.getDataRange().getValues();
            var existKeys = rawPg.slice(1).map(function (r) { return String(r[0] || '').trim(); });
            var newKeys = [
                ['poin_per_10rb', '1'],
                ['poin_bayar_angsuran', '5'],
                ['poin_referral', '50'],
                ['poin_ultah', '20'],
                ['poin_simpanan_3bln', '15'],
                ['tukar_50poin_diskon', '5000'],
                ['tukar_100poin_diskon', '12000'],
                ['tukar_200poin_diskon', '25000'],
                ['tukar_500poin_diskon', '50000'],
                ['voucher_expired_hari', '90'],
                ['dark_mode_default', 'false'],
            ];
            newKeys.forEach(function (kv) {
                if (existKeys.indexOf(kv[0]) === -1) sPg.appendRow(kv);
            });
        }
        var triggers = ScriptApp.getProjectTriggers();
        var adaUltah = triggers.some(function (t) { return t.getHandlerFunction() === 'cekPoinUlangTahun'; });
        if (!adaUltah) {
            ScriptApp.newTrigger('cekPoinUlangTahun').timeBased().everyDays(1).atHour(7).create();
        }
        Logger.log('setupFase3 selesai.');
        return { success: true, message: 'Sheet & konfigurasi Fase 3 berhasil dibuat/diperbarui.' };
    } catch (e) {
        Logger.log('setupFase3 error: ' + e.message);
        return { success: false, message: e.message };
    }
}
function setupFase4(ssParam) {
    try {
        var ss = ssParam || SpreadsheetApp.getActiveSpreadsheet();
        var sPg = ss.getSheetByName('Pengaturan');
        if (sPg) {
            var existKeys = sPg.getDataRange().getValues().slice(1).map(function (r) { return String(r[0] || '').trim(); });
            var newKeys = [
                ['wa_api_provider', 'fonnte'],
                ['wa_api_token', ''],
                ['laporan_eksekutif_email', ''],
                ['auto_laporan_bulanan', 'false'],
                ['cohort_bulan_max', '6'],
                ['stok_forecast_bulan', '3'],
            ];
            newKeys.forEach(function (kv) { if (existKeys.indexOf(kv[0]) === -1) sPg.appendRow(kv); });
        }
        var sWA = ss.getSheetByName('Notif_WA') || ss.insertSheet('Notif_WA');
        if (sWA.getLastRow() === 0 || sWA.getRange(1, 1).getValue() !== 'ID_Notif') {
            sWA.clearContents();
            sWA.getRange(1, 1, 1, 7).setValues([['ID_Notif', 'No_HP', 'Pesan', 'Status', 'Tgl', 'ID_Referensi', 'Keterangan']]);
        }
        var triggers = ScriptApp.getProjectTriggers();
        var adaEks = triggers.some(function (t) { return t.getHandlerFunction() === 'kirimLaporanEksekutif'; });
        if (!adaEks) {
            ScriptApp.newTrigger('kirimLaporanEksekutif').timeBased().onMonthDay(1).atHour(6).create();
        }
        Logger.log('setupFase4 selesai.');
        return { success: true, message: 'Fase 4 berhasil diinisialisasi.' };
    } catch (e) {
        Logger.log('setupFase4 error: ' + e.message);
        return { success: false, message: e.message };
    }
}
function setupFase5_TukarPoin_(ssParam) {
    try {
        var ss = ssParam || SpreadsheetApp.getActiveSpreadsheet();
        try {
            var HEADER_KATALOG_TUKAR_POIN = [
                'ID_Katalog', 'Nama', 'Jenis_Penukaran', 'Poin_Dibutuhkan', 'Nilai',
                'Masa_Berlaku_Hari', 'Syarat_Ketentuan', 'Status_Item', 'Tgl_Dibuat',
                'Tgl_Update', 'Dibuat_Oleh', 'Min_Belanja', 'Kategori_Berlaku'
            ];
            var sKtp = ss.getSheetByName('Katalog_Tukar_Poin') || ss.insertSheet('Katalog_Tukar_Poin');
            if (sKtp.getLastRow() === 0 || sKtp.getRange(1, 1).getValue() !== 'ID_Katalog') {
                sKtp.getRange(1, 1, 1, HEADER_KATALOG_TUKAR_POIN.length)
                    .setValues([HEADER_KATALOG_TUKAR_POIN]);
            }
        } catch (e1) {
            throw new Error('Gagal menyiapkan sheet Katalog_Tukar_Poin: ' + e1.message);
        }
        try {
            var sVc = ss.getSheetByName('Voucher');
            if (sVc) {
                var lastCol = sVc.getLastColumn();
                var headersVc = sVc.getRange(1, 1, 1, lastCol).getValues()[0]
                    .map(function (h) { return String(h).trim(); });
                if (headersVc.indexOf('Syarat_Ketentuan') === -1) {
                    var nextCol = lastCol + 1;
                    sVc.getRange(1, nextCol).setValue('Syarat_Ketentuan');
                }
            }
        } catch (e2) {
            throw new Error('Gagal menambah kolom Syarat_Ketentuan di sheet Voucher: ' + e2.message);
        }
        Logger.log('setupFase5_TukarPoin_ selesai.');
        return { success: true, message: 'Fase 5 (Tukar Poin) berhasil diinisialisasi.' };
    } catch (e) {
        Logger.log('setupFase5_TukarPoin_ error: ' + e.message);
        throw e;
    }
}
function setupFase6_Loyalitas_(ssParam) {
    try {
        var ss = ssParam || SpreadsheetApp.getActiveSpreadsheet();
        var sPg;
        try {
            sPg = ss.getSheetByName('Pengaturan');
            if (!sPg) {
                throw new Error('Sheet "Pengaturan" tidak ditemukan. Jalankan setupSpreadsheet() terlebih dahulu.');
            }
        } catch (e1) {
            throw new Error('Gagal mengakses sheet Pengaturan: ' + e1.message);
        }
        try {
            var lastRow = sPg.getLastRow();
            var sudahAda = false;
            if (lastRow >= 2) {
                var existKeys = sPg.getRange(2, 1, lastRow - 1, 1).getValues();
                for (var i = 0; i < existKeys.length; i++) {
                    if (String(existKeys[i][0] || '').trim() === 'rupiah_per_poin_dasar') {
                        sudahAda = true;
                        break;
                    }
                }
            }
            if (!sudahAda) {
                sPg.appendRow(['rupiah_per_poin_dasar', '10000']);
            }
        } catch (e2) {
            throw new Error('Gagal menambah konfigurasi rupiah_per_poin_dasar: ' + e2.message);
        }
        Logger.log('setupFase6_Loyalitas_ selesai.');
        return { success: true, message: 'Fase 6 (Level Loyalitas) berhasil diinisialisasi.' };
    } catch (e) {
        Logger.log('setupFase6_Loyalitas_ error: ' + e.message);
        throw e;
    }
}
function setupFase7_Voucher_(ssParam) {
    try {
        var ss = ssParam || SpreadsheetApp.getActiveSpreadsheet();
        try {
            var HEADER_PROGRAM_VOUCHER = [
                'ID_Program', 'Nama_Program', 'Mekanisme_Distribusi', 'Jenis_Voucher',
                'Nilai_Diskon', 'Masa_Berlaku_Hari', 'Syarat_Ketentuan', 'Kriteria_Role',
                'Kuota_Program', 'Kuota_Per_Anggota', 'Voucher_Diterbitkan',
                'Tgl_Mulai', 'Tgl_Selesai', 'Event_Pemicu', 'Status_Program',
                'Tgl_Dibuat', 'Tgl_Update', 'Dibuat_Oleh', 'Min_Belanja', 'Kategori_Berlaku'
            ];
            var sPv = ss.getSheetByName('Program_Voucher') || ss.insertSheet('Program_Voucher');
            if (sPv.getLastRow() === 0 || sPv.getRange(1, 1).getValue() !== 'ID_Program') {
                sPv.getRange(1, 1, 1, HEADER_PROGRAM_VOUCHER.length)
                    .setValues([HEADER_PROGRAM_VOUCHER]);
            }
        } catch (e1) {
            throw new Error('Gagal menyiapkan sheet Program_Voucher: ' + e1.message);
        }
        try {
            var sVc = ss.getSheetByName('Voucher');
            if (sVc) {
                var lastColVc = sVc.getLastColumn();
                var headersVc = sVc.getRange(1, 1, 1, lastColVc).getValues()[0]
                    .map(function (h) { return String(h).trim(); });
                if (headersVc.indexOf('Sumber_Penerbitan') === -1) {
                    var nextColVc = lastColVc + 1;
                    sVc.getRange(1, nextColVc).setValue('Sumber_Penerbitan');
                }
            }
        } catch (e2) {
            throw new Error('Gagal menambah kolom Sumber_Penerbitan di sheet Voucher: ' + e2.message);
        }
        try {
            var sVc2 = ss.getSheetByName('Voucher');
            if (sVc2) {
                var lastCol2 = sVc2.getLastColumn();
                var headersVc2 = sVc2.getRange(1, 1, 1, lastCol2).getValues()[0]
                    .map(function (h) { return String(h).trim(); });
                var KOLOM_BERSAMA = ['Kuota_Total', 'Kuota_Per_Anggota', 'Pemakaian'];
                for (var ci = 0; ci < KOLOM_BERSAMA.length; ci++) {
                    var nm = KOLOM_BERSAMA[ci];
                    if (headersVc2.indexOf(nm) === -1) {
                        var nextC = sVc2.getLastColumn() + 1;
                        sVc2.getRange(1, nextC).setValue(nm);
                    }
                }
            }
        } catch (e2b) {
            throw new Error('Gagal menambah kolom voucher bersama (Kuota_Total/Kuota_Per_Anggota/Pemakaian) di sheet Voucher: ' + e2b.message);
        }
        try {
            var HEADER_VC_PAKAI = [
                'ID_Pemakaian', 'Kode_Voucher', 'ID_Anggota', 'ID_Transaksi', 'Tgl_Pakai'
            ];
            var sVcPakai = ss.getSheetByName('Voucher_Pemakaian') ||
                ss.insertSheet('Voucher_Pemakaian');
            if (sVcPakai.getLastRow() === 0 ||
                sVcPakai.getRange(1, 1).getValue() !== 'ID_Pemakaian') {
                sVcPakai.getRange(1, 1, 1, HEADER_VC_PAKAI.length)
                    .setValues([HEADER_VC_PAKAI]);
            }
        } catch (e2c) {
            throw new Error('Gagal menyiapkan sheet Voucher_Pemakaian: ' + e2c.message);
        }
        try {
            setupMigrasiVoucher_(ss);
        } catch (e2d) {
            throw new Error('Gagal migrasi kolom S&K voucher (Min_Belanja/Kategori_Berlaku): ' + e2d.message);
        }
        try {
            var triggers3 = ScriptApp.getProjectTriggers();
            var adaUltahVc = triggers3.some(function (t) {
                return t.getHandlerFunction() === 'cekUlangTahunVoucher';
            });
            if (!adaUltahVc) {
                ScriptApp.newTrigger('cekUlangTahunVoucher')
                    .timeBased().everyDays(1).atHour(7)
                    .inTimezone('Asia/Jakarta').create();
            }
        } catch (e3) {
            Logger.log('setupFase7_Voucher_ warn (trigger cekUlangTahunVoucher): ' + e3.message);
        }
        try {
            var triggers4 = ScriptApp.getProjectTriggers();
            var adaSinkron = triggers4.some(function (t) {
                return t.getHandlerFunction() === 'sinkronkanStatusProgramSelesai_';
            });
            if (!adaSinkron) {
                ScriptApp.newTrigger('sinkronkanStatusProgramSelesai_')
                    .timeBased().everyDays(1).atHour(0)
                    .inTimezone('Asia/Jakarta').create();
            }
        } catch (e4) {
            Logger.log('setupFase7_Voucher_ warn (trigger sinkronkanStatusProgramSelesai_): ' + e4.message);
        }
        Logger.log('setupFase7_Voucher_ selesai.');
        return { success: true, message: 'Fase 7 (Manajemen Voucher) berhasil diinisialisasi.' };
    } catch (e) {
        Logger.log('setupFase7_Voucher_ error: ' + e.message);
        throw e;
    }
}
function setupMigrasiVoucher_(ssParam) {
    var ss = ssParam || SpreadsheetApp.getActiveSpreadsheet();
    var SHEETS_TARGET = ['Voucher', 'Program_Voucher'];
    var KOLOM_BARU = [
        { nama: 'Min_Belanja', defaultVal: 0 },
        { nama: 'Kategori_Berlaku', defaultVal: 'SEMUA' }
    ];
    var rincian = [];
    for (var si = 0; si < SHEETS_TARGET.length; si++) {
        var namaSheet = SHEETS_TARGET[si];
        var sheet = ss.getSheetByName(namaSheet);
        if (!sheet) {
            Logger.log('setupMigrasiVoucher_: sheet ' + namaSheet + ' belum ada, dilewati.');
            continue;
        }
        for (var ki = 0; ki < KOLOM_BARU.length; ki++) {
            var kol = KOLOM_BARU[ki];
            var lastCol = sheet.getLastColumn();
            var headers = lastCol >= 1
                ? sheet.getRange(1, 1, 1, lastCol).getValues()[0]
                    .map(function (h) { return String(h).trim(); })
                : [];
            if (headers.indexOf(kol.nama) !== -1) {
                rincian.push({
                    sheet: namaSheet, kolom: kol.nama,
                    ditambahkan: false, barisDataDiisi: 0
                });
                continue;
            }
            var nextCol = (lastCol || 0) + 1;
            sheet.getRange(1, nextCol).setValue(kol.nama);
            var lastRow = sheet.getLastRow();
            var jumlahBarisData = lastRow > 1 ? (lastRow - 1) : 0;
            if (jumlahBarisData > 0) {
                var nilaiDefault = [];
                for (var r = 0; r < jumlahBarisData; r++) {
                    nilaiDefault.push([kol.defaultVal]);
                }
                sheet.getRange(2, nextCol, jumlahBarisData, 1).setValues(nilaiDefault);
            }
            rincian.push({
                sheet: namaSheet, kolom: kol.nama,
                ditambahkan: true, barisDataDiisi: jumlahBarisData
            });
        }
    }
    var ringkasan = rincian.map(function (r) {
        return r.sheet + '.' + r.kolom + (r.ditambahkan
            ? ' DITAMBAHKAN (backfill ' + r.barisDataDiisi + ' baris)'
            : ' SUDAH ADA (skip)');
    }).join('; ');
    Logger.log('setupMigrasiVoucher_ selesai. ' + (ringkasan || 'tidak ada perubahan.'));
    return {
        success: true,
        message: 'Migrasi kolom S&K voucher selesai.',
        rincian: rincian
    };
}
