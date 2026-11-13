function getImageAsBase64(tok, url) {
    try {
        cekAuth(tok);
        url = String(url || '').trim();
        if (!url) return { success: false, message: 'URL kosong.' };
        var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
        var code = resp.getResponseCode();
        if (code < 200 || code >= 300) {
            return { success: false, message: 'HTTP ' + code };
        }
        var blob  = resp.getBlob();
        var mime  = blob.getContentType() || 'image/png';
        var b64   = Utilities.base64Encode(blob.getBytes());
        return { success: true, data: 'data:' + mime + ';base64,' + b64 };
    } catch (e) {
        return { success: false, message: e.message };
    }
}
function daftarAnggota(data) {
    try {
        var email = String(data.email || '').trim().toLowerCase();
        if (!email) throw new Error('Email wajib diisi.');
        if (!data.password) throw new Error('Password wajib diisi.');
        if (data.password.length < 6) throw new Error('Password minimal 6 karakter.');
        if (!data.nama_lengkap) throw new Error('Nama lengkap wajib diisi.');
        // Validasi tambahan password
        var pwErrors = validasiPasswordLanjutan_(String(data.password || ''), String(data.nama_lengkap || ''));
        if (pwErrors.length > 0) throw new Error(pwErrors[0]);
        var role = String(data.role || '').trim();
        if (!role) throw new Error('Role wajib dipilih.');
        var noHP = normalisasiNoHP_(String(data.no_hp || ''));
        if (!noHP) throw new Error('Nomor HP wajib diisi.');
        var kelas = String(data.kelas_jabatan || '').trim();
        // Validasi kelas/jabatan wajib untuk role tertentu
        if ((role === 'Siswa' || role === 'Guru' || role === 'Ortu_Wali') && !kelas) {
            throw new Error('Kelas / Jabatan wajib diisi untuk role ' + role + '.');
        }
        var sA = getSheet_('Anggota');
        var raw = sA.getDataRange().getValues();
        var iE = raw[0].indexOf('Email');
        if (raw.slice(1).find(function (r) { return String(r[iE]).trim().toLowerCase() === email; }))
            throw new Error('Email sudah terdaftar. Silakan login atau gunakan email lain.');
        var _emailHashReg = email.replace(/[^a-z0-9]/g, '_').substring(0, 50);
        var _cacheReg = CacheService.getScriptCache();
        var _verifTokenReg = String(data.otp_verified_token || '').trim();
        var _storedVerifReg = _cacheReg.get('reg_verified_' + _emailHashReg);
        if (!_storedVerifReg || !_verifTokenReg || _storedVerifReg !== _verifTokenReg) {
            throw new Error('Email belum terverifikasi. Silakan verifikasi email Anda terlebih dahulu.');
        }
        var newId = 'ANG' + String(sA.getLastRow()).padStart(4, '0');
        var status = (role === 'Masyarakat') ? 'Aktif' : 'Pending';
        var hash = hashPassword(data.password);
        var tgl = formatTanggal();
        var barBaru = sA.getLastRow() + 1;
        sA.appendRow([newId, data.nama_lengkap, email, hash, noHP, role, kelas, status, tgl, tgl, '', '', normalisasiTglLahir_(data.tgl_lahir || ''), '', '']);
        if (noHP) simpanSebagaiTeks(sA, barBaru, 5, noHP);
        try { _cacheReg.remove('reg_verified_' + _emailHashReg); } catch (_eRmV) { }
        try {
            var emailAdmin = getEmailAdmin_();
            if (emailAdmin) kirimEmailPendaftaranBaru_(emailAdmin, data.nama_lengkap, email, role, status);
        } catch (ex) { Logger.log('Email pendaftaran baru error: ' + ex.message); }
        logAktivitas_({ id: newId, nama: data.nama_lengkap, role: role }, 'REGISTER', 'Anggota',
            'Pendaftaran baru via form publik. Status: ' + status, 'Sukses');
        if (status === 'Pending') return { success: true, pending: true, message: 'Pendaftaran berhasil! Akun akan diaktivasi Admin.' };
        try { kirimEmailSelamatDatang_(email, data.nama_lengkap); } catch (ex) { }
        var tok = buatToken();
        var sesi = { id: newId, email: email, nama: data.nama_lengkap, role: role, kelas: kelas };
        simpanSesi(tok, sesi);
        return { success: true, pending: false, message: 'Pendaftaran berhasil!', token: tok, user: sesi };
    } catch (e) { return { success: false, message: e.message }; }
}
function getSemuaAnggota(tok) {
    try {
        cekAuth(tok, ['Admin']);
        var sA = getSheet_('Anggota');
        var data = sheetToObjects(sA).filter(function (r) { return r['ID_Anggota'] && r['Status'] !== 'Dihapus'; });
        data.forEach(function (r) { delete r['Password_Hash']; delete r['Reset_Token']; delete r['Reset_Expiry']; });
        return { success: true, data: data };
    } catch (e) { return { success: false, message: e.message }; }
}
function tambahAnggotaAdmin(tok, data) {
    try {
        var sesi = cekAuth(tok, ['Admin']);
        var email = String(data.email || '').trim().toLowerCase();
        if (!email || !data.password || !data.nama_lengkap) throw new Error('Nama, email, password wajib diisi.');
        // FIX: validasi format email agar admin tidak bisa menyimpan email yang tidak valid
        if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Format email tidak valid.');
        if (data.password.length < 6) throw new Error('Password minimal 6 karakter.');
        // Validasi tambahan password
        var pwErrors = validasiPasswordLanjutan_(String(data.password || ''), String(data.nama_lengkap || ''));
        if (pwErrors.length > 0) throw new Error(pwErrors[0]);
        var sA = getSheet_('Anggota');
        var raw = sA.getDataRange().getValues();
        var iE = raw[0].indexOf('Email');
        if (raw.slice(1).find(function (r) { return String(r[iE]).trim().toLowerCase() === email; })) throw new Error('Email sudah terdaftar.');
        var newId = 'ANG' + String(sA.getLastRow()).padStart(4, '0');
        var noHP = normalisasiNoHP_(String(data.no_hp || ''));
        var barBaru = sA.getLastRow() + 1;
        var st = String(data.status || 'Aktif');
        sA.appendRow([newId, data.nama_lengkap, email, hashPassword(data.password), noHP,
            String(data.role || 'Masyarakat'), String(data.kelas_jabatan || ''), st,
            formatTanggal(), formatTanggal(), '', '', normalisasiTglLahir_(data.tgl_lahir || ''), '', '']);
        if (noHP) simpanSebagaiTeks(sA, barBaru, 5, noHP);
        if (st === 'Aktif') {
            try { kirimEmailSelamatDatang_(email, data.nama_lengkap); } catch (ex) { }
        }
        logAktivitas_(sesi, 'TAMBAH', 'Anggota', 'Tambah anggota: ' + data.nama_lengkap + ' (' + newId + ')', 'Sukses');
        return { success: true, message: 'Anggota berhasil ditambahkan.', id: newId };
    } catch (e) { return { success: false, message: e.message }; }
}
function editAnggota(tok, idAnggota, data) {
    try {
        var sesi = cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = getSheet_('Anggota');
        var raw = sA.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Anggota');
        var iSt = H.indexOf('Status');
        var iE = H.indexOf('Email');
        var iN = H.indexOf('Nama_Lengkap');
        var rowIdx = -1; var oldStatus = '';
        raw.slice(1).forEach(function (r, i) {
            if (String(r[iId]).trim() === String(idAnggota).trim()) { rowIdx = i + 2; oldStatus = String(r[iSt]).trim(); }
        });
        if (rowIdx === -1) throw new Error('Anggota tidak ditemukan.');
        var noHP = normalisasiNoHP_(String(data.no_hp || ''));
        var upd = {
            Nama_Lengkap: String(data.nama_lengkap || ''),
            Email: String(data.email || '').toLowerCase().trim(),
            No_HP: noHP,
            Role: String(data.role || ''),
            Kelas_Jabatan: String(data.kelas_jabatan || ''),
            Status: String(data.status || ''),
            Tgl_Update: formatTanggal()
        };
        H.forEach(function (h, ci) { if (upd.hasOwnProperty(h)) sA.getRange(rowIdx, ci + 1).setValue(upd[h]); });
        if (data.password_baru && data.password_baru.length >= 6) {
            // FIX: jalankan validasi kekuatan password saat admin mengganti password anggota
            var pwEditErrors = validasiPasswordLanjutan_(String(data.password_baru), String(data.nama_lengkap || upd.Nama_Lengkap || ''));
            if (pwEditErrors.length > 0) throw new Error(pwEditErrors[0]);
            sA.getRange(rowIdx, H.indexOf('Password_Hash') + 1).setValue(hashPassword(data.password_baru));
        }
        if (noHP) simpanSebagaiTeks(sA, rowIdx, H.indexOf('No_HP') + 1, noHP);
        if (oldStatus === 'Pending' && upd.Status === 'Aktif') {
            var emailMember = raw[rowIdx - 1][iE] || upd.Email;
            var namaMember = upd.Nama_Lengkap || String(raw[rowIdx - 1][iN]);
            try { kirimEmailSelamatDatang_(emailMember, namaMember); } catch (ex) { }
            try {
                tambahNotifikasiInternal_(ss, idAnggota, 'Akun Diaktifkan!',
                    'Selamat! Akun Anda telah diaktifkan. Sekarang Anda bisa login dan menikmati layanan koperasi.', 'SUKSES');
            } catch (ex) { }
            try { terbitkanVoucherEventAnggotaBaru_(ss, idAnggota, sesi); } catch (_e) { }
        }
        var aksi = upd.Status !== oldStatus ? 'AKTIFKAN' : 'EDIT';
        if (upd.Status === 'Nonaktif' && oldStatus !== 'Nonaktif') aksi = 'NONAKTIFKAN';
        logAktivitas_(sesi, aksi, 'Anggota', 'Edit anggota: ' + idAnggota + ' | Status: ' + oldStatus + '→' + upd.Status, 'Sukses');
        return { success: true, message: 'Data anggota berhasil diperbarui.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function hapusAnggota(tok, idAnggota) {
    try {
        // FIX: gunakan cekIzin('hapus_anggota') agar sesuai PERMISSION_MATRIX
        // yang hanya mengizinkan Super_Admin, bukan semua ADMIN_ROLES
        var sesi = cekIzin(tok, 'hapus_anggota');
        if (sesi.id === String(idAnggota)) throw new Error('Tidak dapat menghapus akun sendiri.');
        var sA = getSheet_('Anggota');
        var raw = sA.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Anggota');
        var rowIdx = -1;
        raw.slice(1).forEach(function (r, i) { if (String(r[iId]).trim() === String(idAnggota).trim()) rowIdx = i + 2; });
        if (rowIdx === -1) throw new Error('Anggota tidak ditemukan.');
        sA.getRange(rowIdx, H.indexOf('Status') + 1).setValue('Dihapus');
        sA.getRange(rowIdx, H.indexOf('Tgl_Update') + 1).setValue(formatTanggal());
        logAktivitas_(sesi, 'HAPUS', 'Anggota', 'Hapus anggota: ' + idAnggota, 'Sukses');
        return { success: true, message: 'Anggota berhasil dihapus.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function getProfilSaya(tok) {
    try {
        var sesi = cekAuth(tok);
        var sA = getSheet_('Anggota');
        var profil = sheetToObjects(sA).find(function (r) { return r['ID_Anggota'] === sesi.id; });
        if (!profil) throw new Error('Profil tidak ditemukan.');
        delete profil['Password_Hash']; delete profil['Reset_Token']; delete profil['Reset_Expiry'];
        profil['_editLocks'] = hitungEditLocks_(profil['Edit_Locks']);
        delete profil['Edit_Locks'];
        return { success: true, data: profil };
    } catch (e) { return { success: false, message: e.message }; }
}
function updateProfilSaya(tok, data) {
    try {
        var sesi = cekAuth(tok);
        var sA = getSheet_('Anggota');
        var raw = sA.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Anggota');
        var rowIdx = -1; var rowData = null;
        raw.slice(1).forEach(function (r, i) { if (String(r[iId]).trim() === sesi.id) { rowIdx = i + 2; rowData = r; } });
        if (rowIdx === -1) throw new Error('Akun tidak ditemukan.');
        var iNama = H.indexOf('Nama_Lengkap'), iLahir = H.indexOf('Tgl_Lahir'), iFoto = H.indexOf('Foto_Profil'), iLocks = H.indexOf('Edit_Locks');
        var now = Date.now();
        var locks = {};
        if (iLocks !== -1) { try { locks = JSON.parse(String(rowData[iLocks] || '') || '{}') || {}; } catch (e0) { locks = {}; } }
        var COOLDOWN = EDIT_COOLDOWN_HARI_;
        function cekKunci_(field, label) {
            var last = Number(locks[field] || 0);
            if (last > 0) {
                var next = last + COOLDOWN[field] * 86400000;
                if (now < next) {
                    throw new Error(label + ' hanya dapat diubah sekali setiap ' + COOLDOWN[field] +
                        ' hari. Anda dapat mengubahnya lagi pada ' + formatTanggal(new Date(next)) + '.');
                }
            }
        }
        var noHP = normalisasiNoHP_(String(data.no_hp || ''));
        var upd = { No_HP: noHP, Kelas_Jabatan: String(data.kelas_jabatan || ''), Tgl_Update: formatTanggal() };
        var locksChanged = false;
        var namaBaru = String(data.nama_lengkap || sesi.nama);
        var namaLama = String(rowData[iNama] == null ? '' : rowData[iNama]);
        if (namaBaru.trim() !== namaLama.trim()) {
            cekKunci_('nama', 'Nama Lengkap');
            upd.Nama_Lengkap = namaBaru; locks.nama = now; locksChanged = true;
        } else {
            upd.Nama_Lengkap = namaLama;
        }
        if (data.tgl_lahir !== undefined && iLahir !== -1) {
            var lahirBaru = normalisasiTglLahir_(data.tgl_lahir);
            var lahirLama = String(rowData[iLahir] == null ? '' : rowData[iLahir]).trim();
            if (lahirBaru !== lahirLama) {
                cekKunci_('lahir', 'Tanggal Lahir');
                upd.Tgl_Lahir = lahirBaru; locks.lahir = now; locksChanged = true;
            }
        }
        if (data.foto_profil !== undefined && iFoto !== -1) {
            var fotoBaru = String(data.foto_profil || '').trim();
            var fotoLama = String(rowData[iFoto] == null ? '' : rowData[iFoto]).trim();
            if (fotoBaru !== fotoLama) {
                cekKunci_('foto', 'Foto Profil');
                upd.Foto_Profil = fotoBaru; locks.foto = now; locksChanged = true;
            }
        }
        if (locksChanged && iLocks !== -1) upd.Edit_Locks = JSON.stringify(locks);
        H.forEach(function (h, ci) { if (upd.hasOwnProperty(h)) sA.getRange(rowIdx, ci + 1).setValue(upd[h]); });
        if (noHP) simpanSebagaiTeks(sA, rowIdx, H.indexOf('No_HP') + 1, noHP);
        if (upd.hasOwnProperty('Tgl_Lahir') && iLahir !== -1) {
            simpanSebagaiTeks(sA, rowIdx, iLahir + 1, upd.Tgl_Lahir);
        }
        var sesiUpd = Object.assign({}, sesi, { nama: upd.Nama_Lengkap });
        if (upd.hasOwnProperty('Foto_Profil')) sesiUpd.foto = upd.Foto_Profil;
        simpanSesi(tok, sesiUpd);
        return { success: true, message: 'Profil berhasil diperbarui.', user: sesiUpd, editLocks: hitungEditLocks_(upd.hasOwnProperty('Edit_Locks') ? upd.Edit_Locks : (iLocks !== -1 ? rowData[iLocks] : '')) };
    } catch (e) { return { success: false, message: e.message }; }
}
var EDIT_COOLDOWN_HARI_ = { nama: 30, foto: 45, lahir: 366 };
function hitungEditLocks_(locksStr) {
    var locks = {};
    try { locks = JSON.parse(String(locksStr || '') || '{}') || {}; } catch (e) { locks = {}; }
    var now = Date.now();
    var out = {};
    ['nama', 'foto', 'lahir'].forEach(function (f) {
        var hari = EDIT_COOLDOWN_HARI_[f];
        var last = Number(locks[f] || 0);
        if (last > 0) {
            var next = last + hari * 86400000;
            out[f] = { locked: now < next, nextStr: formatTanggal(new Date(next)), days: hari };
        } else {
            out[f] = { locked: false, nextStr: '', days: hari };
        }
    });
    return out;
}
function normalisasiTglLahir_(v) {
    v = String(v || '').trim();
    if (!v) return '';
    var m = v.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) return m[3] + '/' + m[2] + '/' + m[1];
    return v;
}
function normalisasiNoHP_(noHP) {
    noHP = String(noHP || '').trim();
    if (!noHP) return '';
    // Hapus karakter non-digit
    noHP = noHP.replace(/\D/g, '');
    // Jika dimulai dengan 0, ganti dengan 62
    if (noHP.startsWith('0')) {
        noHP = '62' + noHP.substring(1);
    }
    // Jika dimulai dengan +62 atau 62, pastikan formatnya benar
    if (noHP.startsWith('62')) {
        return noHP;
    }
    // Jika tidak ada kode negara, tambahkan 62
    if (noHP.length >= 10 && noHP.length <= 13) {
        return '62' + noHP;
    }
    return noHP;
}
function validasiPasswordLanjutan_(pw, nama) {
    var errors = [];
    pw = String(pw || '');
    nama = String(nama || '').toLowerCase();
    
    // 1. Tidak boleh huruf atau angka yang berulang tiga kali berdampingan
    var repeatMatch = pw.match(/(.)\1\1/i);
    if (repeatMatch) {
        errors.push('Password tidak boleh mengandung karakter berulang 3 kali berurutan (contoh: ' + repeatMatch[1] + repeatMatch[1] + repeatMatch[1] + ')');
    }
    
    // 2. Tidak boleh mengandung nama pengguna
    if (nama && pw.toLowerCase().indexOf(nama) !== -1) {
        errors.push('Password tidak boleh mengandung nama Anda');
    }
    
    // 3. Tidak boleh teks yang dikeyboard bersebelahan (keyboard sequences)
    var keyboardSequences = [
        'qwertyuiop', 'qwerty', 'werty', 'erty', 'rtyu', 'tyui', 'yuio', 'uiop',
        'asdfghjkl', 'asdfg', 'sdfg', 'dfgh', 'fghj', 'ghjk', 'hjkl',
        'zxcvbnm', 'zxcvb', 'xcvb', 'cvbn', 'vbnm',
        'qwert', 'wert', 'ert', 'rty', 'tyu', 'yui', 'uio', 'iop',
        'asdf', 'sdf', 'dfg', 'fgh', 'ghj', 'hjk', 'jkl',
        'zxcv', 'xcv', 'cvb', 'vbn', 'bnm',
        '1234567890', '1234', '2345', '3456', '4567', '5678', '6789', '7890',
        'poiuytrewq', 'lkjhgfdsa', 'mnbvcxz'
    ];
    var pwLower = pw.toLowerCase();
    for (var i = 0; i < keyboardSequences.length; i++) {
        if (pwLower.indexOf(keyboardSequences[i]) !== -1) {
            errors.push('Password tidak boleh mengandung urutan tombol keyboard (contoh: ' + keyboardSequences[i] + ')');
            break;
        }
    }
    
    return errors;
}
function ekstrakDriveFileId_(url) {
    var s = String(url || '').trim();
    if (!s) return '';
    var m = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
    if (m) return m[1];
    m = s.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
    if (m) return m[1];
    m = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
    if (m) return m[1];
    if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
    return '';
}
function uploadLogoKoperasi(tok, base64Data, fileName, mimeType) {
    try {
        cekAuth(tok, ['Admin']);
        if (!base64Data || !fileName) throw new Error('Data logo dan nama file wajib diisi.');
        var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType || 'image/png', fileName);
        if (blob.getBytes().length > 2 * 1024 * 1024) {
            throw new Error('Ukuran logo maksimal 2MB.');
        }
        // Simpan di root Drive (tidak perlu folder khusus)
        var file = DriveApp.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        var fileId = file.getId();
        var url = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w256';
        // Langsung simpan ke pengaturan
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPg = ss.getSheetByName('Pengaturan');
        if (sPg) {
            var raw = sPg.getDataRange().getValues();
            var found = false;
            for (var i = 1; i < raw.length; i++) {
                if (String(raw[i][0]).trim() === 'foto_koperasi') {
                    sPg.getRange(i + 1, 2).setValue(url);
                    found = true; break;
                }
            }
            if (!found) sPg.appendRow(['foto_koperasi', url]);
        }
        return { success: true, data: { fileId: fileId, url: url } };
    } catch (e) {
        return { success: false, message: e.message };
    }
}
function uploadFotoProfil(tok, base64Data, fileName, mimeType) {
    try {
        cekAuth(tok);
        if (!base64Data || !fileName) throw new Error('Data foto dan nama file wajib diisi.');
        var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType || 'image/jpeg', fileName);
        if (blob.getBytes().length > 5 * 1024 * 1024) {
            throw new Error('Ukuran foto maksimal 5MB.');
        }
        var folderId = getKonfigurasi_('profil_foto_folder_id');
        var file;
        if (folderId) {
            try {
                var folder = DriveApp.getFolderById(folderId);
                file = folder.createFile(blob);
            } catch (eFolder) {
                file = DriveApp.createFile(blob);
            }
        } else {
            file = DriveApp.createFile(blob);
        }
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        var fileId = file.getId();
        var url = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w400';
        return { success: true, data: { fileId: fileId, url: url } };
    } catch (e) {
        return { success: false, message: e.message };
    }
}
function testFolderDrive(tok, folderId) {
    try {
        cekAuth(tok, ['Admin']);
        folderId = String(folderId || '').trim();
        if (!folderId) throw new Error('ID folder masih kosong.');
        var folder = DriveApp.getFolderById(folderId);
        var nama = folder.getName();
        return { success: true, nama: nama, message: 'Folder ditemukan: "' + nama + '".' };
    } catch (e) {
        return { success: false, message: 'Folder tidak dapat diakses. Pastikan ID benar & folder dibagikan ke akun script. (' + e.message + ')' };
    }
}
function getDashboardStats(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = ss.getSheetByName('Anggota');
        var sPr = ss.getSheetByName('Produk');
        var sT = ss.getSheetByName('Transaksi');
        var stats = {};
        stats.totalProduk = sPr
            ? sPr.getDataRange().getValues().slice(1).filter(function (r) { return r[0] && r[10] === 'Aktif'; }).length : 0;
        // FIX: gunakan isAdminRole_() agar Super_Admin, Bendahara, dan Operator
        // juga mendapat statistik admin, bukan hanya role 'Admin' secara literal
        if (isAdminRole_(sesi.role)) {
            if (sA) {
                var rawA = sA.getDataRange().getValues();
                var HA = rawA[0];
                var iStA = HA.indexOf('Status'), iRoA = HA.indexOf('Role');
                var rows = rawA.slice(1).filter(function (r) { return r[0] && r[iStA] !== 'Dihapus'; });
                stats.totalAnggota = rows.length;
                stats.aktif = rows.filter(function (r) { return r[iStA] === 'Aktif'; }).length;
                stats.pending = rows.filter(function (r) { return r[iStA] === 'Pending'; }).length;
                stats.jSiswa = rows.filter(function (r) { return r[iRoA] === 'Siswa'; }).length;
                stats.jGuru = rows.filter(function (r) { return r[iRoA] === 'Guru'; }).length;
                var terbaru = sheetToObjects(sA)
                    .filter(function (r) { return r['ID_Anggota'] && r['Status'] !== 'Dihapus'; })
                    .slice(-5).reverse();
                terbaru.forEach(function (r) { delete r['Password_Hash']; delete r['Reset_Token']; delete r['Reset_Expiry']; });
                stats.anggotaTerbaru = terbaru;
            }
            if (sT && sT.getLastRow() > 1) {
                var rawT = sT.getDataRange().getValues();
                var HT = rawT[0];
                var iStT = HT.indexOf('Status'), iTot = HT.indexOf('Total');
                var rowsT = rawT.slice(1).filter(function (r) { return r[0]; });
                stats.totalTrx = rowsT.length;
                stats.trxSelesai = rowsT.filter(function (r) { return r[iStT] === 'Selesai'; }).length;
                stats.totalOmzet = rowsT.filter(function (r) { return r[iStT] === 'Selesai'; })
                    .reduce(function (s, r) { return s + (Number(r[iTot]) || 0); }, 0);
            } else { stats.totalTrx = 0; stats.trxSelesai = 0; stats.totalOmzet = 0; }
            var threshold = parseInt(getKonfigurasi_('stok_kritis_threshold')) || STOK_KRITIS;
            stats.jumlahStokKritis = sPr ? sheetToObjects(sPr)
                .filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif' && Number(r['Stok']) < threshold; }).length : 0;
            var sC = ss.getSheetByName('Cicilan');
            stats.jumlahCicilanPending = sC ? sheetToObjects(sC)
                .filter(function (r) { return r['ID_Cicilan'] && r['Status'] === 'Pending'; }).length : 0;
            var sAngsuran = ss.getSheetByName('Angsuran');
            stats.jumlahPembayaranPending = sAngsuran ? sheetToObjects(sAngsuran)
                .filter(function (r) { return r['ID_Angsuran'] && r['Status_Bayar'] === 'Menunggu Verifikasi'; }).length : 0;
            var sTrxPend = ss.getSheetByName('Transaksi');
            var jmlPembelianPending = sTrxPend ? sheetToObjects(sTrxPend)
                .filter(function (r) { return r['ID_Transaksi'] && String(r['Status']).trim() === 'Menunggu Konfirmasi'; }).length : 0;
            stats.jumlahPembayaranPending += jmlPembelianPending;
        } else {
            if (sT && sT.getLastRow() > 1) {
                var rawM = sT.getDataRange().getValues();
                var HM = rawM[0];
                var iAng = HM.indexOf('ID_Anggota'), iTotM = HM.indexOf('Total');
                var rowsM = rawM.slice(1).filter(function (r) { return r[0] && String(r[iAng]).trim() === sesi.id; });
                stats.totalTrxSaya = rowsM.length;
                stats.totalBelanjaQ = rowsM.reduce(function (s, r) { return s + (Number(r[iTotM]) || 0); }, 0);
            } else { stats.totalTrxSaya = 0; stats.totalBelanjaQ = 0; }
            try {
                var sPoin3 = ss.getSheetByName('Poin_Anggota');
                if (sPoin3 && sPoin3.getLastRow() > 1) {
                    var poinRows3 = sheetToObjects(sPoin3).filter(function (r) { return r['ID_Poin']; });
                    stats.saldoPoin = hitungSaldoPoin_(poinRows3, sesi.id);
                } else { stats.saldoPoin = 0; }
            } catch (exP) { stats.saldoPoin = 0; }
            try {
                var sWL3 = ss.getSheetByName('Wishlist');
                if (sWL3 && sWL3.getLastRow() > 1) {
                    var wlRows3 = sWL3.getDataRange().getValues();
                    var iIdA3 = wlRows3[0].indexOf('ID_Anggota');
                    stats.jumlahWishlist = wlRows3.slice(1).filter(function (r) { return String(r[iIdA3]).trim() === sesi.id; }).length;
                } else { stats.jumlahWishlist = 0; }
            } catch (exW) { stats.jumlahWishlist = 0; }
            try {
                var sSp3 = ss.getSheetByName('Simpanan');
                if (sSp3 && sSp3.getLastRow() > 1) {
                    var spRows3 = sheetToObjects(sSp3).filter(function (r) { return r['ID_Simpanan']; });
                    var saldoSp3 = hitungSaldoSimpanan_(spRows3, sesi.id);
                    stats.saldoSukarela = saldoSp3.sukarela || 0;
                } else { stats.saldoSukarela = 0; }
            } catch (exS) { stats.saldoSukarela = 0; }
        }
        return { success: true, data: stats };
    } catch (e) { return { success: false, message: e.message }; }
}
function getLandingData() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPg = ss.getSheetByName('Pengaturan');
        if (!sPg) throw new Error('Sheet "Pengaturan" tidak ditemukan. Jalankan setupSpreadsheet().');
        var pengaturan = {};
        sheetToObjects(sPg).forEach(function (r) { if (r['Key']) pengaturan[String(r['Key'])] = safeVal(r['Value']); });
        var sK = getSheet_('Kategori');
        var kategori = sheetToObjects(sK).filter(function (r) { return r['ID_Kategori']; })
            .sort(function (a, b) { return Number(a['Urutan']) - Number(b['Urutan']); });
        var sPr = getSheet_('Produk');
        var produk = sheetToObjects(sPr).filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif'; });
        var wlCount = {};
        var sWL = ss.getSheetByName('Wishlist');
        if (sWL && sWL.getLastRow() > 1) {
            var rawWL = sWL.getDataRange().getValues();
            var iWlP = rawWL[0].indexOf('ID_Produk');
            if (iWlP !== -1) {
                for (var w = 1; w < rawWL.length; w++) {
                    var pidWl = String(rawWL[w][iWlP] || '').trim();
                    if (pidWl) wlCount[pidWl] = (wlCount[pidWl] || 0) + 1;
                }
            }
        }
        produk.forEach(function (r) { r['Wishlist_Count'] = wlCount[String(r['ID_Produk']).trim()] || 0; });
        var pengumuman = [];
        var sPgm = ss.getSheetByName('Pengumuman');
        if (sPgm && sPgm.getLastRow() > 1) {
            var tglSkrg = formatTanggal();
            pengumuman = sheetToObjects(sPgm)
                .filter(function (r) {
                    if (!r['ID_Pengumuman']) return false;
                    if (String(r['Aktif']).trim() !== 'Ya') return false;
                    if (String(r['Audiens']).trim() === 'ANGGOTA_SAJA') return false;
                    var kdl = String(r['Tgl_Kadaluarsa'] || '').trim();
                    if (kdl && kdl < tglSkrg) return false;
                    return true;
                })
                .sort(function (a, b) {
                    var pri = { MENDESAK: 0, PENTING: 1, BIASA: 2 };
                    return (pri[a['Prioritas']] || 2) - (pri[b['Prioritas']] || 2);
                })
                .slice(0, 3);
        }
        return { success: true, data: { pengaturan, kategori, produk, pengumuman } };
    } catch (e) { return { success: false, message: e.message }; }
}
function getDataKartuAnggota(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = ss.getSheetByName('Anggota');
        if (!sA) throw new Error('Sheet Anggota tidak ditemukan.');
        var profil = sheetToObjects(sA).find(function (r) { return r['ID_Anggota'] === sesi.id; });
        if (!profil) throw new Error('Data anggota tidak ditemukan.');
        delete profil['Password_Hash']; delete profil['Reset_Token']; delete profil['Reset_Expiry'];
        try {
            var fotoUrl = String(profil['Foto_Profil'] || '').trim();
            if (fotoUrl) {
                var fid = ekstrakDriveFileId_(fotoUrl);
                if (fid) {
                    var blob = DriveApp.getFileById(fid).getBlob();
                    profil['Foto_Profil_Data'] = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
                }
            }
        } catch (eFoto) { Logger.log('getDataKartuAnggota foto error: ' + eFoto.message); }
        var pengaturan = {};
        var sPg = ss.getSheetByName('Pengaturan');
        if (sPg) sheetToObjects(sPg).forEach(function (r) { if (r['Key']) pengaturan[r['Key']] = r['Value']; });
        return { success: true, data: { profil: profil, pengaturan: pengaturan } };
    } catch (e) { return { success: false, message: e.message }; }
}
function getDaftarAdmin(tok) {
    try {
        cekIzin(tok, 'kelola_role');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = ss.getSheetByName('Anggota');
        if (!sA) throw new Error('Sheet Anggota tidak ditemukan.');
        var result = sheetToObjects(sA).filter(function (r) {
            return r['ID_Anggota'] && isAdminRole_(r['Role']);
        }).map(function (r) {
            return {
                id: r['ID_Anggota'], nama: r['Nama_Lengkap'], email: r['Email'],
                role: r['Role'], status: r['Status'], kelas: r['Kelas_Jabatan'], tgl: r['Tgl_Daftar']
            };
        });
        return { success: true, data: result };
    } catch (e) { return { success: false, message: e.message }; }
}
function ubahRoleAnggota(tok, idAnggota, roleBaru) {
    try {
        var sesi = cekIzin(tok, 'kelola_role');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = ss.getSheetByName('Anggota');
        if (!sA) throw new Error('Sheet Anggota tidak ditemukan.');
        var validRoles = ['Super_Admin', 'Admin', 'Bendahara', 'Operator', 'Siswa', 'Guru', 'Ortu_Wali', 'Masyarakat'];
        if (validRoles.indexOf(roleBaru) === -1) throw new Error('Role tidak valid: ' + roleBaru);
        if (idAnggota === sesi.id) throw new Error('Anda tidak dapat mengubah role diri sendiri.');
        var raw = sA.getDataRange().getValues();
        var H = raw[0]; var iId = H.indexOf('ID_Anggota'); var iRole = H.indexOf('Role'); var iTgl = H.indexOf('Tgl_Update');
        var rowIdx = -1; var namaLama = ''; var roleLama = '';
        raw.slice(1).forEach(function (r, i) {
            if (String(r[iId]).trim() === idAnggota) {
                rowIdx = i + 2; namaLama = String(r[H.indexOf('Nama_Lengkap')] || ''); roleLama = String(r[iRole] || '');
            }
        });
        if (rowIdx === -1) throw new Error('Anggota tidak ditemukan.');
        sA.getRange(rowIdx, iRole + 1).setValue(roleBaru);
        sA.getRange(rowIdx, iTgl + 1).setValue(formatTanggal(new Date(), false, true));
        logAktivitas_(sesi, 'UBAH_ROLE', 'Anggota',
            'Ubah role ' + namaLama + ' (' + idAnggota + '): ' + roleLama + ' → ' + roleBaru, 'Sukses');
        try {
            tambahNotifikasiInternal_(ss, idAnggota, '🔑 Role Akun Diperbarui',
                'Role akun Anda telah diubah menjadi ' + roleBaru + ' oleh Super Admin.', 'INFO');
        } catch (ex) { }
        return { success: true, message: 'Role ' + namaLama + ' berhasil diubah menjadi ' + roleBaru + '.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function getPermissionMatrix(tok) {
    try {
        var sesi = cekAuth(tok);
        return { success: true, data: PERMISSION_MATRIX, role: sesi.role, adminRoles: ADMIN_ROLES };
    } catch (e) { return { success: false, message: e.message }; }
}
function tambahAdminBaru(tok, data) {
    try {
        var sesi = cekIzin(tok, 'kelola_role');
        data.role = data.role || 'Operator';
        if (ADMIN_ROLES.indexOf(data.role) === -1) throw new Error('Role tidak valid untuk admin baru.');
        // FIX: tambahAnggota() tidak ada — fungsi yang benar adalah tambahAnggotaAdmin()
        return tambahAnggotaAdmin(tok, data);
    } catch (e) { return { success: false, message: e.message }; }
}