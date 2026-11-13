function tambahNotifikasiInternal_(ss, idAnggota, judul, pesan, tipe) {
    try {
        var sN = ss.getSheetByName('Notifikasi');
        if (!sN) return;
        var newId = 'NTF' + String(Date.now()).slice(-8);
        sN.appendRow([
            newId, String(idAnggota || ''), String(judul || ''), String(pesan || ''),
            String(tipe || 'INFO'), 'Tidak', formatTanggal(new Date(), false, true), ''
        ]);
    } catch (e) { Logger.log('tambahNotifikasiInternal_ error: ' + e.message); }
}
function getPengumumanAnggota(tok) {
    try {
        cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPgm = ss.getSheetByName('Pengumuman');
        if (!sPgm || sPgm.getLastRow() <= 1) return { success: true, data: [] };
        var tglSkrg = formatTanggal();
        var data = sheetToObjects(sPgm)
            .filter(function (r) {
                if (!r['ID_Pengumuman']) return false;
                if (String(r['Aktif']).trim() !== 'Ya') return false;
                var kdl = String(r['Tgl_Kadaluarsa'] || '').trim();
                if (kdl && kdl < tglSkrg) return false;
                return true;
            })
            .sort(function (a, b) { var pri = { MENDESAK: 0, PENTING: 1, BIASA: 2 }; return (pri[a['Prioritas']] || 2) - (pri[b['Prioritas']] || 2); });
        return { success: true, data: data };
    } catch (e) { return { success: false, message: e.message }; }
}
function getPengumumanAdmin(tok) {
    try {
        cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPgm = ss.getSheetByName('Pengumuman');
        if (!sPgm || sPgm.getLastRow() <= 1) return { success: true, data: [] };
        var data = sheetToObjects(sPgm)
            .filter(function (r) { return r['ID_Pengumuman']; })
            .sort(function (a, b) { var pri = { MENDESAK: 0, PENTING: 1, BIASA: 2 }; return (pri[a['Prioritas']] || 2) - (pri[b['Prioritas']] || 2); });
        return { success: true, data: data };
    } catch (e) { return { success: false, message: e.message }; }
}
function tambahPengumuman(tok, data) {
    try {
        var sesi = cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPgm = ss.getSheetByName('Pengumuman');
        if (!sPgm) throw new Error('Sheet "Pengumuman" tidak ditemukan. Jalankan setupFase1().');
        var raw = sPgm.getDataRange().getValues();
        var ids = raw.slice(1).map(function (r) { return String(r[0] || ''); })
            .filter(function (id) { return /^PGM\d+$/.test(id); })
            .map(function (id) { return parseInt(id.replace('PGM', ''), 10); });
        var max = ids.length ? Math.max.apply(null, ids) : 0;
        var newId = 'PGM' + String(max + 1).padStart(3, '0');
        sPgm.appendRow([newId, String(data.judul || ''), String(data.konten || ''), sesi.nama,
            formatTanggal(), String(data.tgl_kadaluarsa || ''), String(data.prioritas || 'BIASA'),
            String(data.aktif || 'Ya'), String(data.audiens || 'SEMUA')]);
        logAktivitas_(sesi, 'TAMBAH', 'Pengumuman', 'Tambah pengumuman: ' + String(data.judul || '') + ' (' + newId + ')', 'Sukses');
        return { success: true, message: 'Pengumuman berhasil ditambahkan.', id: newId };
    } catch (e) { return { success: false, message: e.message }; }
}
function editPengumuman(tok, idPengumuman, data) {
    try {
        var sesi = cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPgm = ss.getSheetByName('Pengumuman');
        if (!sPgm) throw new Error('Sheet "Pengumuman" tidak ditemukan.');
        var raw = sPgm.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Pengumuman');
        var rowIdx = -1;
        raw.slice(1).forEach(function (r, i) { if (String(r[iId]).trim() === idPengumuman) rowIdx = i + 2; });
        if (rowIdx === -1) throw new Error('Pengumuman tidak ditemukan.');
        var upd = {
            Judul: String(data.judul || ''),
            Konten: String(data.konten || ''),
            Tgl_Kadaluarsa: String(data.tgl_kadaluarsa || ''),
            Prioritas: String(data.prioritas || 'BIASA'),
            Aktif: String(data.aktif || 'Ya'),
            Audiens: String(data.audiens || 'SEMUA'),
        };
        H.forEach(function (h, ci) { if (upd.hasOwnProperty(h)) sPgm.getRange(rowIdx, ci + 1).setValue(upd[h]); });
        logAktivitas_(sesi, 'EDIT', 'Pengumuman', 'Edit pengumuman: ' + idPengumuman, 'Sukses');
        return { success: true, message: 'Pengumuman berhasil diperbarui.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function hapusPengumuman(tok, idPengumuman) {
    try {
        var sesi = cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPgm = ss.getSheetByName('Pengumuman');
        if (!sPgm) throw new Error('Sheet "Pengumuman" tidak ditemukan.');
        var raw = sPgm.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Pengumuman'), iAk = H.indexOf('Aktif');
        var rowIdx = -1;
        raw.slice(1).forEach(function (r, i) { if (String(r[iId]).trim() === idPengumuman) rowIdx = i + 2; });
        if (rowIdx === -1) throw new Error('Pengumuman tidak ditemukan.');
        sPgm.getRange(rowIdx, iAk + 1).setValue('Tidak');
        logAktivitas_(sesi, 'HAPUS', 'Pengumuman', 'Nonaktifkan pengumuman: ' + idPengumuman, 'Sukses');
        return { success: true, message: 'Pengumuman berhasil dinonaktifkan.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function getNotifikasiku(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sN = ss.getSheetByName('Notifikasi');
        if (!sN || sN.getLastRow() <= 1) return { success: true, data: [], unread: 0 };
        var semua = sheetToObjects(sN)
            .filter(function (r) { return r['ID_Notif'] && r['ID_Anggota'] === sesi.id; })
            .reverse()
            .slice(0, 20);
        var unread = semua.filter(function (r) { return String(r['Dibaca'] || '').trim() !== 'Ya'; }).length;
        return { success: true, data: semua.slice(0, 10), unread: unread };
    } catch (e) { return { success: false, message: e.message }; }
}
function tandaiBacaNotifikasi(tok, idNotif) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sN = ss.getSheetByName('Notifikasi');
        if (!sN) return { success: true };
        var raw = sN.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Notif'), iDb = H.indexOf('Dibaca'), iTB = H.indexOf('Tgl_Baca'), iAngg = H.indexOf('ID_Anggota');
        for (var i = 1; i < raw.length; i++) {
            if (String(raw[i][iId]).trim() === idNotif && String(raw[i][iAngg]).trim() === sesi.id) {
                sN.getRange(i + 1, iDb + 1).setValue('Ya');
                sN.getRange(i + 1, iTB + 1).setValue(formatTanggal(new Date(), false, true));
                break;
            }
        }
        return { success: true };
    } catch (e) { return { success: false, message: e.message }; }
}
function tandaiSemuaBacaNotifikasi(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sN = ss.getSheetByName('Notifikasi');
        if (!sN || sN.getLastRow() <= 1) return { success: true };
        var raw = sN.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Notif'), iDb = H.indexOf('Dibaca'), iAngg = H.indexOf('ID_Anggota');
        var tgl = formatTanggal(new Date(), false, true);
        for (var i = 1; i < raw.length; i++) {
            if (String(raw[i][iAngg]).trim() === sesi.id && String(raw[i][iDb]).trim() !== 'Ya') {
                sN.getRange(i + 1, iDb + 1).setValue('Ya');
            }
        }
        return { success: true };
    } catch (e) { return { success: false, message: e.message }; }
}
function getPengaturan(tok) {
    try {
        cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPg = ss.getSheetByName('Pengaturan');
        if (!sPg) throw new Error('Sheet "Pengaturan" tidak ditemukan.');
        var pengaturan = {};
        sheetToObjects(sPg).forEach(function (r) { if (r['Key']) pengaturan[String(r['Key'])] = safeVal(r['Value']); });
        return { success: true, data: pengaturan };
    } catch (e) { return { success: false, message: e.message }; }
}
function updatePengaturan(tok, data) {
    try {
        var sesi = cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPg = ss.getSheetByName('Pengaturan');
        if (!sPg) throw new Error('Sheet "Pengaturan" tidak ditemukan.');
        var raw = sPg.getDataRange().getValues();
        var updated = 0;
        for (var key in data) {
            if (!data.hasOwnProperty(key)) continue;
            var found = false;
            for (var i = 1; i < raw.length; i++) {
                if (String(raw[i][0]).trim() === key) {
                    sPg.getRange(i + 1, 2).setValue(String(data[key]));
                    found = true; updated++; break;
                }
            }
            if (!found) { sPg.appendRow([key, String(data[key])]); updated++; }
        }
        logAktivitas_(sesi, 'UPDATE', 'Pengaturan', 'Update ' + updated + ' pengaturan', 'Sukses');
        return { success: true, message: updated + ' pengaturan berhasil disimpan.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function updatePengaturanBatch(tok, updates) {
    try {
        var sesi = ambilSesi(tok);
        if (!sesi) throw new Error('Sesi berakhir.');
        var sistemOnly = ['api_key_publik', 'laporan_eksekutif_email', 'wa_api_token', 'wa_api_provider', 'wa_admin'];
        var needsSuperAdmin = Object.keys(updates).some(function (k) { return sistemOnly.indexOf(k) !== -1; });
        if (needsSuperAdmin) cekIzin(tok, 'kelola_pengaturan');
        else cekAuth(tok, ['Admin']);
        return updatePengaturan(tok, updates);
    } catch (e) { return { success: false, message: e.message }; }
}
function backupOtomatis() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var folderIdCfg = getKonfigurasi_('backup_folder_id');
        var namaFile = 'Backup_KNF_' + Utilities.formatDate(new Date(), ZONA_WIB, 'yyyy-MM-dd');
        var ssFile = DriveApp.getFileById(ss.getId());
        var destFolder;
        if (folderIdCfg) {
            try { destFolder = DriveApp.getFolderById(folderIdCfg); } catch (ex) { destFolder = ssFile.getParents().next(); }
        } else {
            destFolder = ssFile.getParents().next();
        }
        var files = destFolder.getFilesByName('Backup_KNF_' + '*');
        var backups = [];
        while (files.hasNext()) { backups.push(files.next()); }
        backups.sort(function (a, b) { return a.getDateCreated() - b.getDateCreated(); });
        while (backups.length >= MAX_BACKUP) {
            backups.shift().setTrashed(true);
        }
        ssFile.makeCopy(namaFile, destFolder);
        var tglBackup = formatTanggal(new Date(), true, true);
        var emailAdmin = getEmailAdmin_();
        if (emailAdmin) {
            GmailApp.sendEmail(emailAdmin,
                '[Koperasi NF] Backup Otomatis Berhasil — ' + namaFile,
                'Assalamualaikum Admin,\n\nBackup otomatis spreadsheet koperasi berhasil dibuat:\n\n' +
                'Nama File: ' + namaFile + '\n' +
                'Waktu: ' + tglBackup + '\n' +
                'Folder: ' + destFolder.getName() + '\n\n' +
                'Backup ini dibuat secara otomatis setiap Senin pukul 01.00 WIB.\n\n' +
                'Wassalamualaikum,\nSistem Otomatis Koperasi NF'
            );
        }
        Logger.log('Backup berhasil: ' + namaFile);
    } catch (e) { Logger.log('backupOtomatis error: ' + e.message); }
}
function backupManual(tok) {
    try {
        var sesi = cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var folderIdCfg = getKonfigurasi_('backup_folder_id');
        var namaFile = 'Backup_KNF_Manual_' + Utilities.formatDate(new Date(), ZONA_WIB, 'yyyy-MM-dd_HHmm');
        var ssFile = DriveApp.getFileById(ss.getId());
        var destFolder;
        if (folderIdCfg) {
            try { destFolder = DriveApp.getFolderById(folderIdCfg); } catch (ex) { destFolder = ssFile.getParents().next(); }
        } else {
            destFolder = ssFile.getParents().next();
        }
        var copy = ssFile.makeCopy(namaFile, destFolder);
        var copyUrl = 'https://docs.google.com/spreadsheets/d/' + copy.getId();
        var tgl = formatTanggal(new Date(), true, true);
        logAktivitas_(sesi, 'BACKUP', 'Pengaturan', 'Backup manual: ' + namaFile, 'Sukses');
        return { success: true, message: 'Backup berhasil dibuat: ' + namaFile, nama: namaFile, url: copyUrl, waktu: tgl };
    } catch (e) { return { success: false, message: e.message }; }
}