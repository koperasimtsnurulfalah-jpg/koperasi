function getProdukAdmin(tok) {
    try {
        // Baca-saja: cukup cekAuth karena lihat_stok diizinkan untuk lebih banyak role,
        // sementara operasi tulis (tambah/edit/hapus) dijaga oleh cekIzin('kelola_produk')
        cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPr = getSheet_('Produk');
        var sK = ss.getSheetByName('Kategori');
        var produk = sheetToObjects(sPr).filter(function (r) { return r['ID_Produk']; });
        var kategori = sK ? sheetToObjects(sK).filter(function (r) { return r['ID_Kategori']; })
            .sort(function (a, b) { return Number(a['Urutan']) - Number(b['Urutan']); }) : [];
        return { success: true, data: { produk, kategori } };
    } catch (e) { return { success: false, message: e.message }; }
}
function getProdukLanding(tok) {
    try {
        cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPr = getSheet_('Produk');
        var sK = ss.getSheetByName('Kategori');
        var produk = sheetToObjects(sPr).filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif'; });
        var kategori = sK ? sheetToObjects(sK).filter(function (r) { return r['ID_Kategori']; })
            .sort(function (a, b) { return Number(a['Urutan']) - Number(b['Urutan']); }) : [];
        return { success: true, data: { produk, kategori } };
    } catch (e) { return { success: false, message: e.message }; }
}
function nextIdProduk_(sheet) {
    var raw = sheet.getDataRange().getValues();
    var iId = raw[0].indexOf('ID_Produk');
    var ids = raw.slice(1).map(function (r) { return String(r[iId] || ''); })
        .filter(function (id) { return /^PRD\d+$/.test(id); })
        .map(function (id) { return parseInt(id.replace('PRD', ''), 10); });
    var max = ids.length ? Math.max.apply(null, ids) : 0;
    return 'PRD' + String(max + 1).padStart(3, '0');
}
function uploadGambarProduk(tok, base64Data, fileName, mimeType) {
    try {
        // FIX #14: gunakan cekIzin('kelola_produk') sesuai PERMISSION_MATRIX
        // agar hanya Super_Admin dan Admin yang bisa upload gambar produk
        cekIzin(tok, 'kelola_produk');
        if (!base64Data || !fileName) throw new Error('Data gambar dan nama file wajib diisi.');
        var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType || 'image/jpeg', fileName);
        if (blob.getBytes().length > 5 * 1024 * 1024) {
            throw new Error('Ukuran gambar maksimal 5MB.');
        }
        var folderId = getKonfigurasi_('produk_gambar_folder_id');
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
function tambahProduk(tok, data) {
    try {
        // FIX #14: gunakan cekIzin('kelola_produk') sesuai PERMISSION_MATRIX
        var sesi = cekIzin(tok, 'kelola_produk');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPr = getSheet_('Produk');
        if (!data.nama) throw new Error('Nama produk wajib diisi.');
        if (!data.id_kategori) throw new Error('Kategori wajib dipilih.');
        migrasiOpsiCicilan_(sPr);
        var hargaTunai = Number(data.harga_tunai) || 0;
        if (hargaTunai <= 0) throw new Error('Harga tunai harus lebih dari 0.');
        var cicil = data.tersedia_cicilan === 'Ya' ? 'Ya' : 'Tidak';
        var opsiCicilan = []; var hCicil = 0; var tenor = 0;
        if (cicil === 'Ya') {
            opsiCicilan = parseOpsiCicilan_(data.opsi_cicilan);
            if (!opsiCicilan.length) throw new Error('Tambahkan minimal 1 opsi cicilan.');
            // FIX #12: validasi tenor duplikat di backend agar tidak bergantung pada frontend saja
            var tenorSet = opsiCicilan.map(function (o) { return o.tenor; });
            if (new Set(tenorSet).size !== tenorSet.length) throw new Error('Tidak boleh ada opsi cicilan dengan tenor yang sama.');
            hCicil = opsiCicilan[0].perbulan;
            tenor = opsiCicilan[0].tenor;
        }
        // FIX #5: stok tidak boleh negatif
        var stok = Math.max(0, Number(data.stok) || 0);
        var newId = nextIdProduk_(sPr);
        var tgl = formatTanggal();
        // FIX #7: baca header setelah migrasi dan gunakan untuk penempatan kolom
        // sehingga appendRow tidak bergantung pada urutan kolom hardcoded
        var H = sPr.getRange(1, 1, 1, sPr.getLastColumn()).getValues()[0];
        var rowData = [];
        var fieldMap = {
            ID_Produk: newId,
            Nama: String(data.nama),
            ID_Kategori: String(data.id_kategori),
            Deskripsi: String(data.deskripsi || ''),
            Harga_Tunai: hargaTunai,
            Tersedia_Cicilan: cicil,
            Harga_Cicilan_Perbulan: hCicil,
            Tenor_Bulan: tenor,
            Stok: stok,
            Gambar_URL: String(data.gambar_url || ''),
            Status: String(data.status || 'Aktif'),
            Tgl_Dibuat: tgl,
            Opsi_Cicilan: cicil === 'Ya' ? JSON.stringify(opsiCicilan) : ''
        };
        for (var ci = 0; ci < H.length; ci++) {
            rowData.push(fieldMap.hasOwnProperty(H[ci]) ? fieldMap[H[ci]] : '');
        }
        sPr.appendRow(rowData);
        var lr = sPr.getLastRow();
        var iHargaTunai = H.indexOf('Harga_Tunai');
        var iHCicil = H.indexOf('Harga_Cicilan_Perbulan');
        if (iHargaTunai !== -1) sPr.getRange(lr, iHargaTunai + 1).setNumberFormat('#,##0');
        if (iHCicil !== -1) sPr.getRange(lr, iHCicil + 1).setNumberFormat('#,##0');
        if (stok > 0) logPerubahanStok_(ss, newId, String(data.nama), 'RESTOCK', 0, stok, stok, newId, 'Stok awal saat tambah produk', sesi.nama);
        logAktivitas_(sesi, 'TAMBAH', 'Produk', 'Tambah produk: ' + String(data.nama) + ' (' + newId + ')', 'Sukses');
        return { success: true, message: 'Produk berhasil ditambahkan.', id: newId };
    } catch (e) { return { success: false, message: e.message }; }
}
function migrasiOpsiCicilan_(sPr) {
    var H = sPr.getRange(1, 1, 1, sPr.getLastColumn()).getValues()[0];
    if (H.indexOf('Opsi_Cicilan') === -1) {
        sPr.getRange(1, sPr.getLastColumn() + 1).setValue('Opsi_Cicilan');
    }
}
function parseOpsiCicilan_(raw) {
    try {
        var parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
        if (!Array.isArray(parsed)) return [];
        return parsed.filter(function (o) {
            return Number(o.tenor) > 0 && Number(o.perbulan) > 0;
        }).map(function (o) {
            return { tenor: Number(o.tenor), perbulan: Number(o.perbulan) };
        }).sort(function (a, b) { return a.tenor - b.tenor; });
    } catch (e) { return []; }
}
function getOpsiCicilan_(produk) {
    var opsiRaw = String(produk['Opsi_Cicilan'] || '');
    if (opsiRaw && opsiRaw !== '[]') {
        var parsed = parseOpsiCicilan_(opsiRaw);
        if (parsed.length) return parsed;
    }
    var hCicil = Number(produk['Harga_Cicilan_Perbulan']) || 0;
    var tenor = Number(produk['Tenor_Bulan']) || 0;
    if (hCicil > 0 && tenor > 0) return [{ tenor: tenor, perbulan: hCicil }];
    return [];
}
function editProduk(tok, idProduk, data) {
    try {
        // FIX #14: gunakan cekIzin('kelola_produk') sesuai PERMISSION_MATRIX
        var sesi = cekIzin(tok, 'kelola_produk');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPr = getSheet_('Produk');
        migrasiOpsiCicilan_(sPr);
        var raw = sPr.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Produk'), iStok = H.indexOf('Stok'), iNama = H.indexOf('Nama');
        var rowIdx = -1; var oldStok = 0; var namaProduk = '';
        raw.slice(1).forEach(function (r, i) {
            if (String(r[iId]).trim() === String(idProduk).trim()) {
                rowIdx = i + 2; oldStok = Number(r[iStok]) || 0; namaProduk = String(r[iNama] || '');
            }
        });
        if (rowIdx === -1) throw new Error('Produk tidak ditemukan.');
        var hargaTunai = Number(data.harga_tunai) || 0;
        if (hargaTunai <= 0) throw new Error('Harga tunai harus lebih dari 0.');
        var cicil = data.tersedia_cicilan === 'Ya' ? 'Ya' : 'Tidak';
        var opsiCicilan = []; var hCicil = 0; var tenor = 0;
        if (cicil === 'Ya') {
            opsiCicilan = parseOpsiCicilan_(data.opsi_cicilan);
            if (!opsiCicilan.length) throw new Error('Tambahkan minimal 1 opsi cicilan.');
            // FIX #12: validasi tenor duplikat di backend
            var tenorSet = opsiCicilan.map(function (o) { return o.tenor; });
            if (new Set(tenorSet).size !== tenorSet.length) throw new Error('Tidak boleh ada opsi cicilan dengan tenor yang sama.');
            hCicil = opsiCicilan[0].perbulan;
            tenor = opsiCicilan[0].tenor;
        }
        // FIX #5: stok tidak boleh negatif
        var stokBaru = Math.max(0, Number(data.stok) || 0);
        var upd = {
            Nama: String(data.nama || ''), ID_Kategori: String(data.id_kategori || ''),
            Deskripsi: String(data.deskripsi || ''), Harga_Tunai: hargaTunai,
            Tersedia_Cicilan: cicil, Harga_Cicilan_Perbulan: hCicil, Tenor_Bulan: tenor,
            Stok: stokBaru, Gambar_URL: String(data.gambar_url || ''), Status: String(data.status || 'Aktif'),
            Opsi_Cicilan: cicil === 'Ya' ? JSON.stringify(opsiCicilan) : '',
        };
        H.forEach(function (h, ci) { if (upd.hasOwnProperty(h)) sPr.getRange(rowIdx, ci + 1).setValue(upd[h]); });
        if (stokBaru !== oldStok) {
            var selisih = stokBaru - oldStok;
            var jenis = selisih > 0 ? 'RESTOCK' : 'KOREKSI';
            logPerubahanStok_(ss, idProduk, namaProduk, jenis, oldStok, Math.abs(selisih), stokBaru, idProduk, 'Edit produk oleh admin', sesi.nama);
        }
        var aksi = String(data.status || '') === 'Nonaktif' ? 'TOGGLE_STATUS' : 'EDIT';
        logAktivitas_(sesi, aksi, 'Produk', 'Edit produk: ' + namaProduk + ' (' + idProduk + ')', 'Sukses');
        return { success: true, message: 'Produk berhasil diperbarui.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function hapusProduk(tok, idProduk) {
    try {
        // FIX #14: gunakan cekIzin('kelola_produk') sesuai PERMISSION_MATRIX
        var sesi = cekIzin(tok, 'kelola_produk');
        var sPr = getSheet_('Produk');
        var raw = sPr.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Produk'), iSt = H.indexOf('Status'), iNm = H.indexOf('Nama');
        var rowIdx = -1; var namaProduk = '';
        raw.slice(1).forEach(function (r, i) {
            if (String(r[iId]).trim() === String(idProduk).trim()) { rowIdx = i + 2; namaProduk = String(r[iNm] || ''); }
        });
        if (rowIdx === -1) throw new Error('Produk tidak ditemukan.');
        sPr.getRange(rowIdx, iSt + 1).setValue('Nonaktif');
        // FIX #13: aksi log yang benar adalah 'NONAKTIF', bukan 'HAPUS' yang menyesatkan audit
        logAktivitas_(sesi, 'NONAKTIF', 'Produk', 'Nonaktifkan produk: ' + namaProduk + ' (' + idProduk + ')', 'Sukses');
        return { success: true, message: 'Produk berhasil dinonaktifkan.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function getRiwayatStokProduk(tok, idProduk) {
    try {
        cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sLS = ss.getSheetByName('Log_Stok');
        if (!sLS || sLS.getLastRow() <= 1) return { success: true, data: [] };
        var data = sheetToObjects(sLS)
            .filter(function (r) { return r['ID_Produk'] === String(idProduk); })
            .reverse()
            .slice(0, 10);
        return { success: true, data: data };
    } catch (e) { return { success: false, message: e.message }; }
}
function getStokKritis(tok) {
    try {
        cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPr = ss.getSheetByName('Produk');
        var threshold = parseInt(getKonfigurasi_('stok_kritis_threshold')) || STOK_KRITIS;
        if (!sPr) return { success: true, data: [], threshold: threshold };
        var data = sheetToObjects(sPr)
            .filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif' && Number(r['Stok']) < threshold; })
            .map(function (r) { return { id: r['ID_Produk'], nama: r['Nama'], stok: Number(r['Stok']), threshold: threshold }; })
            .sort(function (a, b) { return a.stok - b.stok; });
        return { success: true, data: data, threshold: threshold };
    } catch (e) { return { success: false, message: e.message }; }
}
function logPerubahanStok_(ss, idProduk, namaProduk, jenis, stokSblm, jumlah, stokStlh, idRef, ket, oleh) {
    try {
        var sLS = ss.getSheetByName('Log_Stok');
        if (!sLS) return;
        sLS.appendRow([
            formatTanggal(new Date(), false, true),
            String(idProduk || ''),
            String(namaProduk || ''),
            String(jenis || ''),
            Number(stokSblm) || 0,
            Number(jumlah) || 0,
            Number(stokStlh) || 0,
            String(idRef || ''),
            String(ket || ''),
            String(oleh || '')
        ]);
    } catch (e) { Logger.log('logPerubahanStok_ error: ' + e.message); }
}
