function hitungSaldoSimpanan_(rows, idAnggota) {
    var s = { pokok: 0, wajib: 0, sukarela: 0 };
    rows.forEach(function (r) {
        if (r['ID_Anggota'] !== String(idAnggota)) return;
        var jml = Number(r['Jumlah']) || 0;
        var jenis = String(r['Jenis'] || '');
        if (jenis === 'Pokok') s.pokok += jml;
        else if (jenis === 'Wajib') s.wajib += jml;
        else if (jenis === 'Sukarela') s.sukarela += jml;
        else if (jenis === 'Tarik_Sukarela') s.sukarela -= jml;
    });
    // FIX #11: gunakan Math.max(0, sukarela) untuk total agar tidak negatif
    // karena data korup — saldo sukarela negatif ditampilkan sebagai 0 di total
    s.total = s.pokok + s.wajib + Math.max(0, s.sukarela);
    return s;
}
function getSimpananSaya(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sSp = ss.getSheetByName('Simpanan');
        var saldo = { pokok: 0, wajib: 0, sukarela: 0, total: 0 };
        var riwayat = [];
        if (sSp && sSp.getLastRow() > 1) {
            var rawSp = sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; });
            saldo = hitungSaldoSimpanan_(rawSp, sesi.id);
            riwayat = rawSp.filter(function (r) { return r['ID_Anggota'] === sesi.id; })
                .reverse().slice(0, 20);
        }
        var rasioPoin = parseInt(getKonfigurasi_('rupiah_per_poin_dasar'), 10);
        if (!isFinite(rasioPoin) || rasioPoin < 1) rasioPoin = 10000;
        return { success: true, data: { saldo: saldo, riwayat: riwayat, rasioPoin: rasioPoin, brackets: getBracketBiayaTarik_() } };
    } catch (e) { return { success: false, message: e.message }; }
}
function getSimpananAdmin(tok) {
    try {
        // FIX #3+#10: gunakan cekIzin('kelola_simpanan') sesuai PERMISSION_MATRIX
        // agar Operator tidak bisa mengakses data saldo seluruh anggota
        cekIzin(tok, 'kelola_simpanan');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = ss.getSheetByName('Anggota');
        var sSp = ss.getSheetByName('Simpanan');
        if (!sA) throw new Error('Sheet Anggota tidak ditemukan.');
        var rawSp = (sSp && sSp.getLastRow() > 1) ? sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; }) : [];
        var anggotaList = sheetToObjects(sA).filter(function (r) {
            return r['ID_Anggota'] && r['Status'] !== 'Dihapus';
        });
        var result = anggotaList.map(function (a) {
            var s = hitungSaldoSimpanan_(rawSp, a['ID_Anggota']);
            return {
                id: a['ID_Anggota'],
                nama: a['Nama_Lengkap'],
                role: a['Role'],
                kelas: a['Kelas_Jabatan'],
                status: a['Status'],
                pokok: s.pokok,
                wajib: s.wajib,
                sukarela: s.sukarela,
                total: s.total
            };
        });
        var ringkasan = {
            totalPokok: result.reduce(function (s, a) { return s + a.pokok; }, 0),
            totalWajib: result.reduce(function (s, a) { return s + a.wajib; }, 0),
            totalSukarela: result.reduce(function (s, a) { return s + Math.max(0, a.sukarela); }, 0),
            totalKeseluruhan: result.reduce(function (s, a) { return s + a.total; }, 0)
        };
        return { success: true, data: result, ringkasan: ringkasan, brackets: getBracketBiayaTarik_() };
    } catch (e) { return { success: false, message: e.message }; }
}
function setorSimpanan(tok, data) {
    try {
        // FIX #3: gunakan cekIzin('kelola_simpanan') sesuai PERMISSION_MATRIX
        var sesi = cekIzin(tok, 'kelola_simpanan');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sSp = ss.getSheetByName('Simpanan');
        if (!sSp) throw new Error('Sheet Simpanan tidak ditemukan. Jalankan setupFase2().');
        var idAnggota = String(data.id_anggota || '').trim();
        var jenis = String(data.jenis || '').trim();
        var jumlah = Number(data.jumlah) || 0;
        var ket = String(data.keterangan || '').trim();
        if (!idAnggota) throw new Error('ID Anggota wajib diisi.');
        if (['Pokok', 'Wajib', 'Sukarela'].indexOf(jenis) === -1) throw new Error('Jenis simpanan tidak valid. Pilih: Pokok, Wajib, atau Sukarela.');
        if (jumlah <= 0) throw new Error('Jumlah simpanan harus lebih dari 0.');
        if (jenis === 'Pokok') {
            var rawSp2 = sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; });
            var sudahPokok = rawSp2.some(function (r) { return r['ID_Anggota'] === idAnggota && r['Jenis'] === 'Pokok'; });
            if (sudahPokok) throw new Error('Simpanan Pokok sudah pernah dicatat untuk anggota ini. Simpanan Pokok hanya dibayar sekali.');
        }
        var sA = ss.getSheetByName('Anggota');
        var namaAngg = '';
        if (sA) {
            var angg = sheetToObjects(sA).find(function (r) { return r['ID_Anggota'] === idAnggota; });
            if (angg) namaAngg = String(angg['Nama_Lengkap'] || '');
        }
        var newId = 'SPN' + String(Date.now()).slice(-8);
        sSp.appendRow([newId, idAnggota, namaAngg, jenis, jumlah,
            ket || ('Setoran simpanan ' + jenis),
            formatTanggal(new Date(), false, true), sesi.nama]);
        var poinSimpanan = 0;
        if (jenis === 'Sukarela') {
            try {
                var rasioSpRaw = getKonfigurasi_('rupiah_per_poin_dasar');
                var rasioSp = parseInt(rasioSpRaw, 10);
                if (!isFinite(rasioSp) || rasioSp < 1) rasioSp = 10000;
                var rowsPoinSp = sheetToObjects(ss.getSheetByName('Poin_Anggota')).filter(function (r) { return r['ID_Poin']; });
                var saldoSblmSp = hitungSaldoPoin_(rowsPoinSp, idAnggota);
                var detailSp = hitungLevelLoyalitas_(saldoSblmSp);
                poinSimpanan = bulatkanPoin_((jumlah / rasioSp) * detailSp.pengganda);
                if (poinSimpanan > 0) {
                    tambahPoin_(ss, idAnggota, namaAngg, poinSimpanan,
                        'Simpanan Sukarela Rp ' + jumlah.toLocaleString('id-ID') +
                        ' (Lv ' + detailSp.level + ' x' + detailSp.pengganda.toFixed(1) + ')',
                        sesi.nama, 'Masuk');
                    try {
                        tambahNotifikasiInternal_(ss, idAnggota,
                            '⭐ +' + poinSimpanan + ' Poin Loyalitas!',
                            'Anda mendapat ' + poinSimpanan + ' poin dari simpanan sukarela Rp ' +
                            jumlah.toLocaleString('id-ID') + ' (Lv ' + detailSp.namaLevel + ' x' + detailSp.pengganda.toFixed(1) + ').', 'SUKSES');
                    } catch (exNotifSp) { }
                }
            } catch (exPoinSp) { Logger.log('Poin simpanan sukarela error: ' + exPoinSp.message); }
        }
        try {
            tambahNotifikasiInternal_(ss, idAnggota,
                '💰 Simpanan ' + jenis + ' Dicatat',
                'Setoran simpanan ' + jenis + ' sebesar Rp ' + jumlah.toLocaleString('id-ID') + ' telah berhasil dicatat oleh admin.', 'SUKSES');
        } catch (ex) { }
        logAktivitas_(sesi, 'SETOR_SIMPANAN', 'Simpanan',
            'Setor simpanan ' + jenis + ' Rp ' + jumlah + ' untuk: ' + idAnggota + ' (' + namaAngg + ')', 'Sukses');
        return { success: true, message: 'Simpanan ' + jenis + ' Rp ' + jumlah.toLocaleString('id-ID') + ' berhasil dicatat.' + (poinSimpanan > 0 ? ' Anggota memperoleh ' + poinSimpanan + ' poin loyalitas.' : '') };
    } catch (e) { return { success: false, message: e.message }; }
}
function tarikSimpanan(tok, idAnggota, jumlah, keterangan) {
    try {
        // FIX #3: gunakan cekIzin('kelola_simpanan') sesuai PERMISSION_MATRIX
        var sesi = cekIzin(tok, 'kelola_simpanan');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sSp = ss.getSheetByName('Simpanan');
        if (!sSp) throw new Error('Sheet Simpanan tidak ditemukan.');
        idAnggota = String(idAnggota || '').trim();
        jumlah = Number(jumlah) || 0;
        keterangan = String(keterangan || '').trim();
        if (!idAnggota) throw new Error('ID Anggota wajib diisi.');
        if (jumlah <= 0) throw new Error('Jumlah penarikan harus lebih dari 0.');
        if (jumlah < 1000) throw new Error('Nominal penarikan minimal Rp 1.000.');
        if (jumlah % 1000 !== 0) throw new Error('Nominal penarikan harus kelipatan Rp 1.000.');
        var rawSp = sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; });
        var saldo = hitungSaldoSimpanan_(rawSp, idAnggota);
        if (jumlah > saldo.sukarela) {
            throw new Error('Jumlah penarikan (Rp ' + jumlah.toLocaleString('id-ID') + ') melebihi saldo simpanan sukarela (Rp ' + saldo.sukarela.toLocaleString('id-ID') + ').');
        }
        var tarif = tarifBiayaTarikSimpanan_(jumlah);
        var biaya = Math.max(1000, Math.round((jumlah * tarif) / 1000) * 1000);
        var diterima = jumlah - biaya;
        var persenStr = (tarif * 100).toString().replace('.', ',') + '%';
        var sA = ss.getSheetByName('Anggota');
        var namaAngg = '';
        if (sA) {
            var angg = sheetToObjects(sA).find(function (r) { return r['ID_Anggota'] === idAnggota; });
            if (angg) namaAngg = String(angg['Nama_Lengkap'] || '');
        }
        var ketBiaya = 'Biaya ' + persenStr + ' Rp ' + biaya.toLocaleString('id-ID') +
            ', diterima Rp ' + diterima.toLocaleString('id-ID');
        var ketFinal = (keterangan ? keterangan + ' — ' : 'Penarikan simpanan sukarela — ') + ketBiaya;
        var newId = 'SPT' + String(Date.now()).slice(-8);
        sSp.appendRow([newId, idAnggota, namaAngg, 'Tarik_Sukarela', jumlah,
            ketFinal,
            formatTanggal(new Date(), false, true), sesi.nama]);
        try {
            tambahNotifikasiInternal_(ss, idAnggota,
                '💸 Penarikan Simpanan Sukarela',
                'Penarikan simpanan sukarela sebesar Rp ' + jumlah.toLocaleString('id-ID') +
                '. Biaya tarik ' + persenStr + ' (Rp ' + biaya.toLocaleString('id-ID') +
                '). Dana yang Anda terima: Rp ' + diterima.toLocaleString('id-ID') + '.', 'INFO');
        } catch (ex) { }
        logAktivitas_(sesi, 'TARIK_SIMPANAN', 'Simpanan',
            'Tarik simpanan sukarela Rp ' + jumlah + ' (biaya ' + persenStr + ' Rp ' + biaya +
            ', diterima Rp ' + diterima + ') dari: ' + idAnggota + ' (' + namaAngg + ')', 'Sukses');
        return {
            success: true,
            message: 'Penarikan Rp ' + jumlah.toLocaleString('id-ID') + ' berhasil. Biaya ' + persenStr +
                ' (Rp ' + biaya.toLocaleString('id-ID') + '). Dana diterima: Rp ' + diterima.toLocaleString('id-ID') + '.',
            data: { jumlah: jumlah, tarif: tarif, biaya: biaya, diterima: diterima }
        };
    } catch (e) { return { success: false, message: e.message }; }
}
function tarifBiayaTarikSimpanan_(n) {
    n = Number(n) || 0;
    var brackets = getBracketBiayaTarik_();
    for (var i = 0; i < brackets.length; i++) {
        if (brackets[i].maks === null || n <= brackets[i].maks) return brackets[i].persen / 100;
    }
    return brackets.length ? brackets[brackets.length - 1].persen / 100 : 0.02;
}
function bracketBiayaTarikDefault_() {
    return [
        { maks: 500000, persen: 2 },
        { maks: 1000000, persen: 2.25 },
        { maks: 2000000, persen: 2.5 },
        { maks: 3500000, persen: 3 },
        { maks: 5000000, persen: 4.5 },
        { maks: 10000000, persen: 5 },
        { maks: null, persen: 6.75 }
    ];
}
function getBracketBiayaTarik_() {
    try {
        var raw = getKonfigurasi_('biaya_tarik_brackets');
        if (!raw) return bracketBiayaTarikDefault_();
        var arr = JSON.parse(raw);
        if (!Array.isArray(arr) || !arr.length) return bracketBiayaTarikDefault_();
        var norm = arr.map(function (b) {
            var maks = (b.maks === null || b.maks === '' || b.maks === undefined) ? null : Number(b.maks);
            if (maks !== null && (!isFinite(maks) || maks <= 0)) maks = null;
            var persen = Number(b.persen);
            if (!isFinite(persen) || persen < 0) persen = 0;
            return { maks: maks, persen: persen };
        });
        norm.sort(function (a, b) {
            if (a.maks === null) return 1;
            if (b.maks === null) return -1;
            return a.maks - b.maks;
        });
        if (!norm.length) return bracketBiayaTarikDefault_();
        return norm;
    } catch (e) { return bracketBiayaTarikDefault_(); }
}
function getRiwayatSimpanan(tok, idAnggota) {
    try {
        // FIX #3: gunakan cekIzin('kelola_simpanan') sesuai PERMISSION_MATRIX
        cekIzin(tok, 'kelola_simpanan');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sSp = ss.getSheetByName('Simpanan');
        if (!sSp || sSp.getLastRow() <= 1) return { success: true, data: [] };
        var rows = sheetToObjects(sSp)
            .filter(function (r) { return r['ID_Simpanan'] && r['ID_Anggota'] === String(idAnggota); })
            .reverse().slice(0, 30);
        return { success: true, data: rows };
    } catch (e) { return { success: false, message: e.message }; }
}
function appendSimpananSukarela_(ss, sesi, item) {
    if (!ss) throw new Error('Spreadsheet tidak tersedia untuk penambahan simpanan sukarela.');
    if (!item) throw new Error('Item katalog tidak tersedia untuk penambahan simpanan sukarela.');
    if (!sesi || !sesi.id) {
        throw new Error('Sesi anggota tidak tersedia untuk penambahan simpanan sukarela.');
    }
    var sSp = ss.getSheetByName('Simpanan');
    if (!sSp) {
        throw new Error('Sheet Simpanan tidak ditemukan. Jalankan setupFase2() terlebih dahulu.');
    }
    var jumlah = Number(item['Nilai']);
    if (!isFinite(jumlah) || jumlah <= 0) {
        throw new Error('Nilai item katalog harus > 0 untuk penambahan simpanan sukarela.');
    }
    var idAnggota = String(sesi.id || '').trim();
    var namaAngg = String(sesi.nama || '');
    var idKatalog = String(item['ID_Katalog'] || '').trim();
    var keterangan = 'Penukaran Poin (' + idKatalog + ')';
    var idSimpanan = 'SPN' + String(Date.now()).slice(-8);
    sSp.appendRow([
        idSimpanan,
        idAnggota,
        namaAngg,
        'Sukarela',
        jumlah,
        keterangan,
        formatTanggal(new Date(), false, true),
        namaAngg || 'Sistem'
    ]);
    return { idSimpanan: idSimpanan, jumlah: jumlah };
}