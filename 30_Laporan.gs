function getLaporanData(token, bulan, tahun) {
    try {
        cekAuth(token, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sT = ss.getSheetByName('Transaksi');
        var sDt = ss.getSheetByName('Detail_Transaksi');
        var sC = ss.getSheetByName('Cicilan');
        var sA = ss.getSheetByName('Anggota');
        var sP = ss.getSheetByName('Produk');
        bulan = Number(bulan) || 0;
        tahun = Number(tahun) || new Date().getFullYear();
        var stats = { transaksi: 0, omzet: 0, cicilanBaru: 0, anggotaAktif: 0 };
        var rawT, iTgl, iTot, iStT;
        if (sT && sT.getLastRow() > 1) {
            rawT = sT.getDataRange().getValues();
            var HT = rawT[0];
            iTgl = HT.indexOf('Tgl_Transaksi'); iTot = HT.indexOf('Total'); iStT = HT.indexOf('Status');
            var filtered = rawT.slice(1).filter(function (r) {
                if (!r[0]) return false;
                var tgl = String(r[iTgl] || '');
                var yr = tgl.length >= 4 ? parseInt(tgl.slice(-4)) : 0;
                var parts = tgl.split(' ');
                var bln = parts.length >= 2 ? NAMA_BULAN.indexOf(parts[1]) + 1 : 0;
                return (tahun === 0 || yr === tahun) && (bulan === 0 || bln === bulan) && String(r[iStT]).trim() === 'Selesai';
            });
            stats.transaksi = filtered.length;
            stats.omzet = filtered.reduce(function (s, r) { return s + (Number(r[iTot]) || 0); }, 0);
        }
        if (sC && sC.getLastRow() > 1) {
            stats.cicilanBaru = sheetToObjects(sC).filter(function (r) { return r['Status'] === 'Berjalan'; }).length;
        }
        if (sA && sA.getLastRow() > 1) {
            var rawA = sA.getDataRange().getValues();
            var HA = rawA[0]; var iStA = HA.indexOf('Status');
            stats.anggotaAktif = rawA.slice(1).filter(function (r) { return r[0] && r[iStA] === 'Aktif'; }).length;
        }
        var now = new Date();
        var omzetBulanan = [];
        for (var m = 11; m >= 0; m--) {
            var tgt = new Date(now.getFullYear(), now.getMonth() - m, 1);
            var label = NAMA_BULAN[tgt.getMonth()].substring(0, 3) + ' ' + tgt.getFullYear();
            omzetBulanan.push({ label: label, omzet: 0, count: 0, bln: tgt.getMonth() + 1, thn: tgt.getFullYear() });
        }
        if (rawT) {
            rawT.slice(1).filter(function (r) { return r[0] && String(r[iStT]).trim() === 'Selesai'; })
                .forEach(function (r) {
                    var tgl = String(r[iTgl] || '');
                    var parts = tgl.split(' ');
                    var yr = tgl.length >= 4 ? parseInt(tgl.slice(-4)) : 0;
                    var bln = parts.length >= 2 ? NAMA_BULAN.indexOf(parts[1]) + 1 : 0;
                    omzetBulanan.forEach(function (ob) { if (ob.bln === bln && ob.thn === yr) { ob.omzet += Number(r[iTot]) || 0; ob.count++; } });
                });
        }
        var topProduk = [];
        if (sDt && sDt.getLastRow() > 1) {
            var rawDt = sDt.getDataRange().getValues();
            var HDt = rawDt[0];
            var iNm = HDt.indexOf('Nama_Produk'), iJm = HDt.indexOf('Jumlah'), iSb = HDt.indexOf('Subtotal');
            var prodMap = {};
            rawDt.slice(1).filter(function (r) { return r[0]; }).forEach(function (r) {
                var nm = String(r[iNm] || '—');
                if (!prodMap[nm]) prodMap[nm] = { nama: nm, jumlah: 0, omzet: 0 };
                prodMap[nm].jumlah += Number(r[iJm]) || 0;
                prodMap[nm].omzet += Number(r[iSb]) || 0;
            });
            topProduk = Object.keys(prodMap).map(function (k) { return prodMap[k]; })
                .sort(function (a, b) { return b.omzet - a.omzet; }).slice(0, 5);
        }
        var statusCicilan = { Pending: 0, Berjalan: 0, Lunas: 0, Ditolak: 0, Dibatalkan: 0 };
        if (sC && sC.getLastRow() > 1) {
            sheetToObjects(sC).filter(function (r) { return r['ID_Cicilan']; }).forEach(function (r) {
                var st = String(r['Status'] || '');
                if (statusCicilan.hasOwnProperty(st)) statusCicilan[st]++;
            });
        }
        var stokRendah = [];
        if (sP && sP.getLastRow() > 1) {
            stokRendah = sheetToObjects(sP)
                .filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif' && Number(r['Stok']) < 10; })
                .map(function (r) { return { nama: r['Nama'], stok: Number(r['Stok']) }; })
                .sort(function (a, b) { return a.stok - b.stok; }).slice(0, 5);
        }
        return { success: true, data: { stats: stats, omzetBulanan: omzetBulanan, topProduk: topProduk, statusCicilan: statusCicilan, stokRendah: stokRendah } };
    } catch (e) { return { success: false, message: e.message }; }
}
function generateLaporanSheet(token, tipe, bulan, tahun) {
    try {
        cekAuth(token, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        bulan = Number(bulan) || 0;
        tahun = Number(tahun) || new Date().getFullYear();
        var namaBulan = bulan > 0 ? NAMA_BULAN[bulan - 1] : 'Semua Bulan';
        var sheetName = 'Laporan_' + tipe;
        var sL = ss.getSheetByName(sheetName);
        if (sL) ss.deleteSheet(sL);
        sL = ss.insertSheet(sheetName);
        var tglCetak = formatTanggal(new Date(), true, true);
        var judulPeriode = namaBulan + ' ' + tahun;
        if (tipe === 'transaksi') {
            sL.getRange(1, 1, 1, 2).setValues([['LAPORAN TRANSAKSI TUNAI — ' + judulPeriode, '']]);
            sL.getRange(2, 1).setValue('Koperasi Madrasah Nurul Falah | Dicetak: ' + tglCetak);
            sL.getRange(4, 1, 1, 6).setValues([['No', 'ID Transaksi', 'Anggota', 'Tanggal', 'Total (Rp)', 'Status']]);
            sL.getRange(4, 1, 1, 6).setFontWeight('bold').setBackground('#047857').setFontColor('#ffffff');
            var sT = ss.getSheetByName('Transaksi');
            var rows = sT ? sheetToObjects(sT).filter(function (r) { return r['ID_Transaksi']; }) : [];
            rows = rows.filter(function (r) {
                var tgl = String(r['Tgl_Transaksi'] || ''); var yr = tgl.length >= 4 ? parseInt(tgl.slice(-4)) : 0;
                var parts = tgl.split(' '); var bln = parts.length >= 2 ? NAMA_BULAN.indexOf(parts[1]) + 1 : 0;
                return (tahun === 0 || yr === tahun) && (bulan === 0 || bln === bulan);
            });
            var totalOmzet = 0;
            rows.forEach(function (r, i) {
                var tot = Number(r['Total']) || 0; if (r['Status'] === 'Selesai') totalOmzet += tot;
                sL.appendRow([i + 1, r['ID_Transaksi'], r['Nama_Anggota'], r['Tgl_Transaksi'], tot, r['Status']]);
                sL.getRange(sL.getLastRow(), 5).setNumberFormat('#,##0');
                if (i % 2 === 1) sL.getRange(sL.getLastRow(), 1, 1, 6).setBackground('#f0fdf4');
            });
            sL.appendRow(['', '', '', 'TOTAL OMZET (Selesai)', totalOmzet, '']);
            sL.getRange(sL.getLastRow(), 1, 1, 6).setFontWeight('bold').setBackground('#d1fae5');
            sL.getRange(sL.getLastRow(), 5).setNumberFormat('#,##0');
        } else if (tipe === 'cicilan') {
            sL.getRange(1, 1, 1, 2).setValues([['LAPORAN CICILAN — ' + judulPeriode, '']]);
            sL.getRange(2, 1).setValue('Koperasi Madrasah Nurul Falah | Dicetak: ' + tglCetak);
            sL.getRange(4, 1, 1, 8).setValues([['No', 'ID Cicilan', 'Anggota', 'Produk', 'Total Cicilan', 'Cicilan/Bln', 'Tenor', 'Status']]);
            sL.getRange(4, 1, 1, 8).setFontWeight('bold').setBackground('#047857').setFontColor('#ffffff');
            var sC2 = ss.getSheetByName('Cicilan');
            var cRows = sC2 ? sheetToObjects(sC2).filter(function (r) { return r['ID_Cicilan']; }) : [];
            cRows.forEach(function (r, i) {
                sL.appendRow([i + 1, r['ID_Cicilan'], r['Nama_Anggota'], r['Nama_Produk'],
                Number(r['Total_Cicilan']), Number(r['Harga_Perbulan']), r['Tenor_Bulan'] + ' bln', r['Status']]);
                sL.getRange(sL.getLastRow(), 5).setNumberFormat('#,##0');
                sL.getRange(sL.getLastRow(), 6).setNumberFormat('#,##0');
                if (i % 2 === 1) sL.getRange(sL.getLastRow(), 1, 1, 8).setBackground('#f0fdf4');
            });
        } else {
            sL.getRange(1, 1, 1, 2).setValues([['RINGKASAN LAPORAN KOPERASI — ' + judulPeriode, '']]);
            sL.getRange(2, 1).setValue('Koperasi Madrasah Nurul Falah | Dicetak: ' + tglCetak);
            var lapData = getLaporanData(token, bulan, tahun);
            if (lapData.success) {
                var d = lapData.data;
                var ringkasan = [
                    ['STATISTIK PERIODE', ''], ['Total Transaksi', d.stats.transaksi],
                    ['Total Omzet (Rp)', d.stats.omzet], ['Cicilan Berjalan', d.stats.cicilanBaru],
                    ['Anggota Aktif', d.stats.anggotaAktif], [''],
                    ['TOP 5 PRODUK (berdasarkan omzet)', ''], ['Nama Produk', 'Omzet (Rp)']
                ];
                d.topProduk.forEach(function (p) { ringkasan.push([p.nama, p.omzet]); });
                ringkasan.push([''], ['STATUS CICILAN', '']);
                Object.keys(d.statusCicilan).forEach(function (k) { ringkasan.push([k, d.statusCicilan[k]]); });
                sL.getRange(4, 1, ringkasan.length, 2).setValues(ringkasan);
                sL.getRange(4, 1, 1, 2).setFontWeight('bold').setBackground('#047857').setFontColor('#ffffff');
            }
        }
        sL.autoResizeColumns(1, sL.getLastColumn());
        var ssId = ss.getId(), sheetId = sL.getSheetId();
        var baseUrl = 'https://docs.google.com/spreadsheets/d/' + ssId;
        return {
            success: true, sheetName: sheetName,
            urlPdf: baseUrl + '/export?format=pdf&gid=' + sheetId + '&portrait=false&fitw=true&gridlines=false',
            urlXlsx: baseUrl + '/export?format=xlsx&id=' + ssId,
            urlView: baseUrl + '/edit#gid=' + sheetId
        };
    } catch (e) { return { success: false, message: e.message }; }
}
function exportLaporanData(token, tipe, bulan, tahun) {
    try {
        cekIzin(token, 'export_data');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        bulan = Number(bulan) || 0;
        tahun = Number(tahun) || new Date().getFullYear();
        var namaBulan = bulan > 0 ? NAMA_BULAN[bulan - 1] : 'Semua Bulan';
        var periode = namaBulan + ' ' + tahun;
        var rows = [];
        var sheetName = tipe;
        if (tipe === 'ringkasan') {
            sheetName = 'Ringkasan';
            var lapRes = getLaporanDataFase2(token, bulan, tahun);
            if (!lapRes.success) throw new Error(lapRes.message);
            var d = lapRes.data;
            rows.push(['LAPORAN RINGKASAN KEUANGAN — ' + periode]);
            rows.push(['Koperasi Madrasah Nurul Falah | Dicetak: ' + formatTanggal(new Date(), true, true)]);
            rows.push([]);
            rows.push(['KOMPONEN', 'JUMLAH (Rp)']);
            rows.push(['PEMASUKAN', '']);
            rows.push([' Omzet Transaksi Tunai (Selesai)', d.stats.omzet]);
            rows.push([' Pembayaran Angsuran Bulan Ini', d.stats.pembayaranAngsuran]);
            rows.push([' Simpanan Masuk Bulan Ini', d.stats.simpananMasuk]);
            rows.push(['PENGELUARAN', '']);
            rows.push([' Penarikan Simpanan Sukarela', d.stats.simpananKeluar]);
            rows.push(['SIMPANAN (Saldo Keseluruhan)', '']);
            rows.push([' Total Simpanan Terhimpun', d.stats.totalSimpanan]);
            rows.push(['STATISTIK KOPERASI', '']);
            rows.push([' Total Transaksi Selesai', d.stats.transaksi]);
            rows.push([' Anggota Aktif', d.stats.anggotaAktif]);
            rows.push([' Anggota Baru Periode Ini', d.stats.anggotaBaru]);
            rows.push([' Cicilan Berjalan', d.stats.cicilanBaru]);
            rows.push([' Cicilan Lunas', d.stats.cicilanLunas]);
            rows.push([]);
            rows.push(['TOP 5 PRODUK TERLARIS', 'OMZET (Rp)']);
            (d.topProduk || []).forEach(function (p) {
                rows.push([p.nama, p.omzet]);
            });
        } else if (tipe === 'simpanan') {
            sheetName = 'Simpanan';
            var sSp = ss.getSheetByName('Simpanan');
            rows.push(['LAPORAN SIMPANAN — ' + periode]);
            rows.push(['Koperasi Madrasah Nurul Falah | Dicetak: ' + formatTanggal(new Date(), true, true)]);
            rows.push([]);
            rows.push(['ID Simpanan', 'ID Anggota', 'Nama Anggota', 'Jenis', 'Jumlah (Rp)', 'Keterangan', 'Tanggal', 'Oleh']);
            if (sSp && sSp.getLastRow() > 1) {
                var spRows = sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; });
                var totMasuk = 0, totKeluar = 0;
                spRows.forEach(function (r) {
                    var jml = Number(r['Jumlah']) || 0;
                    if (r['Jenis'] === 'Tarik_Sukarela') totKeluar += jml; else totMasuk += jml;
                    rows.push([r['ID_Simpanan'], r['ID_Anggota'], r['Nama_Anggota'], r['Jenis'], jml, r['Keterangan'] || '', r['Tgl'] || '', r['Oleh'] || '']);
                });
                rows.push([]);
                rows.push(['', '', '', 'Total Masuk', totMasuk, '', '', '']);
                rows.push(['', '', '', 'Total Keluar', totKeluar, '', '', '']);
                rows.push(['', '', '', 'SALDO BERSIH', totMasuk - totKeluar, '', '', '']);
            }
        } else if (tipe === 'transaksi') {
            sheetName = 'Transaksi';
            var sT = ss.getSheetByName('Transaksi');
            rows.push(['LAPORAN TRANSAKSI — ' + periode]);
            rows.push(['Koperasi Madrasah Nurul Falah | Dicetak: ' + formatTanggal(new Date(), true, true)]);
            rows.push([]);
            if (sT && sT.getLastRow() > 1) {
                var rawT = sT.getDataRange().getValues();
                rows.push(rawT[0].map(function (h) { return String(h); }));
                for (var i = 1; i < rawT.length; i++) {
                    rows.push(rawT[i].map(safeVal));
                }
            } else {
                rows.push(['Tidak ada data transaksi.']);
            }
        } else if (tipe === 'cicilan') {
            sheetName = 'Cicilan';
            var sC = ss.getSheetByName('Cicilan');
            rows.push(['LAPORAN CICILAN — ' + periode]);
            rows.push(['Koperasi Madrasah Nurul Falah | Dicetak: ' + formatTanggal(new Date(), true, true)]);
            rows.push([]);
            if (sC && sC.getLastRow() > 1) {
                var rawC = sC.getDataRange().getValues();
                rows.push(rawC[0].map(function (h) { return String(h); }));
                for (var j = 1; j < rawC.length; j++) {
                    rows.push(rawC[j].map(safeVal));
                }
            } else {
                rows.push(['Tidak ada data cicilan.']);
            }
        } else {
            throw new Error('Tipe laporan tidak dikenal: ' + tipe);
        }
        return { success: true, data: rows, sheetName: sheetName, rows: rows.length - 1 };
    } catch (e) { return { success: false, message: e.message }; }
}
function generateLaporanSheetFase2(token, tipe, bulan, tahun) {
    try {
        cekAuth(token, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        bulan = Number(bulan) || 0;
        tahun = Number(tahun) || new Date().getFullYear();
        var namaBulan = bulan > 0 ? NAMA_BULAN[bulan - 1] : 'Semua Bulan';
        var sheetName = 'Laporan_' + tipe + '_F2';
        var sL = ss.getSheetByName(sheetName);
        if (sL) ss.deleteSheet(sL);
        sL = ss.insertSheet(sheetName);
        var tglCetak = formatTanggal(new Date(), true, true);
        var periode = namaBulan + ' ' + tahun;
        var lapRes = getLaporanDataFase2(token, bulan, tahun);
        if (!lapRes.success) throw new Error(lapRes.message);
        var d = lapRes.data;
        if (tipe === 'ringkasan') {
            sL.getRange(1, 1).setValue('LAPORAN RINGKASAN KEUANGAN — ' + periode).setFontWeight('bold').setFontSize(14);
            sL.getRange(2, 1).setValue('Koperasi Madrasah Nurul Falah | Dicetak: ' + tglCetak);
            sL.getRange(4, 1, 1, 2).setValues([['KOMPONEN', 'JUMLAH (Rp)']]).setFontWeight('bold').setBackground('#065f46').setFontColor('#ffffff').setHorizontalAlignment('center');
            var rows = [
                ['PEMASUKAN', ''],
                [' Omzet Transaksi Tunai (Selesai)', d.stats.omzet],
                [' Pembayaran Angsuran Bulan Ini', d.stats.pembayaranAngsuran],
                [' Simpanan Masuk Bulan Ini', d.stats.simpananMasuk],
                ['PENGELUARAN', ''],
                [' Penarikan Simpanan Sukarela', d.stats.simpananKeluar],
                ['SIMPANAN (Saldo Keseluruhan)', ''],
                [' Total Simpanan Terhimpun', d.stats.totalSimpanan],
                ['STATISTIK KOPERASI', ''],
                [' Total Transaksi Selesai', d.stats.transaksi],
                [' Anggota Aktif', d.stats.anggotaAktif],
                [' Anggota Baru Periode Ini', d.stats.anggotaBaru],
                [' Cicilan Berjalan', d.stats.cicilanBaru],
                [' Cicilan Lunas', d.stats.cicilanLunas],
            ];
            rows.forEach(function (r, i) {
                sL.appendRow(r);
                if (typeof r[1] === 'number') sL.getRange(sL.getLastRow(), 2).setNumberFormat('#,##0');
                if (r[0] && r[0].indexOf(' ') !== 0 && r[1] === '') {
                    sL.getRange(sL.getLastRow(), 1, 1, 2).setFontWeight('bold').setBackground('#f0fdf4');
                }
            });
            sL.appendRow(['']);
            var r1 = sL.getLastRow() + 1;
            sL.getRange(r1, 1, 1, 2).setValues([['TOP 5 PRODUK TERLARIS', 'OMZET (Rp)']]).setFontWeight('bold').setBackground('#065f46').setFontColor('#ffffff').setHorizontalAlignment('center');
            d.topProduk.forEach(function (p, i) {
                sL.appendRow([(i + 1) + '. ' + p.nama, p.omzet]);
                sL.getRange(sL.getLastRow(), 2).setNumberFormat('#,##0');
                if (i % 2 === 1) sL.getRange(sL.getLastRow(), 1, 1, 2).setBackground('#fafafa');
            });
            sL.setColumnWidth(1, 320);
            sL.setColumnWidth(2, 160);
        } else if (tipe === 'simpanan') {
            var sSp = ss.getSheetByName('Simpanan');
            sL.getRange(1, 1).setValue('LAPORAN SIMPANAN — ' + periode).setFontWeight('bold').setFontSize(14);
            sL.getRange(2, 1).setValue('Koperasi Madrasah Nurul Falah | Dicetak: ' + tglCetak);
            sL.getRange(4, 1, 1, 8).setValues([['ID Simpanan', 'ID Anggota', 'Nama Anggota', 'Jenis', 'Jumlah (Rp)', 'Keterangan', 'Tanggal', 'Oleh']])
                .setFontWeight('bold').setBackground('#065f46').setFontColor('#ffffff').setHorizontalAlignment('center');
            if (sSp && sSp.getLastRow() > 1) {
                var spRows = sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; });
                var totMasuk = 0, totKeluar = 0;
                spRows.forEach(function (r, i) {
                    var jml = Number(r['Jumlah']) || 0;
                    if (r['Jenis'] === 'Tarik_Sukarela') totKeluar += jml; else totMasuk += jml;
                    sL.appendRow([r['ID_Simpanan'], r['ID_Anggota'], r['Nama_Anggota'], r['Jenis'], jml, r['Keterangan'], r['Tgl'], r['Oleh']]);
                    sL.getRange(sL.getLastRow(), 5).setNumberFormat('#,##0');
                    if (i % 2 === 1) sL.getRange(sL.getLastRow(), 1, 1, 8).setBackground('#f0fdf4');
                });
                sL.appendRow(['', '', '', 'Total Masuk', totMasuk, '', '', '']);
                sL.getRange(sL.getLastRow(), 5).setNumberFormat('#,##0').setFontWeight('bold').setFontColor('#16a34a');
                sL.appendRow(['', '', '', 'Total Keluar', totKeluar, '', '', '']);
                sL.getRange(sL.getLastRow(), 5).setNumberFormat('#,##0').setFontWeight('bold').setFontColor('#dc2626');
                sL.appendRow(['', '', '', 'SALDO BERSIH', totMasuk - totKeluar, '', '', '']); sL.getRange(sL.getLastRow(), 1, 1, 8).setFontWeight('bold').setBackground('#d1fae5');
                sL.getRange(sL.getLastRow(), 5).setNumberFormat('#,##0');
            }
        } else {
            return generateLaporanSheet(token, tipe, bulan, tahun);
        }
        sL.autoResizeColumns(1, sL.getLastColumn());
        var ssId = ss.getId(), sheetId = sL.getSheetId();
        var baseUrl = 'https://docs.google.com/spreadsheets/d/' + ssId;
        return {
            success: true, sheetName: sheetName,
            urlPdf: baseUrl + '/export?format=pdf&gid=' + sheetId + '&portrait=false&fitw=true&gridlines=false&printtitle=false&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5',
            urlXlsx: baseUrl + '/export?format=xlsx&gid=' + sheetId,
            urlView: baseUrl + '/edit#gid=' + sheetId
        };
    } catch (e) { return { success: false, message: e.message }; }
}
function getLaporanDataFase2(token, bulan, tahun) {
    if (token === '__internal__') {
        try {
            var ss = SpreadsheetApp.getActiveSpreadsheet();
            return _getLaporanDataInternal(ss, bulan, tahun);
        } catch (e) { return { success: false, message: e.message }; }
    }
    try {
        cekIzin(token, 'lihat_laporan');
    } catch (e) {
        try { cekAuth(token, ['Admin']); } catch (e2) { return { success: false, message: e2.message }; }
    }
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        return _getLaporanDataInternal(ss, bulan, tahun);
    } catch (e) { return { success: false, message: e.message }; }
}
function _getLaporanDataInternal(ss, bulan, tahun) {
    var sT = ss.getSheetByName('Transaksi');
    var sDt = ss.getSheetByName('Detail_Transaksi');
    var sC = ss.getSheetByName('Cicilan');
    var sAn = ss.getSheetByName('Angsuran');
    var sA = ss.getSheetByName('Anggota');
    var sP = ss.getSheetByName('Produk');
    var sSp = ss.getSheetByName('Simpanan');
    bulan = Number(bulan) || 0; tahun = Number(tahun) || new Date().getFullYear();
    var stats = {
        transaksi: 0, omzet: 0, cicilanBaru: 0, anggotaAktif: 0,
        pembayaranAngsuran: 0, simpananMasuk: 0, simpananKeluar: 0,
        totalSimpanan: 0, anggotaBaru: 0, cicilanLunas: 0
    };
    var rawT, iTgl, iTot, iStT;
    if (sT && sT.getLastRow() > 1) {
        rawT = sT.getDataRange().getValues();
        var HT = rawT[0]; iTgl = HT.indexOf('Tgl_Transaksi'); iTot = HT.indexOf('Total'); iStT = HT.indexOf('Status');
        var filtT = rawT.slice(1).filter(function (r) {
            if (!r[0]) return false;
            var tgl = String(r[iTgl] || ''); var yr = tgl.length >= 4 ? parseInt(tgl.slice(-4)) : 0;
            var parts = tgl.split(' '); var bln = parts.length >= 2 ? NAMA_BULAN.indexOf(parts[1]) + 1 : 0;
            if (bln === 0 && parts.length >= 3) bln = NAMA_BULAN.indexOf(parts[2]) + 1;
            return (tahun === 0 || yr === tahun) && (bulan === 0 || bln === bulan) && String(r[iStT]).trim() === 'Selesai';
        });
        stats.transaksi = filtT.length;
        stats.omzet = filtT.reduce(function (s, r) { return s + (Number(r[iTot]) || 0); }, 0);
    }
    if (sAn && sAn.getLastRow() > 1) {
        var rawAn = sheetToObjects(sAn).filter(function (r) {
            if (!r['ID_Angsuran'] || String(r['Status_Bayar'] || '').trim() !== 'Lunas') return false;
            var tgl = String(r['Tgl_Bayar'] || ''); var yr = tgl.length >= 4 ? parseInt(tgl.slice(-4)) : 0;
            var parts = tgl.split(' '); var bln = parts.length >= 2 ? NAMA_BULAN.indexOf(parts[1]) + 1 : 0;
            if (bln === 0 && parts.length >= 3) bln = NAMA_BULAN.indexOf(parts[2]) + 1;
            return (tahun === 0 || yr === tahun) && (bulan === 0 || bln === bulan);
        });
        stats.pembayaranAngsuran = rawAn.reduce(function (s, r) { return s + (Number(r['Jumlah_Tagihan']) || 0); }, 0);
    }
    if (sSp && sSp.getLastRow() > 1) {
        var rawSp = sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; });
        var tP = 0, tW = 0, tS = 0;
        rawSp.forEach(function (r) {
            var jml = Number(r['Jumlah']) || 0; var jenis = String(r['Jenis'] || '');
            if (jenis === 'Pokok') tP += jml; else if (jenis === 'Wajib') tW += jml;
            else if (jenis === 'Sukarela') tS += jml; else if (jenis === 'Tarik_Sukarela') tS -= jml;
            var tgl = String(r['Tgl'] || ''); var yr = tgl.length >= 4 ? parseInt(tgl.slice(-4)) : 0;
            var parts = tgl.split(' '); var bln = parts.length >= 2 ? NAMA_BULAN.indexOf(parts[1]) + 1 : 0;
            if ((tahun === 0 || yr === tahun) && (bulan === 0 || bln === bulan)) {
                if (jenis === 'Tarik_Sukarela') stats.simpananKeluar += jml; else stats.simpananMasuk += jml;
            }
        });
        stats.totalSimpanan = tP + tW + Math.max(0, tS);
    }
    if (sC && sC.getLastRow() > 1) {
        var rawC = sheetToObjects(sC).filter(function (r) { return r['ID_Cicilan']; });
        stats.cicilanBaru = rawC.filter(function (r) { return r['Status'] === 'Berjalan'; }).length;
        stats.cicilanLunas = rawC.filter(function (r) { return r['Status'] === 'Lunas'; }).length;
    }
    if (sA && sA.getLastRow() > 1) {
        var rawA = sA.getDataRange().getValues(); var HA = rawA[0];
        var iStA = HA.indexOf('Status'), iTgl2 = HA.indexOf('Tgl_Daftar');
        var rowsA = rawA.slice(1).filter(function (r) { return r[0] && r[iStA] !== 'Dihapus'; });
        stats.anggotaAktif = rowsA.filter(function (r) { return r[iStA] === 'Aktif'; }).length;
        stats.anggotaBaru = rowsA.filter(function (r) {
            var tgl = String(r[iTgl2] || ''); var yr = tgl.length >= 4 ? parseInt(tgl.slice(-4)) : 0;
            var parts = tgl.split(' '); var bln = parts.length >= 2 ? NAMA_BULAN.indexOf(parts[1]) + 1 : 0;
            return (tahun === 0 || yr === tahun) && (bulan === 0 || bln === bulan);
        }).length;
    }
    var now = new Date(); var omzetBulanan = [];
    for (var m = 11; m >= 0; m--) {
        var tgt = new Date(now.getFullYear(), now.getMonth() - m, 1);
        var label = NAMA_BULAN[tgt.getMonth()].substring(0, 3) + ' ' + tgt.getFullYear();
        omzetBulanan.push({ label: label, omzet: 0, bln: tgt.getMonth() + 1, thn: tgt.getFullYear() });
    }
    if (rawT) {
        rawT.slice(1).filter(function (r) { return r[0] && String(r[iStT]).trim() === 'Selesai'; }).forEach(function (r) {
            var tgl = String(r[iTgl] || ''); var yr = tgl.length >= 4 ? parseInt(tgl.slice(-4)) : 0;
            var parts = tgl.split(' '); var bln = parts.length >= 2 ? NAMA_BULAN.indexOf(parts[1]) + 1 : 0;
            if (bln === 0 && parts.length >= 3) bln = NAMA_BULAN.indexOf(parts[2]) + 1;
            omzetBulanan.forEach(function (ob) { if (ob.bln === bln && ob.thn === yr) ob.omzet += (Number(r[iTot]) || 0); });
        });
    }
    var topProduk = [];
    if (sDt && sDt.getLastRow() > 1) {
        var rawDt = sDt.getDataRange().getValues(); var HDt = rawDt[0];
        var iNm = HDt.indexOf('Nama_Produk'), iJm = HDt.indexOf('Jumlah'), iSb = HDt.indexOf('Subtotal');
        var prodMap = {};
        rawDt.slice(1).filter(function (r) { return r[0]; }).forEach(function (r) {
            var nm = String(r[iNm] || '—'); if (!prodMap[nm]) prodMap[nm] = { nama: nm, jumlah: 0, omzet: 0 };
            prodMap[nm].jumlah += Number(r[iJm]) || 0; prodMap[nm].omzet += Number(r[iSb]) || 0;
        });
        topProduk = Object.keys(prodMap).map(function (k) { return prodMap[k]; })
            .sort(function (a, b) { return b.omzet - a.omzet; }).slice(0, 5);
    }
    var statusCicilan = { Pending: 0, Berjalan: 0, Lunas: 0, Ditolak: 0, Dibatalkan: 0 };
    if (sC && sC.getLastRow() > 1) sheetToObjects(sC).filter(function (r) { return r['ID_Cicilan']; })
        .forEach(function (r) { var st = String(r['Status'] || ''); if (statusCicilan.hasOwnProperty(st)) statusCicilan[st]++; });
    var stokRendah = [];
    if (sP && sP.getLastRow() > 1) stokRendah = sheetToObjects(sP)
        .filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif' && Number(r['Stok']) < 10; })
        .map(function (r) { return { nama: r['Nama'], stok: Number(r['Stok']) }; })
        .sort(function (a, b) { return a.stok - b.stok; }).slice(0, 5);
    var komposisiPemasukan = { omzetTunai: stats.omzet, pembayaranAngsuran: stats.pembayaranAngsuran, simpananMasuk: stats.simpananMasuk };
    return { success: true, data: { stats: stats, omzetBulanan: omzetBulanan, topProduk: topProduk, statusCicilan: statusCicilan, stokRendah: stokRendah, komposisiPemasukan: komposisiPemasukan } };
}
function _rowLaporan(label, val, bg) {
    return '<tr><td style="padding:8px 12px;background:' + bg + ';font-size:13px;border-radius:4px">' + label + '</td><td style="padding:8px 12px;font-weight:bold;font-size:13px;text-align:right">' + val + '</td></tr>';
}
function exportCSV(tok, tipe) {
    try {
        cekIzin(tok, 'export_data');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var rows = [];
        var sheetName = '';
        if (tipe === 'anggota') {
            sheetName = 'Anggota';
            var sA = ss.getSheetByName('Anggota');
            if (sA) {
                var rawA = sA.getDataRange().getValues();
                var HA = rawA[0];
                var excludeCols = ['Password_Hash', 'Reset_Token', 'Reset_Expiry'];
                var keepIdx = HA.map(function (h, i) { return excludeCols.indexOf(h) === -1 ? i : -1; }).filter(function (i) { return i !== -1; });
                rows = rawA.map(function (r) { return keepIdx.map(function (i) { return safeVal(r[i]); }); });
            }
        } else if (tipe === 'produk') {
            sheetName = 'Produk';
            var sP = ss.getSheetByName('Produk');
            if (sP) rows = sP.getDataRange().getValues().map(function (r) { return r.map(safeVal); });
        } else if (tipe === 'transaksi') {
            sheetName = 'Transaksi';
            var sT = ss.getSheetByName('Transaksi');
            if (sT) rows = sT.getDataRange().getValues().map(function (r) { return r.map(safeVal); });
        } else if (tipe === 'simpanan') {
            sheetName = 'Simpanan';
            var sSp = ss.getSheetByName('Simpanan');
            if (sSp) rows = sSp.getDataRange().getValues().map(function (r) { return r.map(safeVal); });
        } else if (tipe === 'poin') {
            sheetName = 'Poin_Anggota';
            var sPoin = ss.getSheetByName('Poin_Anggota');
            if (sPoin) rows = sPoin.getDataRange().getValues().map(function (r) { return r.map(safeVal); });
        } else {
            throw new Error('Tipe ekspor tidak dikenal: ' + tipe);
        }
        if (!rows.length) return { success: true, data: [], sheetName: sheetName, message: 'Tidak ada data.' };
        logAktivitas_({ id: 'system', nama: 'Admin', role: 'Admin' }, 'EXPORT_XLSX', sheetName,
            'Export XLSX ' + tipe + ' (' + (rows.length - 1) + ' baris)', 'Sukses');
        return {
            success: true,
            data: rows,
            sheetName: sheetName,
            filename: sheetName + '_' + Utilities.formatDate(new Date(), ZONA_WIB, 'yyyyMMdd') + '.xlsx',
            rows: rows.length - 1
        };
    } catch (e) { return { success: false, message: e.message }; }
}
