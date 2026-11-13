function getAnalitikLanjutan(tok, bulan, tahun) {
    try {
        cekIzin(tok, 'lihat_analitik');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        bulan = Number(bulan) || 0;
        tahun = Number(tahun) || new Date().getFullYear();
        var cohort = _getCohort(ss);
        var forecasting = _getForecastingStok(ss);
        var heatmap = _getHeatmap(ss, bulan, tahun);
        var ringkasan = _getRingkasanEksekutif(ss, bulan, tahun);
        return { success: true, data: { cohort: cohort, forecasting: forecasting, heatmap: heatmap, ringkasan: ringkasan } };
    } catch (e) { return { success: false, message: e.message }; }
}
function _getCohort(ss) {
    try {
        var sA = ss.getSheetByName('Anggota');
        var sT = ss.getSheetByName('Transaksi');
        if (!sA) return [];
        var now = new Date();
        var bulanMax = parseInt(getKonfigurasi_('cohort_bulan_max')) || 6;
        var cohortMap = {};
        sheetToObjects(sA).filter(function (r) { return r['ID_Anggota'] && r['Status'] !== 'Dihapus'; })
            .forEach(function (a) {
                var tgl = String(a['Tgl_Daftar'] || '');
                if (!tgl) return;
                var parts = tgl.split(' ');
                if (parts.length < 3) return;
                var bln = NAMA_BULAN.indexOf(parts[1]);
                var thn = parseInt(parts[2] || parts[parts.length - 1]);
                if (bln === -1 || isNaN(thn)) return;
                var key = thn + '-' + String(bln + 1).padStart(2, '0');
                if (!cohortMap[key]) cohortMap[key] = { label: NAMA_BULAN[bln].substring(0, 3) + ' ' + thn, anggota: [], total: 0 };
                cohortMap[key].anggota.push(a['ID_Anggota']);
                cohortMap[key].total++;
            });
        var trxByAnggota = {};
        if (sT && sT.getLastRow() > 1) {
            sheetToObjects(sT).filter(function (r) { return r['ID_Transaksi'] && r['Status'] === 'Selesai'; })
                .forEach(function (t) {
                    var id = t['ID_Anggota'];
                    var tgl = String(t['Tgl_Transaksi'] || '');
                    if (!id || !tgl) return;
                    var parts = tgl.split(' ');
                    var bln = NAMA_BULAN.indexOf(parts[1]);
                    var thn = parseInt(parts[2] || parts[parts.length - 1]);
                    if (bln === -1) return;
                    var mk = thn + '-' + String(bln + 1).padStart(2, '0');
                    if (!trxByAnggota[id]) trxByAnggota[id] = {};
                    trxByAnggota[id][mk] = (trxByAnggota[id][mk] || 0) + 1;
                });
        }
        var result = Object.keys(cohortMap).sort().slice(-bulanMax).map(function (ck) {
            var c = cohortMap[ck];
            var retensi = [];
            for (var m = 0; m < bulanMax; m++) {
                var targetDate = new Date(parseInt(ck.split('-')[0]), parseInt(ck.split('-')[1]) - 1 + m, 1);
                if (targetDate > now) break;
                var mk = targetDate.getFullYear() + '-' + String(targetDate.getMonth() + 1).padStart(2, '0');
                var aktif = c.anggota.filter(function (id) { return trxByAnggota[id] && trxByAnggota[id][mk]; }).length;
                retensi.push({ bulanKe: m, pct: c.total > 0 ? Math.round((aktif / c.total) * 100) : 0, aktif: aktif });
            }
            return { key: ck, label: c.label, total: c.total, retensi: retensi };
        });
        return result;
    } catch (e) { Logger.log('_getCohort error: ' + e.message); return []; }
}
function _getForecastingStok(ss) {
    try {
        var sPr = ss.getSheetByName('Produk');
        var sDt = ss.getSheetByName('Detail_Transaksi');
        var sT = ss.getSheetByName('Transaksi');
        if (!sPr) return [];
        var nBulan = parseInt(getKonfigurasi_('stok_forecast_bulan')) || 3;
        var now = new Date();
        var penjualanMap = {};
        if (sDt && sT && sDt.getLastRow() > 1 && sT.getLastRow() > 1) {
            var selesaiTrx = {};
            sheetToObjects(sT).filter(function (r) { return r['ID_Transaksi'] && r['Status'] === 'Selesai'; })
                .forEach(function (t) {
                    var tgl = String(t['Tgl_Transaksi'] || '');
                    var parts = tgl.split(' ');
                    var bln = NAMA_BULAN.indexOf(parts[1]);
                    var thn = parseInt(parts[2] || parts[parts.length - 1]);
                    if (bln === -1) return;
                    var diffBulan = (now.getFullYear() - thn) * 12 + (now.getMonth() - bln);
                    if (diffBulan >= 0 && diffBulan < nBulan) selesaiTrx[t['ID_Transaksi']] = true;
                });
            sheetToObjects(sDt).filter(function (r) { return r['ID_Transaksi'] && selesaiTrx[r['ID_Transaksi']]; })
                .forEach(function (d) {
                    var pid = String(d['ID_Produk'] || '');
                    penjualanMap[pid] = (penjualanMap[pid] || 0) + (Number(d['Jumlah']) || 0);
                });
        }
        return sheetToObjects(sPr)
            .filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif'; })
            .map(function (p) {
                var stok = Number(p['Stok']) || 0;
                var terjual = penjualanMap[String(p['ID_Produk'])] || 0;
                var rataPerBulan = nBulan > 0 ? terjual / nBulan : 0;
                var hariHabis = rataPerBulan > 0 ? Math.round((stok / rataPerBulan) * 30) : null;
                var statusForecast = hariHabis === null ? 'aman' : (hariHabis <= 14 ? 'kritis' : (hariHabis <= 30 ? 'waspada' : 'aman'));
                return {
                    id: p['ID_Produk'], nama: String(p['Nama'] || '—'), stok: stok,
                    terjual3Bln: terjual, rataPerBulan: Math.round(rataPerBulan * 10) / 10,
                    hariHabis: hariHabis, statusForecast: statusForecast
                };
            }).sort(function (a, b) {
                var ord = { kritis: 0, waspada: 1, aman: 2 };
                return (ord[a.statusForecast] || 9) - (ord[b.statusForecast] || 9);
            }).slice(0, 20);
    } catch (e) { Logger.log('_getForecastingStok error: ' + e.message); return []; }
}
function _getHeatmap(ss, bulan, tahun) {
    try {
        var sT = ss.getSheetByName('Transaksi');
        if (!sT || sT.getLastRow() <= 1) return { grid: [], maxVal: 0 };
        var grid = [];
        for (var d = 0; d < 7; d++) { grid.push([]); for (var h = 0; h < 24; h++) grid[d].push(0); }
        sheetToObjects(sT).filter(function (r) { return r['ID_Transaksi'] && r['Status'] === 'Selesai'; })
            .forEach(function (t) {
                var tgl = String(t['Tgl_Transaksi'] || '');
                if (!tgl) return;
                var parts = tgl.split(' ');
                var bln = NAMA_BULAN.indexOf(parts[2]);
                var thn = parseInt(parts[3]);
                if ((bulan && bln + 1 !== bulan) || (tahun && thn !== tahun)) return;
                var timeParts = (parts[4] || '00:00:00').split(':');
                var jam = parseInt(timeParts[0] || 0);
                var dayParts = (parts[0] || '').replace(',', '');
                var hari = NAMA_HARI.indexOf(dayParts);
                if (hari === -1) hari = 0;
                if (jam >= 0 && jam < 24 && hari >= 0 && hari < 7) grid[hari][jam]++;
            });
        var maxVal = 0;
        grid.forEach(function (row) { row.forEach(function (v) { if (v > maxVal) maxVal = v; }); });
        return { grid: grid, maxVal: maxVal };
    } catch (e) { Logger.log('_getHeatmap error: ' + e.message); return { grid: [], maxVal: 0 }; }
}
function _getRingkasanEksekutif(ss, bulan, tahun) {
    try {
        var lapRes = getLaporanDataFase2('__internal__', bulan, tahun);
        if (!lapRes.success) return {};
        var d = lapRes.data;
        var blnPrev = bulan > 1 ? bulan - 1 : 12;
        var thnPrev = bulan > 1 ? tahun : tahun - 1;
        var lapPrev = getLaporanDataFase2('__internal__', blnPrev, thnPrev);
        var prev = lapPrev.success ? lapPrev.data.stats : {};
        var delta = function (curr, prevVal) {
            if (!prevVal || prevVal === 0) return null;
            return Math.round(((curr - prevVal) / prevVal) * 100);
        };
        return {
            omzet: d.stats.omzet, deltaOmzet: delta(d.stats.omzet, prev.omzet),
            transaksi: d.stats.transaksi, deltaTrx: delta(d.stats.transaksi, prev.transaksi),
            anggotaBaru: d.stats.anggotaBaru, deltaAnggota: delta(d.stats.anggotaBaru, prev.anggotaBaru),
            simpanan: d.stats.totalSimpanan,
            cicilanBerjalan: d.stats.cicilanBaru,
            topProduk: d.topProduk ? d.topProduk[0] : null,
            stokKritis: d.stokRendah ? d.stokRendah.filter(function (p) { return p.stok === 0; }).length : 0,
        };
    } catch (e) { return {}; }
}
function kirimLaporanEksekutif() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var now = new Date();
        var bulanLalu = now.getMonth() === 0 ? 12 : now.getMonth();
        var tahunLalu = now.getMonth() === 0 ? now.getFullYear() - 1 : now.getFullYear();
        var namaBulan = NAMA_BULAN[bulanLalu - 1];
        var emailTujuan = getKonfigurasi_('laporan_eksekutif_email') || getKonfigurasi_('email_admin');
        if (!emailTujuan) { Logger.log('kirimLaporanEksekutif: email tujuan tidak diatur.'); return; }
        var lRes = _getLaporanDataInternal(ss, bulanLalu, tahunLalu);
        if (!lRes.success) { Logger.log('kirimLaporanEksekutif: laporan gagal: ' + lRes.message); return; }
        var d = lRes.data; var s = d.stats;
        var deltaOmzet = '';
        try {
            var lPrev = _getLaporanDataInternal(ss, bulanLalu > 1 ? bulanLalu - 1 : 12, bulanLalu > 1 ? tahunLalu : tahunLalu - 1);
            if (lPrev.success && lPrev.data.stats.omzet > 0) {
                var pct = Math.round(((s.omzet - lPrev.data.stats.omzet) / lPrev.data.stats.omzet) * 100);
                deltaOmzet = ' (' + (pct >= 0 ? '+' : '') + pct + '% vs bln lalu)';
            }
        } catch (ex) { }
        var topProdukLine = d.topProduk.length ? d.topProduk[0].nama + ' (' + formatRpGs_(d.topProduk[0].omzet) + ')' : '—';
        var stokKritis = d.stokRendah.filter(function (p) { return p.stok === 0; });
        var html = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:auto">' +
            '<div style="background:#047857;color:white;padding:24px;border-radius:12px 12px 0 0">' +
            '<h1 style="margin:0;font-size:20px">📊 Laporan Eksekutif Bulanan</h1>' +
            '<p style="margin:4px 0 0;opacity:.8">' + NAMA_KOPERASI + ' Â· ' + namaBulan + ' ' + tahunLalu + '</p>' +
            '</div>' +
            '<div style="background:#f9fafb;padding:24px;border-radius:0 0 12px 12px">' +
            '<h2 style="color:#1f2937;font-size:16px;margin:0 0 16px">💰 Ringkasan Keuangan</h2>' +
            '<table style="width:100%;border-collapse:collapse">' +
            _rowLaporan('Omzet Transaksi', formatRpGs_(s.omzet) + deltaOmzet, '#d1fae5') +
            _rowLaporan('Pembayaran Angsuran', formatRpGs_(s.pembayaranAngsuran), '#dbeafe') +
            _rowLaporan('Simpanan Masuk', formatRpGs_(s.simpananMasuk), '#fef3c7') +
            _rowLaporan('Total Simpanan', formatRpGs_(s.totalSimpanan), '#ede9fe') +
            _rowLaporan('Total Transaksi', s.transaksi + ' transaksi', '#f0fdf4') +
            _rowLaporan('Anggota Aktif', s.anggotaAktif + ' anggota', '#f0fdf4') +
            _rowLaporan('Anggota Baru', (s.anggotaBaru || 0) + ' anggota baru', '#fef9c3') +
            _rowLaporan('Cicilan Berjalan', s.cicilanBaru + ' cicilan', '#fff7ed') +
            _rowLaporan('Produk Terlaris', topProdukLine, '#ecfdf5') +
            '</table>' +
            (stokKritis.length ? '<div style="margin-top:16px;background:#fef2f2;border:1px solid #fca5a5;border-radius:8px;padding:12px"><b style="color:#dc2626">⚠️ Stok Habis (' + stokKritis.length + ' produk):</b> ' + stokKritis.map(function (p) { return p.nama; }).join(', ') + '</div>' : '') +
            '<p style="margin-top:16px;font-size:12px;color:#9ca3af">Email ini dikirim otomatis tanggal 1 setiap bulan. Â· ' + NAMA_KOPERASI + '</p>' +
            '</div></div>';
        GmailApp.sendEmail(emailTujuan,
            '[' + NAMA_KOPERASI + '] 📊 Laporan Eksekutif — ' + namaBulan + ' ' + tahunLalu,
            'Laporan eksekutif terlampir. Buka email dalam format HTML untuk tampilan terbaik.',
            { htmlBody: html, name: NAMA_KOPERASI });
        Logger.log('kirimLaporanEksekutif: terkirim ke ' + emailTujuan);
    } catch (e) { Logger.log('kirimLaporanEksekutif error: ' + e.message); }
}
