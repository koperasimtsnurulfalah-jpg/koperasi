function setupTriggers() {
    try {
        ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
        ScriptApp.newTrigger('cekJatuhTempoHarian')
            .timeBased().everyDays(1).atHour(8).create();
        ScriptApp.newTrigger('cekStokKritis')
            .timeBased().everyDays(1).atHour(9).create();
        ScriptApp.newTrigger('backupOtomatis')
            .timeBased().everyWeeks(1)
            .onWeekDay(ScriptApp.WeekDay.MONDAY)
            .atHour(1).create();
        ScriptApp.newTrigger('resetPoinTahunan')
            .timeBased().onMonthDay(1).atHour(0).nearMinute(30)
            .inTimezone('Asia/Jakarta').create();
        ScriptApp.newTrigger('hadiahPoinSimpananBulanan')
            .timeBased().onMonthDay(1).atHour(1).nearMinute(0)
            .inTimezone('Asia/Jakarta').create();
        ScriptApp.newTrigger('cekUlangTahunVoucher')
            .timeBased().everyDays(1).atHour(7)
            .inTimezone('Asia/Jakarta').create();
        ScriptApp.newTrigger('sinkronkanStatusProgramSelesai_')
            .timeBased().everyDays(1).atHour(0)
            .inTimezone('Asia/Jakarta').create();
        Logger.log('Triggers berhasil dipasang.');
        return { success: true, message: 'Triggers berhasil dipasang: cekJatuhTempoHarian (08:00), cekStokKritis (09:00), backupOtomatis (Senin 01:00), resetPoinTahunan (tgl 1 Jan 00:30 WIB, monthly w/ guard), hadiahPoinSimpananBulanan (tgl 1 tiap bulan 01:00 WIB), cekUlangTahunVoucher (07:00 WIB), sinkronkanStatusProgramSelesai_ (00:00 WIB).' };
    } catch (e) {
        Logger.log('setupTriggers error: ' + e.message);
        return { success: false, message: e.message };
    }
}
function cekJatuhTempoHarian() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA2 = ss.getSheetByName('Angsuran');
        var sC = ss.getSheetByName('Cicilan');
        var sAnggota = ss.getSheetByName('Anggota');
        if (!sA2 || !sC || !sAnggota) return;
        var today = new Date();
        var tglHariIni = formatTanggal(today);
        var tgl3Hari = formatTanggal(new Date(today.getTime() + 3 * 24 * 60 * 60 * 1000));
        var rawAng = sheetToObjects(sA2);
        var rawCic = sheetToObjects(sC);
        var rawAngg = sheetToObjects(sAnggota);
        var emailAdmin = getEmailAdmin_();
        rawAng.forEach(function (ang) {
            if (String(ang['Status_Bayar']).trim() === 'Lunas') return;
            var tglJT = String(ang['Tgl_Jatuh_Tempo'] || '').trim();
            if (!tglJT) return;
            if (tglJT <= tgl3Hari && tglJT >= tglHariIni) {
                var cicilanData = rawCic.find(function (c) { return c['ID_Cicilan'] === ang['ID_Cicilan']; });
                if (!cicilanData || cicilanData['Status'] !== 'Berjalan') return;
                var anggData = rawAngg.find(function (a) { return a['ID_Anggota'] === cicilanData['ID_Anggota']; });
                if (!anggData) return;
                var emailMbr = String(anggData['Email'] || '');
                if (!emailMbr) return;
                try {
                    kirimEmailReminderAngsuran_(emailMbr, String(anggData['Nama_Lengkap'] || ''),
                        String(cicilanData['Nama_Produk'] || ''), Number(ang['Jumlah_Tagihan']) || 0, tglJT, ang['ID_Angsuran']);
                    tambahNotifikasiInternal_(ss, cicilanData['ID_Anggota'], '⏰ Reminder Angsuran',
                        'Angsuran cicilan "' + cicilanData['Nama_Produk'] + '" sebesar Rp ' +
                        (Number(ang['Jumlah_Tagihan']) || 0).toLocaleString('id-ID') + ' jatuh tempo pada ' + tglJT + '.', 'PERINGATAN');
                } catch (ex) { Logger.log('Reminder angsuran error: ' + ex.message); }
            }
        });
        var menunggak = rawAng.filter(function (ang) {
            if (String(ang['Status_Bayar']).trim() === 'Lunas') return false;
            var tglJT = String(ang['Tgl_Jatuh_Tempo'] || '').trim();
            return tglJT && tglJT < tglHariIni;
        });
        if (menunggak.length && emailAdmin) {
            var listMenunggak = menunggak.map(function (ang) {
                var cicilanData = rawCic.find(function (c) { return c['ID_Cicilan'] === ang['ID_Cicilan']; });
                return '- ' + ang['ID_Angsuran'] + ' | ' + (cicilanData ? cicilanData['Nama_Anggota'] : '?') +
                    ' | ' + (cicilanData ? cicilanData['Nama_Produk'] : '?') + ' | Jatuh tempo: ' + ang['Tgl_Jatuh_Tempo'];
            }).join('\n');
            try {
                GmailApp.sendEmail(emailAdmin,
                    '[Koperasi NF] ⚠️ ' + menunggak.length + ' Angsuran Menunggak — ' + tglHariIni,
                    'Assalamualaikum Admin,\n\nBerikut daftar angsuran yang menunggak (lewat jatuh tempo):\n\n' +
                    listMenunggak + '\n\nMohon segera ditindaklanjuti.\n\nWassalamualaikum,\nSistem Koperasi NF'
                );
            } catch (ex) { }
        }
        Logger.log('cekJatuhTempoHarian selesai.');
    } catch (e) { Logger.log('cekJatuhTempoHarian error: ' + e.message); }
}
function cekStokKritis() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPr = ss.getSheetByName('Produk');
        var emailAdmin = getEmailAdmin_();
        if (!sPr || !emailAdmin) return;
        var threshold = parseInt(getKonfigurasi_('stok_kritis_threshold')) || STOK_KRITIS;
        var kritisList = sheetToObjects(sPr)
            .filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif' && Number(r['Stok']) < threshold; })
            .map(function (r) { return { nama: r['Nama'], stok: Number(r['Stok']), id: r['ID_Produk'] }; })
            .sort(function (a, b) { return a.stok - b.stok; });
        if (kritisList.length) {
            kirimEmailAlertStokKritis_(emailAdmin, kritisList);
        }
        Logger.log('cekStokKritis selesai. ' + kritisList.length + ' produk kritis.');
    } catch (e) { Logger.log('cekStokKritis error: ' + e.message); }
}
function resetPoinTahunan() {
    var sesiSistem = { id: 'SISTEM', nama: 'Sistem', role: 'Sistem' };
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var bulanWib = parseInt(Utilities.formatDate(new Date(), ZONA_WIB, 'M'), 10);
        var hariWib = parseInt(Utilities.formatDate(new Date(), ZONA_WIB, 'd'), 10);
        var tahunWib = parseInt(Utilities.formatDate(new Date(), ZONA_WIB, 'yyyy'), 10);
        if (bulanWib !== 1 || hariWib !== 1) {
            Logger.log('resetPoinTahunan: skipped — bukan 1 Januari (tanggal saat ini ' +
                hariWib + '/' + bulanWib + '/' + tahunWib + ' WIB).');
            return;
        }
        if (cekResetSudahDijalankanHariIni_(ss, tahunWib)) {
            Logger.log('resetPoinTahunan: skipped — sudah dijalankan hari ini (tahun ' +
                tahunWib + ').');
            return;
        }
        withLock_(function () {
            if (cekResetSudahDijalankanHariIni_(ss, tahunWib)) {
                Logger.log('resetPoinTahunan: skipped (in-lock) — sudah dijalankan hari ini.');
                return;
            }
            _resetPoinTahunanCore_(ss, tahunWib, sesiSistem);
        }, 60000);
    } catch (e) {
        Logger.log('resetPoinTahunan error: ' + e.message);
    }
}
