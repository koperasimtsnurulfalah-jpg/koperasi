function bulatkanPoin_(n) {
    var v = Math.round((Number(n) || 0) * 100) / 100;
    if (!isFinite(v)) v = 0;
    return v;
}
// ---------------------------------------------------------------------------
// Hadiah poin bulanan — top saldo simpanan sukarela (trigger tgl 1 tiap bulan)
// Bulan aktif: Feb, Mar, Apr, Mei, Jun, Agu, Sep, Okt, Nov, Des
//   (Jan & Jul dikecualikan — Jan = reset tahunan, Jul bebas)
// Peringkat & hadiah:
//   #1              → 15 poin  (satu atau lebih anggota berbagi saldo tertinggi)
//   #2              → 10 poin
//   #3              →  5 poin
//   #4 dst (sisa)   →  1.25 poin
// ---------------------------------------------------------------------------
function hadiahPoinSimpananBulanan() {
    var sesiSistem = { id: 'SISTEM', nama: 'Sistem', role: 'Sistem' };
    try {
        var now      = new Date();
        var bulan    = parseInt(Utilities.formatDate(now, ZONA_WIB, 'M'), 10);
        var hari     = parseInt(Utilities.formatDate(now, ZONA_WIB, 'd'), 10);
        var thnBulan = Utilities.formatDate(now, ZONA_WIB, 'yyyy-MM');

        // Guard 1: hanya berjalan pada tanggal 1
        if (hari !== 1) {
            Logger.log('hadiahPoinSimpananBulanan: skip — bukan tanggal 1 (' + hari + ').');
            return;
        }
        // Guard 2: daftar bulan aktif (Januari=1, Juli=7 dikecualikan)
        var BULAN_AKTIF = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12];
        if (BULAN_AKTIF.indexOf(bulan) === -1) {
            Logger.log('hadiahPoinSimpananBulanan: skip — bulan ' + bulan + ' bukan bulan aktif.');
            return;
        }
        // Guard 3: idempotency — cek apakah sudah dijalankan bulan ini
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sLA = ss.getSheetByName('Log_Aktivitas');
        if (sLA && sLA.getLastRow() > 1) {
            var rawLA = sLA.getDataRange().getValues();
            var H = rawLA[0];
            var iW = H.indexOf('Waktu'), iA = H.indexOf('Aksi'), iD = H.indexOf('Detail'), iS = H.indexOf('Status');
            for (var ri = rawLA.length - 1; ri >= 1; ri--) {
                var row = rawLA[ri];
                if (String(row[iA] || '') !== 'HADIAH_POIN_SIMPANAN') continue;
                if (String(row[iS] || '') !== 'Sukses') continue;
                if (String(row[iD] || '').indexOf(thnBulan) !== -1) {
                    Logger.log('hadiahPoinSimpananBulanan: skip — sudah dijalankan untuk ' + thnBulan + '.');
                    return;
                }
            }
        }

        // Ambil data anggota aktif + saldo simpanan sukarela
        var sA  = ss.getSheetByName('Anggota');
        var sSp = ss.getSheetByName('Simpanan');
        if (!sA || !sSp) {
            Logger.log('hadiahPoinSimpananBulanan: sheet Anggota/Simpanan tidak ditemukan.');
            return;
        }
        var rawSp = sSp.getLastRow() > 1
            ? sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; })
            : [];
        var anggotaAktif = sheetToObjects(sA).filter(function (r) {
            return r['ID_Anggota'] && r['Status'] === 'Aktif';
        });

        // Hitung saldo sukarela tiap anggota
        var daftarSaldo = anggotaAktif.map(function (a) {
            var saldo = hitungSaldoSimpanan_(rawSp, a['ID_Anggota']);
            return {
                id:    a['ID_Anggota'],
                nama:  a['Nama_Lengkap'] || '',
                saldo: Math.max(0, saldo.sukarela || 0)
            };
        }).filter(function (a) { return a.saldo > 0; })
          .sort(function (a, b) { return b.saldo - a.saldo; });

        if (!daftarSaldo.length) {
            Logger.log('hadiahPoinSimpananBulanan: tidak ada anggota dengan saldo sukarela > 0.');
            logAktivitas_(sesiSistem, 'HADIAH_POIN_SIMPANAN', 'Poin',
                thnBulan + ' — tidak ada penerima (saldo semua 0)', 'Sukses');
            return;
        }

        // Kelompokkan anggota ke dalam "rank group" berdasarkan saldo unik
        // Saldo yang sama = rank yang sama (tied ranking)
        var rankGroups = []; // [ { saldo, members:[] }, ... ] urut dari terbesar
        daftarSaldo.forEach(function (a) {
            var last = rankGroups.length ? rankGroups[rankGroups.length - 1] : null;
            if (last && last.saldo === a.saldo) {
                last.members.push(a);
            } else {
                rankGroups.push({ saldo: a.saldo, members: [a] });
            }
        });

        // Tabel hadiah: posisi rank-group ke berapa → poin
        // Index 0 = tertinggi pertama, 1 = kedua, 2 = ketiga, 3+ = selebihnya
        var POIN_HADIAH = [15, 10, 5, 1.25];
        var NAMA_BULAN_ID = ['Januari','Februari','Maret','April','Mei','Juni',
                             'Juli','Agustus','September','Oktober','November','Desember'];
        var labelBulan = NAMA_BULAN_ID[bulan - 1];

        var totalPenerima = 0;
        var totalPoinDibagikan = 0;
        var ringkasan = [];

        rankGroups.forEach(function (group, rankIdx) {
            var poin = rankIdx < 3 ? POIN_HADIAH[rankIdx] : POIN_HADIAH[3];
            var posisi = rankIdx < 3
                ? ['Pertama', 'Kedua', 'Ketiga'][rankIdx]
                : 'Ke-' + (rankIdx + 1);
            group.members.forEach(function (a) {
                var ket = 'Hadiah poin simpanan sukarela ' + labelBulan +
                          ' — Peringkat ' + posisi +
                          ' (saldo Rp\u00a0' + a.saldo.toLocaleString('id-ID') + ')';
                tambahPoin_(ss, a.id, a.nama, poin, ket, 'Sistem', 'Masuk');
                try {
                    tambahNotifikasiInternal_(ss, a.id,
                        '\uD83C\uDFC6 Hadiah Poin Simpanan ' + labelBulan + '!',
                        'Selamat! Anda mendapat ' + poin + ' poin hadiah karena saldo ' +
                        'simpanan sukarela Anda masuk peringkat ' + posisi + ' bulan ' +
                        labelBulan + ' (saldo Rp\u00a0' + a.saldo.toLocaleString('id-ID') + ').',
                        'INFO');
                } catch (eN) {
                    Logger.log('hadiahPoinSimpananBulanan notif gagal ' + a.id + ': ' + eN.message);
                }
                totalPenerima++;
                totalPoinDibagikan = bulatkanPoin_(totalPoinDibagikan + poin);
                ringkasan.push('#' + (rankIdx + 1) + ' ' + a.nama + ' → ' + poin + ' poin');
            });
        });

        logAktivitas_(sesiSistem, 'HADIAH_POIN_SIMPANAN', 'Poin',
            thnBulan + ' — ' + totalPenerima + ' penerima, ' +
            totalPoinDibagikan + ' poin dibagikan. ' + ringkasan.join(' | '),
            'Sukses');
        Logger.log('hadiahPoinSimpananBulanan ' + thnBulan + ': ' +
            totalPenerima + ' penerima, ' + totalPoinDibagikan + ' poin.');

    } catch (e) {
        Logger.log('hadiahPoinSimpananBulanan error: ' + e.message);
        logAktivitas_(sesiSistem, 'HADIAH_POIN_SIMPANAN', 'Poin',
            'Error: ' + e.message, 'Gagal');
    }
}
// Fungsi manual untuk admin — test/trigger ulang hadiah bulan ini
function hadiahPoinSimpananBulananManual(tok) {
    try {
        cekAuth(tok, ['Admin']);
    } catch (e) { return { success: false, message: e.message }; }
    var sesiSistem = { id: 'SISTEM', nama: 'Sistem (manual)', role: 'Sistem' };
    try {
        var ss       = SpreadsheetApp.getActiveSpreadsheet();
        var now      = new Date();
        var bulan    = parseInt(Utilities.formatDate(now, ZONA_WIB, 'M'), 10);
        var thnBulan = Utilities.formatDate(now, ZONA_WIB, 'yyyy-MM');
        var NAMA_BULAN_ID = ['Januari','Februari','Maret','April','Mei','Juni',
                             'Juli','Agustus','September','Oktober','November','Desember'];
        var labelBulan = NAMA_BULAN_ID[bulan - 1];
        // FIX #15: tambahkan idempotency guard agar admin tidak bisa memberikan
        // poin dobel dalam bulan yang sama — sama seperti versi otomatis
        var sLA = ss.getSheetByName('Log_Aktivitas');
        if (sLA && sLA.getLastRow() > 1) {
            var rawLA = sLA.getDataRange().getValues();
            var H = rawLA[0];
            var iW = H.indexOf('Waktu'), iA = H.indexOf('Aksi'), iD = H.indexOf('Detail'), iS = H.indexOf('Status');
            for (var ri = rawLA.length - 1; ri >= 1; ri--) {
                var row = rawLA[ri];
                if (String(row[iA] || '') !== 'HADIAH_POIN_SIMPANAN_MANUAL') continue;
                if (String(row[iS] || '') !== 'Sukses') continue;
                if (String(row[iD] || '').indexOf(thnBulan) !== -1) {
                    return { success: false, message: 'Hadiah poin simpanan sukarela untuk bulan ' + thnBulan + ' sudah pernah diberikan secara manual. Hubungi Super Admin jika perlu override.' };
                }
            }
        }
        var sA  = ss.getSheetByName('Anggota');
        var sSp = ss.getSheetByName('Simpanan');
        if (!sA || !sSp) throw new Error('Sheet Anggota/Simpanan tidak ditemukan.');
        var rawSp = sSp.getLastRow() > 1
            ? sheetToObjects(sSp).filter(function (r) { return r['ID_Simpanan']; })
            : [];
        var anggotaAktif = sheetToObjects(sA).filter(function (r) {
            return r['ID_Anggota'] && r['Status'] === 'Aktif';
        });
        var daftarSaldo = anggotaAktif.map(function (a) {
            var saldo = hitungSaldoSimpanan_(rawSp, a['ID_Anggota']);
            return { id: a['ID_Anggota'], nama: a['Nama_Lengkap'] || '', saldo: Math.max(0, saldo.sukarela || 0) };
        }).filter(function (a) { return a.saldo > 0; })
          .sort(function (a, b) { return b.saldo - a.saldo; });
        if (!daftarSaldo.length) return { success: true, message: 'Tidak ada anggota dengan saldo simpanan sukarela > 0.', penerima: [] };
        var rankGroups = [];
        daftarSaldo.forEach(function (a) {
            var last = rankGroups.length ? rankGroups[rankGroups.length - 1] : null;
            if (last && last.saldo === a.saldo) { last.members.push(a); }
            else { rankGroups.push({ saldo: a.saldo, members: [a] }); }
        });
        var POIN_HADIAH = [15, 10, 5, 1.25];
        var totalPenerima = 0, totalPoin = 0;
        var detail = [];
        rankGroups.forEach(function (group, rankIdx) {
            var poin = rankIdx < 3 ? POIN_HADIAH[rankIdx] : POIN_HADIAH[3];
            var posisi = rankIdx < 3 ? ['Pertama','Kedua','Ketiga'][rankIdx] : 'Ke-' + (rankIdx + 1);
            group.members.forEach(function (a) {
                var ket = 'Hadiah poin simpanan sukarela ' + labelBulan +
                          ' (manual) — Peringkat ' + posisi +
                          ' (saldo Rp\u00a0' + a.saldo.toLocaleString('id-ID') + ')';
                tambahPoin_(ss, a.id, a.nama, poin, ket, 'Admin (manual)', 'Masuk');
                try {
                    tambahNotifikasiInternal_(ss, a.id,
                        '\uD83C\uDFC6 Hadiah Poin Simpanan ' + labelBulan + '!',
                        'Selamat! Anda mendapat ' + poin + ' poin hadiah karena saldo simpanan sukarela Anda masuk peringkat ' +
                        posisi + ' bulan ' + labelBulan + '.', 'INFO');
                } catch (eN) { }
                totalPenerima++;
                totalPoin = bulatkanPoin_(totalPoin + poin);
                detail.push({ nama: a.nama, saldo: a.saldo, posisi: posisi, poin: poin });
            });
        });
        logAktivitas_(sesiSistem, 'HADIAH_POIN_SIMPANAN_MANUAL', 'Poin',
            thnBulan + ' (manual) — ' + totalPenerima + ' penerima, ' + totalPoin + ' poin', 'Sukses');
        return { success: true,
            message: totalPenerima + ' anggota mendapat hadiah poin bulan ' + labelBulan + ' (' + totalPoin + ' poin total).',
            penerima: detail };
    } catch (e) { return { success: false, message: e.message }; }
}

function tambahPoin_(ss, idAnggota, namaAnggota, jumlah, keterangan, oleh, tipe) {
    try {
        jumlah = bulatkanPoin_(jumlah);
        if (!idAnggota || jumlah <= 0) return;
        var sPoin = ss.getSheetByName('Poin_Anggota');
        if (!sPoin) return;
        var tipeStr = tipe || 'Masuk';
        var newId = (tipeStr === 'Masuk' ? 'PIN' : 'PKL') + String(Date.now()).slice(-8);
        sPoin.appendRow([newId, idAnggota, namaAnggota || '', tipeStr, jumlah,
            keterangan || '', formatTanggal(new Date(), false, true), oleh || 'Sistem']);
    } catch (e) { Logger.log('tambahPoin_ error: ' + e.message); }
}
function hitungSaldoPoin_(rows, idAnggota) {
    var saldo = 0;
    rows.forEach(function (r) {
        if (r['ID_Anggota'] !== String(idAnggota)) return;
        var jml = Number(r['Jumlah']) || 0;
        saldo += r['Tipe'] === 'Keluar' ? -jml : jml;
    });
    return Math.max(0, Math.round(saldo * 100) / 100);
}
function hitungLevelLoyalitas_(saldoPoin) {
    var s = (typeof saldoPoin === 'number' && isFinite(saldoPoin) && saldoPoin > 0)
        ? Math.floor(saldoPoin)
        : 0;
    for (var i = 0; i < LEVEL_LOYALITAS.length; i++) {
        var entry = LEVEL_LOYALITAS[i];
        var bawah = entry.batasBawah;
        var atas = entry.batasAtas;
        var cocok;
        if (entry.level === 0) {
            cocok = (s >= 0 && s <= atas);
        } else if (atas === null) {
            cocok = (s > bawah);
        } else {
            cocok = (s > bawah && s <= atas);
        }
        if (!cocok) continue;
        var next = (entry.level < 5) ? LEVEL_LOYALITAS[entry.level + 1] : null;
        var levelBerikutnya = next
            ? {
                level: next.level,
                namaLevel: next.namaLevel,
                poinUntukNaikLevel: Math.max(1, (atas - s) + 1)
            }
            : null;
        return {
            level: entry.level,
            namaLevel: entry.namaLevel,
            pengganda: entry.pengganda,
            batasBawah: entry.batasBawah,
            batasAtas: entry.batasAtas,
            levelBerikutnya: levelBerikutnya
        };
    }
    var dasar = LEVEL_LOYALITAS[0];
    var nextDasar = LEVEL_LOYALITAS[1];
    return {
        level: dasar.level,
        namaLevel: dasar.namaLevel,
        pengganda: dasar.pengganda,
        batasBawah: dasar.batasBawah,
        batasAtas: dasar.batasAtas,
        levelBerikutnya: {
            level: nextDasar.level,
            namaLevel: nextDasar.namaLevel,
            poinUntukNaikLevel: Math.max(1, (dasar.batasAtas - 0) + 1)
        }
    };
}
function getTabelLevelLoyalitas_() {
    return LEVEL_LOYALITAS.map(function (e) {
        return {
            level: e.level,
            namaLevel: e.namaLevel,
            batasBawah: e.batasBawah,
            batasAtas: e.batasAtas,
            pengganda: e.pengganda
        };
    });
}
function getDetailLevelLoyalitas_(rowsPoin, idAnggota) {
    var saldo = hitungSaldoPoin_(rowsPoin, idAnggota);
    var detail = hitungLevelLoyalitas_(saldo);
    return {
        saldo: saldo,
        level: detail.level,
        namaLevel: detail.namaLevel,
        pengganda: detail.pengganda,
        batasBawah: detail.batasBawah,
        batasAtas: detail.batasAtas,
        levelBerikutnya: detail.levelBerikutnya
    };
}
function getPoinSaya(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPoin = ss.getSheetByName('Poin_Anggota');
        var saldo = 0;
        var riwayat = [];
        var allRows = [];
        if (sPoin && sPoin.getLastRow() > 1) {
            allRows = sheetToObjects(sPoin).filter(function (r) { return r['ID_Poin']; });
            saldo = hitungSaldoPoin_(allRows, sesi.id);
            riwayat = allRows
                .filter(function (r) { return r['ID_Anggota'] === sesi.id; })
                .reverse().slice(0, 20);
        }
        var katlog = getKatalogReward_();
        var tabelTukar = katlog.map(function (k) {
            var info = getInfoReward_(k.poin);
            return {
                poin: k.poin,
                manfaat: info.label,
                nilai: info.nilai,
                tipe: info.tipe,
                redeemable: info.tipe === 'DISKON',
            };
        });
        var nextReward = tabelTukar.find(function (t) { return t.poin > saldo; });
        var nextTarget = nextReward ? nextReward.poin : 500;
        var nextSisa = Math.max(0, nextTarget - saldo);
        var pctProgress = nextTarget > 0 ? Math.min(100, Math.round((saldo / nextTarget) * 100)) : 100;
        var rasioPoin = parseInt(getKonfigurasi_('rupiah_per_poin_dasar'), 10);
        if (!isFinite(rasioPoin) || rasioPoin < 1) rasioPoin = 10000;
        var poinAngsuran = parseInt(getKonfigurasi_('poin_bayar_angsuran'), 10);
        if (!isFinite(poinAngsuran) || poinAngsuran < 1) poinAngsuran = 5;
        var poinUltah = parseInt(getKonfigurasi_('poin_ultah'), 10);
        if (!isFinite(poinUltah) || poinUltah < 0) poinUltah = 20;
        var infoLevel = {
            level: 0,
            namaLevel: 'Basic',
            pengganda: 1.0,
            batasBawahLevel: 0,
            batasAtasLevel: 250,
            levelBerikutnya: null,
            tabelLevel: []
        };
        try {
            var detail = getDetailLevelLoyalitas_(allRows, sesi.id);
            infoLevel.level = detail.level;
            infoLevel.namaLevel = detail.namaLevel;
            infoLevel.pengganda = detail.pengganda;
            infoLevel.batasBawahLevel = detail.batasBawah;
            infoLevel.batasAtasLevel = detail.batasAtas;
            infoLevel.levelBerikutnya = detail.levelBerikutnya;
            infoLevel.tabelLevel = getTabelLevelLoyalitas_();
        } catch (eLv) {
            Logger.log('getPoinSaya — gagal hitung level untuk ' + sesi.id + ': ' + eLv.message);
        }
        return {
            success: true, data: {
                saldo: saldo,
                riwayat: riwayat,
                tabelTukar: tabelTukar,
                nextTarget: nextTarget,
                nextSisa: nextSisa,
                pctProgress: pctProgress,
                level: infoLevel.level,
                namaLevel: infoLevel.namaLevel,
                pengganda: infoLevel.pengganda,
                batasBawahLevel: infoLevel.batasBawahLevel,
                batasAtasLevel: infoLevel.batasAtasLevel,
                levelBerikutnya: infoLevel.levelBerikutnya,
                tabelLevel: infoLevel.tabelLevel,
                rasioPoin: rasioPoin,
                poinAngsuran: poinAngsuran,
                poinUltah: poinUltah
            }
        };
    } catch (e) { return { success: false, message: e.message }; }
}
function getPoinAdmin(tok) {
    try {
        // FIX #4: gunakan cekIzin('kelola_poin') sesuai PERMISSION_MATRIX
        // agar Bendahara dan Operator tidak bisa mengakses data poin seluruh anggota;
        // kelola_poin hanya ['Super_Admin', 'Admin']
        cekIzin(tok, 'kelola_poin');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = ss.getSheetByName('Anggota');
        var sPoin = ss.getSheetByName('Poin_Anggota');
        if (!sA) throw new Error('Sheet Anggota tidak ditemukan.');
        if (typeof LEVEL_LOYALITAS === 'undefined' || !LEVEL_LOYALITAS || LEVEL_LOYALITAS.length !== 6) {
            return { success: false, message: 'Gagal memuat data level loyalitas.' };
        }
        var allPoin = (sPoin && sPoin.getLastRow() > 1)
            ? sheetToObjects(sPoin).filter(function (r) { return r['ID_Poin']; }) : [];
        var anggotaList = sheetToObjects(sA).filter(function (r) {
            return r['ID_Anggota'] && r['Status'] !== 'Dihapus';
        });
        var result = anggotaList.map(function (a) {
            var poin = hitungSaldoPoin_(allPoin, a['ID_Anggota']);
            var lvl;
            try {
                lvl = hitungLevelLoyalitas_(poin);
            } catch (errLv) {
                lvl = { level: 0, namaLevel: 'Basic', pengganda: 1.0 };
            }
            return {
                id: a['ID_Anggota'],
                nama: a['Nama_Lengkap'],
                role: a['Role'],
                kelas: a['Kelas_Jabatan'],
                status: a['Status'],
                poin: poin,
                level: lvl.level,
                namaLevel: lvl.namaLevel,
                pengganda: lvl.pengganda,
            };
        }).sort(function (a, b) {
            if (b.poin !== a.poin) return b.poin - a.poin;
            var na = String(a.nama || '').toLowerCase();
            var nb = String(b.nama || '').toLowerCase();
            if (na < nb) return -1;
            if (na > nb) return 1;
            return 0;
        });
        var distribusiLevel = LEVEL_LOYALITAS.map(function (lv) {
            return { level: lv.level, namaLevel: lv.namaLevel, jumlahAnggota: 0 };
        });
        for (var i = 0; i < result.length; i++) {
            var lvIdx = result[i].level;
            if (lvIdx >= 0 && lvIdx < distribusiLevel.length) {
                distribusiLevel[lvIdx].jumlahAnggota++;
            }
        }
        var totalPoin = result.reduce(function (s, a) { return s + a.poin; }, 0);
        var totalAnggota = result.length;
        var topAnggota = result.slice(0, 5);
        return {
            success: true,
            data: result,
            ringkasan: {
                totalPoin: totalPoin,
                totalAnggota: totalAnggota,
                topAnggota: topAnggota,
                distribusiLevel: distribusiLevel,
            },
        };
    } catch (e) { return { success: false, message: e.message }; }
}
function tukarPoin(tok, idAnggota, jumlahPoin, keterangan) {
    try {
        // FIX #1: gunakan cekIzin('kelola_poin') sesuai PERMISSION_MATRIX
        // agar hanya Super_Admin dan Admin yang bisa menukar poin untuk anggota
        var sesi = cekIzin(tok, 'kelola_poin');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPoin = ss.getSheetByName('Poin_Anggota');
        if (!sPoin) throw new Error('Sheet Poin_Anggota tidak ditemukan. Jalankan setupFase3().');
        idAnggota = String(idAnggota || '').trim();
        jumlahPoin = Number(jumlahPoin) || 0;
        keterangan = String(keterangan || '').trim();
        if (!idAnggota) throw new Error('ID Anggota wajib diisi.');
        if (jumlahPoin <= 0) throw new Error('Jumlah poin harus lebih dari 0.');
        var allRows = sheetToObjects(sPoin).filter(function (r) { return r['ID_Poin']; });
        var saldo = hitungSaldoPoin_(allRows, idAnggota);
        if (jumlahPoin > saldo) throw new Error('Saldo poin tidak cukup. Saldo: ' + saldo + ' poin.');
        var sA = ss.getSheetByName('Anggota');
        var namaAngg = '';
        if (sA) {
            var angg = sheetToObjects(sA).find(function (r) { return r['ID_Anggota'] === idAnggota; });
            if (angg) namaAngg = String(angg['Nama_Lengkap'] || '');
        }
        var rewardInfo = getInfoReward_(jumlahPoin);
        var voucherInfo = null;
        var ketDasar = (keterangan || rewardInfo.label || 'Penukaran poin');
        if (rewardInfo.tipe === 'DISKON' && rewardInfo.nilai > 0) {
            voucherInfo = buatVoucher_(ss, idAnggota, namaAngg, jumlahPoin, rewardInfo, ketDasar, sesi.nama);
        }
        var ketPoin = ketDasar + (voucherInfo ? ' (Voucher: ' + voucherInfo.kode + ')' : '');
        tambahPoin_(ss, idAnggota, namaAngg, jumlahPoin, ketPoin, sesi.nama, 'Keluar');
        try {
            var pesanNotif = jumlahPoin + ' poin Anda telah ditukar. ' + ketDasar + '.';
            if (voucherInfo) {
                pesanNotif += ' Kode voucher: ' + voucherInfo.kode + ' (diskon Rp ' +
                    voucherInfo.nilai.toLocaleString('id-ID') + '). Berlaku sampai ' + voucherInfo.tglExpired + '.';
            }
            tambahNotifikasiInternal_(ss, idAnggota, voucherInfo ? '🎟️ Voucher Diterbitkan!' : '🎁 Poin Ditukar!',
                pesanNotif, 'INFO');
        } catch (ex) { }
        logAktivitas_(sesi, 'TUKAR_POIN', 'Poin', 'Tukar ' + jumlahPoin + ' poin untuk anggota: ' + idAnggota +
            ' (' + namaAngg + ')' + (voucherInfo ? ' | Voucher: ' + voucherInfo.kode : ''), 'Sukses');
        var pesan = jumlahPoin + ' poin berhasil ditukar untuk ' + (namaAngg || idAnggota) + '.';
        if (voucherInfo) pesan += ' Kode voucher: ' + voucherInfo.kode;
        return { success: true, message: pesan, voucher: voucherInfo };
    } catch (e) { return { success: false, message: e.message }; }
}
function redeemPoinSaya(tok, jumlahPoin) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPoin = ss.getSheetByName('Poin_Anggota');
        if (!sPoin) throw new Error('Sheet Poin_Anggota tidak ditemukan. Jalankan setupFase3().');
        jumlahPoin = Number(jumlahPoin) || 0;
        if (jumlahPoin <= 0) throw new Error('Jumlah poin tidak valid.');
        var rewardInfo = getInfoReward_(jumlahPoin);
        if (rewardInfo.tipe !== 'DISKON') {
            throw new Error('Reward ' + jumlahPoin + ' poin tidak tersedia untuk penukaran mandiri. Silakan hubungi admin.');
        }
        var allRows = sheetToObjects(sPoin).filter(function (r) { return r['ID_Poin']; });
        var saldo = hitungSaldoPoin_(allRows, sesi.id);
        if (jumlahPoin > saldo) throw new Error('Saldo poin tidak cukup. Saldo Anda: ' + saldo + ' poin.');
        var voucherInfo = buatVoucher_(ss, sesi.id, sesi.nama, jumlahPoin, rewardInfo,
            rewardInfo.label, sesi.nama);
        tambahPoin_(ss, sesi.id, sesi.nama, jumlahPoin,
            rewardInfo.label + ' (Voucher: ' + voucherInfo.kode + ')', sesi.nama, 'Keluar');
        try {
            tambahNotifikasiInternal_(ss, sesi.id, '🎟️ Voucher Diterbitkan!',
                'Voucher ' + voucherInfo.kode + ' senilai Rp ' + voucherInfo.nilai.toLocaleString('id-ID') +
                ' berhasil dibuat. Gunakan saat checkout sebelum ' + voucherInfo.tglExpired + '.', 'SUKSES');
        } catch (ex) { }
        logAktivitas_(sesi, 'TUKAR_POIN', 'Voucher',
            'Tukar mandiri ' + jumlahPoin + ' poin → ' + voucherInfo.kode, 'Sukses');
        return {
            success: true,
            message: 'Voucher ' + voucherInfo.kode + ' berhasil dibuat.',
            voucher: voucherInfo,
        };
    } catch (e) { return { success: false, message: e.message }; }
}
function getKatalogReward_() {
    return [
        {
            poin: 50, tipe: 'DISKON', nilaiKey: 'tukar_50poin_diskon', nilaiDefault: 5000,
            label: 'Diskon Rp 5.000 di transaksi berikutnya'
        },
        {
            poin: 100, tipe: 'DISKON', nilaiKey: 'tukar_100poin_diskon', nilaiDefault: 12000,
            label: 'Diskon Rp 12.000 di transaksi berikutnya'
        },
        {
            poin: 200, tipe: 'DISKON', nilaiKey: 'tukar_200poin_diskon', nilaiDefault: 25000,
            label: 'Produk gratis senilai Rp 25.000'
        },
        {
            poin: 500, tipe: 'ANGSURAN', nilaiKey: 'tukar_500poin_diskon', nilaiDefault: 50000,
            label: 'Keringanan angsuran 1 bulan'
        },
    ];
}
function getInfoReward_(jumlahPoin) {
    var jp = Number(jumlahPoin) || 0;
    var katlog = getKatalogReward_();
    var item = katlog.find(function (k) { return k.poin === jp; });
    if (!item) return { poin: jp, tipe: 'CUSTOM', nilai: 0, label: 'Penukaran ' + jp + ' poin' };
    var nilaiKonfig = parseInt(getKonfigurasi_(item.nilaiKey), 10);
    var nilai = isNaN(nilaiKonfig) || nilaiKonfig <= 0 ? item.nilaiDefault : nilaiKonfig;
    return { poin: jp, tipe: item.tipe, nilai: nilai, label: item.label };
}
function getRiwayatPoin(tok, idAnggota) {
    try {
        // FIX #4: gunakan cekIzin('kelola_poin') — konsisten dengan getPoinAdmin
        cekIzin(tok, 'kelola_poin');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPoin = ss.getSheetByName('Poin_Anggota');
        if (!sPoin || sPoin.getLastRow() <= 1) return { success: true, data: [] };
        var rows = sheetToObjects(sPoin)
            .filter(function (r) { return r['ID_Poin'] && r['ID_Anggota'] === String(idAnggota); })
            .reverse().slice(0, 30);
        return { success: true, data: rows };
    } catch (e) { return { success: false, message: e.message }; }
}
function cekPoinUlangTahun() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = ss.getSheetByName('Anggota');
        if (!sA) return;
        var poinUltah = parseInt(getKonfigurasi_('poin_ultah')) || 20;
        var today = Utilities.formatDate(new Date(), ZONA_WIB, 'dd/MM');
        sheetToObjects(sA)
            .filter(function (r) { return r['ID_Anggota'] && r['Status'] === 'Aktif'; })
            .forEach(function (a) {
                var tglLahir = String(a['Tgl_Lahir'] || '');
                if (!tglLahir) return;
                var parts = tglLahir.split('/');
                if (parts.length < 2) return;
                var ddmm = parts[0].padStart(2, '0') + '/' + parts[1].padStart(2, '0');
                if (ddmm === today) {
                    tambahPoin_(ss, a['ID_Anggota'], a['Nama_Lengkap'], poinUltah,
                        'Bonus ulang tahun — Selamat ulang tahun!', 'Sistem', 'Masuk');
                    try {
                        tambahNotifikasiInternal_(ss, a['ID_Anggota'], '🎂 Selamat Ulang Tahun!',
                            'Koperasi memberikan bonus ' + poinUltah + ' poin untuk hari istimewa Anda. Semoga panjang umur dan sehat selalu!', 'INFO');
                    } catch (ex) { }
                }
            });
        Logger.log('cekPoinUlangTahun selesai: ' + today);
    } catch (e) { Logger.log('cekPoinUlangTahun error: ' + e.message); }
}
function cekResetSudahDijalankanHariIni_(ss, tahun) {
    try {
        var sLA = ss.getSheetByName('Log_Aktivitas');
        if (!sLA || sLA.getLastRow() < 2) return false;
        var hariIni = formatTanggal(new Date(), false, false);
        var raw = sLA.getDataRange().getValues();
        var H = raw[0];
        var iWaktu = H.indexOf('Waktu');
        var iAksi = H.indexOf('Aksi');
        var iModul = H.indexOf('Modul');
        var iStatus = H.indexOf('Status');
        if (iWaktu === -1 || iAksi === -1 || iModul === -1 || iStatus === -1) return false;
        for (var r = raw.length - 1; r >= 1; r--) {
            var row = raw[r];
            var waktu = String(row[iWaktu] || '');
            if (waktu.indexOf(hariIni) !== 0) continue;
            if (String(row[iAksi] || '') !== 'RESET_TAHUNAN') continue;
            if (String(row[iModul] || '') !== 'Poin') continue;
            if (String(row[iStatus] || '') !== 'Sukses') continue;
            return true;
        }
        return false;
    } catch (e) {
        Logger.log('cekResetSudahDijalankanHariIni_ error: ' + e.message);
        return false;
    }
}
function _resetPoinTahunanCore_(ss, tahun, sesi) {
    var hasilKosong = { berhasil: 0, gagal: 0, totalDibebaskan: 0 };
    var sA = ss.getSheetByName('Anggota');
    if (!sA) {
        Logger.log('_resetPoinTahunanCore_: sheet "Anggota" tidak ditemukan.');
        return hasilKosong;
    }
    var sPoin = ss.getSheetByName('Poin_Anggota');
    if (!sPoin) {
        Logger.log('_resetPoinTahunanCore_: sheet "Poin_Anggota" tidak ditemukan.');
        return hasilKosong;
    }
    var anggota = sheetToObjects(sA).filter(function (r) {
        return r['ID_Anggota'] && r['Status'] !== 'Dihapus';
    });
    var rowsPoin = sheetToObjects(sPoin).filter(function (r) { return r['ID_Poin']; });
    var berhasil = 0;
    var gagal = 0;
    var totalDibebaskan = 0;
    var olehLabel = (sesi && sesi.nama) ? String(sesi.nama) : 'Sistem';
    anggota.forEach(function (a) {
        var idA = String(a['ID_Anggota']);
        var namaA = String(a['Nama_Lengkap'] || '');
        var saldo = hitungSaldoPoin_(rowsPoin, idA);
        if (saldo <= 0) return;
        try {
            tambahPoin_(ss, idA, namaA, saldo,
                'Reset Tahunan ' + tahun, olehLabel, 'Keluar');
            try {
                tambahNotifikasiInternal_(ss, idA,
                    '🔄 Reset Poin Tahunan ' + tahun,
                    'Saldo poin Anda telah direset ke 0 (reset tahunan ' + tahun + '). ' +
                    saldo + ' poin yang tidak digunakan dibebaskan. ' +
                    'Mulai kumpulkan poin baru untuk tahun ini!',
                    'SISTEM');
            } catch (eN) {
                Logger.log('_resetPoinTahunanCore_ notif gagal untuk ' + idA + ': ' + eN.message);
            }
            berhasil++;
            totalDibebaskan += saldo;
        } catch (eRow) {
            gagal++;
            try {
                logAktivitas_(sesi, 'RESET_TAHUNAN_GAGAL', 'Poin',
                    'Gagal reset ' + idA + ' (' + namaA + '), saldo sebelum reset ' +
                    saldo + ': ' + eRow.message,
                    'Gagal');
            } catch (eL) {
                Logger.log('_resetPoinTahunanCore_ log-gagal: ' + eL.message);
            }
        }
    });
    logAktivitas_(sesi, 'RESET_TAHUNAN', 'Poin',
        'Tahun ' + tahun + ': berhasil ' + berhasil +
        ', gagal ' + gagal +
        ', total poin dibebaskan ' + totalDibebaskan,
        'Sukses');
    Logger.log('_resetPoinTahunanCore_ ' + tahun +
        ' (oleh ' + olehLabel + '): berhasil=' + berhasil +
        ', gagal=' + gagal + ', total dibebaskan=' + totalDibebaskan);
    return { berhasil: berhasil, gagal: gagal, totalDibebaskan: totalDibebaskan };
}
function resetPoinTahunanManual(tok) {
    try {
        cekAuth(tok);
        var sesi = cekIzin(tok, 'kelola_poin');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var tahun = parseInt(Utilities.formatDate(new Date(), ZONA_WIB, 'yyyy'), 10);
        if (cekResetSudahDijalankanHariIni_(ss, tahun)) {
            return {
                success: false,
                message: 'Reset poin tahunan sudah dijalankan hari ini.'
            };
        }
        var hasil = withLock_(function () {
            if (cekResetSudahDijalankanHariIni_(ss, tahun)) return null;
            return _resetPoinTahunanCore_(ss, tahun, sesi);
        }, 60000);
        if (!hasil) {
            return {
                success: false,
                message: 'Reset poin tahunan sudah dijalankan hari ini.'
            };
        }
        try {
            logAktivitas_(sesi, 'RESET_TAHUNAN_MANUAL', 'Poin',
                'Reset manual ' + tahun + ' oleh ' + sesi.nama +
                ' — berhasil ' + hasil.berhasil +
                ', gagal ' + hasil.gagal +
                ', total poin dibebaskan ' + hasil.totalDibebaskan,
                'Sukses');
        } catch (eL) {
            Logger.log('resetPoinTahunanManual audit-log gagal: ' + eL.message);
        }
        return {
            success: true,
            message: 'Reset poin tahunan ' + tahun + ' berhasil. ' +
                'Berhasil: ' + hasil.berhasil +
                ', Gagal: ' + hasil.gagal +
                ', Total poin dibebaskan: ' + hasil.totalDibebaskan,
            data: {
                tahun: tahun,
                berhasil: hasil.berhasil,
                gagal: hasil.gagal,
                totalDibebaskan: hasil.totalDibebaskan
            }
        };
    } catch (e) {
        return { success: false, message: e.message };
    }
}
function toggleWishlist(tok, idProduk) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sWL = ss.getSheetByName('Wishlist');
        if (!sWL) throw new Error('Sheet Wishlist tidak ditemukan. Jalankan setupFase3().');
        idProduk = String(idProduk || '').trim();
        if (!idProduk) throw new Error('ID Produk tidak valid.');
        var allRows = sWL.getDataRange().getValues();
        var H = allRows[0];
        var iIdA = H.indexOf('ID_Anggota'), iIdP = H.indexOf('ID_Produk');
        var existRow = -1;
        allRows.slice(1).forEach(function (r, i) {
            if (String(r[iIdA]).trim() === sesi.id && String(r[iIdP]).trim() === idProduk) existRow = i + 2;
        });
        if (existRow !== -1) {
            sWL.deleteRow(existRow);
            return { success: true, action: 'removed', message: 'Produk dihapus dari wishlist.' };
        } else {
            sWL.appendRow([sesi.id, idProduk, formatTanggal(new Date(), false, true)]);
            return { success: true, action: 'added', message: 'Produk ditambahkan ke wishlist.' };
        }
    } catch (e) { return { success: false, message: e.message }; }
}
function getWishlistSaya(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sWL = ss.getSheetByName('Wishlist');
        var sPr = ss.getSheetByName('Produk');
        if (!sWL || sWL.getLastRow() <= 1) return { success: true, data: [] };
        var wishlistIds = sheetToObjects(sWL)
            .filter(function (r) { return r['ID_Anggota'] === sesi.id; })
            .map(function (r) { return String(r['ID_Produk']); });
        if (!wishlistIds.length) return { success: true, data: [] };
        var produkList = [];
        if (sPr && sPr.getLastRow() > 1) {
            produkList = sheetToObjects(sPr).filter(function (r) {
                return r['ID_Produk'] && wishlistIds.indexOf(String(r['ID_Produk'])) !== -1;
            });
        }
        return { success: true, data: produkList, ids: wishlistIds };
    } catch (e) { return { success: false, message: e.message }; }
}
function getStatusWishlist(tok, idProduk) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sWL = ss.getSheetByName('Wishlist');
        if (!sWL || sWL.getLastRow() <= 1) return { success: true, inWishlist: false };
        var rows = sWL.getDataRange().getValues();
        var H = rows[0];
        var iIdA = H.indexOf('ID_Anggota'), iIdP = H.indexOf('ID_Produk');
        var found = rows.slice(1).some(function (r) {
            return String(r[iIdA]).trim() === sesi.id && String(r[iIdP]).trim() === idProduk;
        });
        return { success: true, inWishlist: found };
    } catch (e) { return { success: false, message: e.message }; }
}
function getWishlistIds(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sWL = ss.getSheetByName('Wishlist');
        if (!sWL || sWL.getLastRow() <= 1) return { success: true, ids: [] };
        var rows = sWL.getDataRange().getValues();
        var H = rows[0];
        var iIdA = H.indexOf('ID_Anggota'), iIdP = H.indexOf('ID_Produk');
        var ids = rows.slice(1)
            .filter(function (r) { return String(r[iIdA]).trim() === sesi.id; })
            .map(function (r) { return String(r[iIdP]).trim(); });
        return { success: true, ids: ids };
    } catch (e) { return { success: false, message: e.message }; }
}
function getRekomendasi(tok) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sDt = ss.getSheetByName('Detail_Transaksi');
        var sPr = ss.getSheetByName('Produk');
        var sT = ss.getSheetByName('Transaksi');
        if (!sDt || !sPr || !sT) return { success: true, data: [] };
        var trxIds = sheetToObjects(sT)
            .filter(function (r) { return r['ID_Transaksi'] && r['ID_Anggota'] === sesi.id && r['Status'] === 'Selesai'; })
            .reverse().slice(0, 3)
            .map(function (r) { return r['ID_Transaksi']; });
        if (!trxIds.length) return { success: true, data: [] };
        var beliIds = [];
        sheetToObjects(sDt).forEach(function (r) {
            if (trxIds.indexOf(r['ID_Transaksi']) !== -1) beliIds.push(String(r['ID_Produk']));
        });
        if (!beliIds.length) return { success: true, data: [] };
        var allProduk = sheetToObjects(sPr).filter(function (r) { return r['ID_Produk']; });
        var beliProduk = allProduk.filter(function (r) { return beliIds.indexOf(String(r['ID_Produk'])) !== -1; });
        var kategoriSuka = beliProduk.map(function (r) { return String(r['ID_Kategori'] || r['Kategori'] || ''); }).filter(Boolean);
        if (!kategoriSuka.length) return { success: true, data: [] };
        var rekomendasi = allProduk.filter(function (r) {
            return r['Status'] === 'Aktif'
                && beliIds.indexOf(String(r['ID_Produk'])) === -1
                && kategoriSuka.indexOf(String(r['ID_Kategori'] || r['Kategori'] || '')) !== -1;
        }).slice(0, 4);
        return { success: true, data: rekomendasi };
    } catch (e) { return { success: false, message: e.message }; }
}
function getRekomendasiProduk(tok, idProduk) {
    try {
        var sesi = cekAuth(tok);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPr = ss.getSheetByName('Produk');
        if (!sPr) return { success: true, data: [] };
        idProduk = String(idProduk || '').trim();
        var allProduk = sheetToObjects(sPr).filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif'; });
        var prodById = {};
        allProduk.forEach(function (r) { prodById[String(r['ID_Produk'])] = r; });
        var viewed = prodById[idProduk] || null;
        var viewedKat = viewed ? String(viewed['ID_Kategori'] || '') : '';
        var viewedHarga = viewed ? Number(viewed['Harga_Tunai']) || 0 : 0;
        // Agregat penjualan
        var terjual = {};
        var sDt = ss.getSheetByName('Detail_Transaksi');
        var detailRows = (sDt && sDt.getLastRow() > 1) ? sheetToObjects(sDt) : [];
        detailRows.forEach(function (d) {
            var pid = String(d['ID_Produk'] || ''); if (!pid) return;
            terjual[pid] = (terjual[pid] || 0) + (Number(d['Jumlah']) || 0);
        });
        // Agregat wishlist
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
        // Personalisasi: kategori yang pernah dibeli + produk "sering dibeli bersama"
        var sT = ss.getSheetByName('Transaksi');
        var myTrxIds = (sT && sT.getLastRow() > 1)
            ? sheetToObjects(sT).filter(function (r) { return r['ID_Transaksi'] && r['ID_Anggota'] === sesi.id && r['Status'] === 'Selesai'; })
                .map(function (r) { return String(r['ID_Transaksi']); })
            : [];
        var myKat = {};
        // Co-purchase: transaksi mana pun yang memuat produk yang sedang dilihat
        var trxDenganViewed = {};
        var coBeli = {};
        detailRows.forEach(function (d) {
            if (idProduk && String(d['ID_Produk']) === idProduk) trxDenganViewed[String(d['ID_Transaksi'])] = true;
        });
        detailRows.forEach(function (d) {
            var tid = String(d['ID_Transaksi'] || '');
            var pid = String(d['ID_Produk'] || '');
            if (!pid) return;
            if (trxDenganViewed[tid] && pid !== idProduk) coBeli[pid] = (coBeli[pid] || 0) + (Number(d['Jumlah']) || 1);
            if (myTrxIds.indexOf(tid) !== -1) { var pp = prodById[pid]; if (pp) myKat[String(pp['ID_Kategori'] || '')] = true; }
        });
        var maxTerjual = 0; Object.keys(terjual).forEach(function (k) { if (terjual[k] > maxTerjual) maxTerjual = terjual[k]; });
        var maxWl = 0; Object.keys(wlCount).forEach(function (k) { if (wlCount[k] > maxWl) maxWl = wlCount[k]; });
        var maxCo = 0; Object.keys(coBeli).forEach(function (k) { if (coBeli[k] > maxCo) maxCo = coBeli[k]; });
        var threshold = parseInt(getKonfigurasi_('stok_kritis_threshold')) || STOK_KRITIS;
        var scored = allProduk.filter(function (r) {
            var pid = String(r['ID_Produk']);
            if (pid === idProduk) return false;
            if ((Number(r['Stok']) || 0) <= 0) return false;
            return true;
        }).map(function (r) {
            var pid = String(r['ID_Produk']);
            var kat = String(r['ID_Kategori'] || '');
            var s = 0;
            var co = coBeli[pid] || 0;
            if (co > 0) s += 40 + (maxCo ? (co / maxCo) * 30 : 0);   // sering dibeli bersama
            if (viewedKat && kat === viewedKat) s += 45;             // serupa kategori
            if (myKat[kat]) s += 18;                                 // personalisasi
            var tj = terjual[pid] || 0, wc = wlCount[pid] || 0;
            s += maxTerjual ? (tj / maxTerjual) * 25 : 0;
            s += maxWl ? (wc / maxWl) * 15 : 0;
            if (viewedHarga > 0) {
                var diff = Math.abs((Number(r['Harga_Tunai']) || 0) - viewedHarga) / viewedHarga;
                if (diff <= 0.5) s += 8; else if (diff <= 1) s += 4;
            }
            if (String(r['Tersedia_Cicilan']) === 'Ya') s += 4;
            s += Math.random() * 2;
            return { r: r, pid: pid, kat: kat, score: s, terjual: tj, wishlist: wc, co: co };
        });
        scored.sort(function (a, b) { return b.score - a.score; });
        var data = scored.slice(0, 8).map(function (o) {
            var r = o.r;
            var stok = Number(r['Stok']) || 0;
            var tag = 'Rekomendasi';
            if (o.co > 0) tag = 'Sering Dibeli Bersama';
            else if (stok > 0 && stok < threshold) tag = 'Stok Menipis';
            else if (maxTerjual && o.terjual >= Math.max(1, maxTerjual * 0.6)) tag = 'Terlaris';
            else if (maxWl && o.wishlist >= Math.max(1, maxWl * 0.6)) tag = 'Favorit';
            else if (viewedKat && o.kat === viewedKat) tag = 'Serupa';
            else if (myKat[o.kat]) tag = 'Untukmu';
            return {
                ID_Produk: r['ID_Produk'], Nama: r['Nama'], ID_Kategori: r['ID_Kategori'],
                Harga_Tunai: Number(r['Harga_Tunai']) || 0, Tersedia_Cicilan: r['Tersedia_Cicilan'],
                Harga_Cicilan_Perbulan: Number(r['Harga_Cicilan_Perbulan']) || 0,
                Gambar_URL: r['Gambar_URL'] || '', Stok: stok,
                Terjual: o.terjual, Wishlist_Count: o.wishlist, _tag: tag
            };
        });
        return { success: true, data: data };
    } catch (e) { return { success: false, message: e.message }; }
}
function getWishlistAgregatAdmin(tok) {
    try {
        cekAuth(tok, ['Admin']);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sWL = ss.getSheetByName('Wishlist');
        var sPr = ss.getSheetByName('Produk');
        if (!sWL || sWL.getLastRow() <= 1) return { success: true, data: [] };
        var rows = sWL.getDataRange().getValues();
        var H = rows[0];
        var iIdP = H.indexOf('ID_Produk');
        var countMap = {};
        rows.slice(1).forEach(function (r) {
            var pid = String(r[iIdP] || '').trim();
            if (pid) countMap[pid] = (countMap[pid] || 0) + 1;
        });
        var produkAll = sPr ? sheetToObjects(sPr) : [];
        var result = Object.keys(countMap).map(function (pid) {
            var produk = produkAll.find(function (p) { return String(p['ID_Produk']) === pid; });
            return {
                idProduk: pid,
                namaProduk: produk ? produk['Nama'] : '(produk dihapus)',
                kategori: produk ? (produk['ID_Kategori'] || produk['Kategori'] || '—') : '—',
                stok: produk ? (Number(produk['Stok']) || 0) : 0,
                jumlahWishlist: countMap[pid],
            };
        }).sort(function (a, b) { return b.jumlahWishlist - a.jumlahWishlist; });
        return { success: true, data: result };
    } catch (e) { return { success: false, message: e.message }; }
}
function ambilItemKatalog_(ss, idKatalog) {
    var target = String(idKatalog || '').trim();
    if (!target) return null;
    var sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
    if (!sKtp || sKtp.getLastRow() < 2) return null;
    var raw = sKtp.getDataRange().getValues();
    var H = raw[0];
    var iId = H.indexOf('ID_Katalog');
    if (iId === -1) return null;
    for (var r = 1; r < raw.length; r++) {
        if (String(raw[r][iId]).trim() === target) {
            var row = {};
            for (var c = 0; c < H.length; c++) {
                row[H[c]] = raw[r][c];
            }
            row['ID_Katalog'] = String(row['ID_Katalog'] || '').trim();
            row['Nama'] = String(row['Nama'] || '').trim();
            row['Jenis_Penukaran'] = String(row['Jenis_Penukaran'] || '').trim();
            row['Poin_Dibutuhkan'] = Math.floor(Number(row['Poin_Dibutuhkan']) || 0);
            row['Nilai'] = Number(row['Nilai']) || 0;
            row['Masa_Berlaku_Hari'] = Math.floor(Number(row['Masa_Berlaku_Hari']) || 0);
            row['Syarat_Ketentuan'] = String(row['Syarat_Ketentuan'] == null ? '' : row['Syarat_Ketentuan']);
            row['Status_Item'] = String(row['Status_Item'] || '').trim();
            row['Tgl_Dibuat'] = String(row['Tgl_Dibuat'] || '').trim();
            row['Tgl_Update'] = String(row['Tgl_Update'] || '').trim();
            row['Dibuat_Oleh'] = String(row['Dibuat_Oleh'] || '').trim();
            return { row: row, rowIdx: r + 1 };
        }
    }
    return null;
}
function generateIdKatalog_(ss) {
    var tglStr = Utilities.formatDate(new Date(), ZONA_WIB, 'yyMMdd');
    var prefix = 'KTP-' + tglStr + '-';
    var count = 0;
    var sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
    if (sKtp && sKtp.getLastRow() > 1) {
        var raw = sKtp.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Katalog');
        var iTgl = H.indexOf('Tgl_Dibuat');
        for (var r = 1; r < raw.length; r++) {
            var idVal = iId >= 0 ? String(raw[r][iId] || '').trim() : '';
            var tglVal = iTgl >= 0 ? String(raw[r][iTgl] || '').trim() : '';
            if (idVal && idVal.indexOf(prefix) === 0) {
                count++;
            } else if (tglVal && _katalogSameDayWib_(tglVal, new Date())) {
                count++;
            }
        }
    }
    return prefix + String(count + 1).padStart(5, '0');
}
function _katalogSameDayWib_(tglStr, dateRef) {
    if (!tglStr) return false;
    var parts = String(tglStr).split(' ');
    var dmy = parts[0].split('/');
    if (dmy.length < 3) return false;
    var dd = parseInt(dmy[0], 10),
        mm = parseInt(dmy[1], 10),
        yy = parseInt(dmy[2], 10);
    if (isNaN(dd) || isNaN(mm) || isNaN(yy)) return false;
    var todayStr = Utilities.formatDate(dateRef || new Date(), ZONA_WIB, 'dd/MM/yyyy');
    var t = todayStr.split('/');
    return parseInt(t[0], 10) === dd && parseInt(t[1], 10) === mm && parseInt(t[2], 10) === yy;
}
function terbitkanVoucherDariKatalog_(ss, sesi, item, tipe) {
    if (!ss) throw new Error('Spreadsheet tidak tersedia untuk penerbitan voucher.');
    if (!item) throw new Error('Item katalog tidak tersedia untuk penerbitan voucher.');
    var tipeNorm = String(tipe || '').trim();
    if (tipeNorm !== 'DISKON' && tipeNorm !== 'DISKON_ANGSURAN') {
        throw new Error('Tipe voucher tidak valid: ' + tipeNorm);
    }
    var sVc = ss.getSheetByName('Voucher');
    if (!sVc) {
        setupFase3(ss);
        setupFase5_TukarPoin_(ss);
        sVc = ss.getSheetByName('Voucher');
        if (!sVc) throw new Error('Sheet Voucher tidak ditemukan.');
    }
    var lastCol = sVc.getLastColumn();
    var headers = sVc.getRange(1, 1, 1, lastCol).getValues()[0]
        .map(function (h) { return String(h).trim(); });
    if (headers.indexOf('Syarat_Ketentuan') === -1) {
        setupFase5_TukarPoin_(ss);
    }
    var now = new Date();
    var hariExp = Math.max(1, Math.floor(Number(item['Masa_Berlaku_Hari']) || 0));
    var expDate = new Date(now.getTime() + hariExp * 24 * 60 * 60 * 1000);
    var tglDibuat = Utilities.formatDate(now, ZONA_WIB, 'dd/MM/yyyy HH:mm:ss');
    var tglExp = Utilities.formatDate(expDate, ZONA_WIB, 'dd/MM/yyyy HH:mm:ss');
    var kode = _generateKodeVoucherKatalog_(sVc);
    var idKatalog = String(item['ID_Katalog'] || '').trim();
    var syaratKet = String(item['Syarat_Ketentuan'] == null ? '' : item['Syarat_Ketentuan']);
    var nilai = Number(item['Nilai']) || 0;
    var poinDitukar = Math.floor(Number(item['Poin_Dibutuhkan']) || 0);
    var idAnggota = String((sesi && sesi.id) || '').trim();
    var namaAngg = String((sesi && sesi.nama) || '').trim();
    var rowMap = {
        'Kode_Voucher': kode,
        'ID_Anggota': idAnggota,
        'Nama_Anggota': namaAngg,
        'Tipe': tipeNorm,
        'Nilai_Diskon': nilai,
        'Poin_Ditukar': poinDitukar,
        'Status': 'Aktif',
        'Tgl_Dibuat': tglDibuat,
        'Tgl_Expired': tglExp,
        'ID_Transaksi_Pakai': '',
        'Tgl_Pakai': '',
        'Keterangan': 'Penukaran Poin (' + idKatalog + ')',
        'Syarat_Ketentuan': syaratKet,
        'Sumber_Penerbitan': 'PENUKARAN_POIN',
        'Min_Belanja': 0,
        'Kategori_Berlaku': 'SEMUA'
    };
    var rowValues = headers.map(function (h) {
        return Object.prototype.hasOwnProperty.call(rowMap, h) ? rowMap[h] : '';
    });
    sVc.appendRow(rowValues);
    return {
        kode: kode,
        tipe: tipeNorm,
        nilai: nilai,
        tglExpired: tglExp,
        syaratKetentuan: syaratKet,
        rowIdx: sVc.getLastRow()
    };
}
function _generateKodeVoucherKatalog_(sVc) {
    var prefix = 'VC-' + Utilities.formatDate(new Date(), ZONA_WIB, 'yyMMdd') + '-';
    var existing = {};
    var maxSeq = 0;
    if (sVc && sVc.getLastRow() > 1) {
        var raw = sVc.getRange(2, 1, sVc.getLastRow() - 1, 1).getValues();
        for (var r = 0; r < raw.length; r++) {
            var k = String(raw[r][0] || '').trim();
            if (!k) continue;
            existing[k] = true;
            if (k.indexOf(prefix) === 0) {
                var n = parseInt(k.substring(prefix.length), 10);
                if (!isNaN(n) && n > maxSeq) maxSeq = n;
            }
        }
    }
    var seq = maxSeq + 1;
    var kode = prefix + String(seq).padStart(5, '0');
    while (existing[kode]) {
        seq++;
        kode = prefix + String(seq).padStart(5, '0');
    }
    return kode;
}
function catatPoinKeluar_(ss, sesi, item, kodeRef) {
    if (!ss) throw new Error('Spreadsheet tidak tersedia untuk pencatatan poin keluar.');
    if (!item) throw new Error('Item katalog tidak tersedia untuk pencatatan poin keluar.');
    if (!sesi || !sesi.id) {
        throw new Error('Sesi anggota tidak tersedia untuk pencatatan poin keluar.');
    }
    var sPoin = ss.getSheetByName('Poin_Anggota');
    if (!sPoin) {
        throw new Error('Sheet Poin_Anggota tidak ditemukan. Jalankan setupFase3() terlebih dahulu.');
    }
    var jumlah = Math.floor(Number(item['Poin_Dibutuhkan']) || 0);
    if (jumlah <= 0) {
        throw new Error('Poin_Dibutuhkan item katalog harus > 0 untuk pencatatan poin keluar.');
    }
    var idAnggota = String(sesi.id || '').trim();
    var namaAngg = String(sesi.nama || '');
    var idKatalog = String(item['ID_Katalog'] || '').trim();
    var namaItem = String(item['Nama'] || '').trim();
    var keterangan = 'Penukaran Poin: ' + namaItem + ' (' + idKatalog + ')';
    var kodeStr = String(kodeRef == null ? '' : kodeRef).trim();
    if (kodeStr) keterangan += ' | Voucher: ' + kodeStr;
    var idPoin = 'PKL' + String(Date.now()).slice(-8);
    sPoin.appendRow([
        idPoin,
        idAnggota,
        namaAngg,
        'Keluar',
        jumlah,
        keterangan,
        formatTanggal(new Date(), false, true),
        namaAngg || 'Sistem'
    ]);
    return idPoin;
}
function rollbackPoinKeluar_(ss, idPoin) {
    try {
        if (!ss) return;
        var target = String(idPoin == null ? '' : idPoin).trim();
        if (!target) return;
        var sPoin = ss.getSheetByName('Poin_Anggota');
        if (!sPoin || sPoin.getLastRow() <= 1) return;
        var jumlahBaris = sPoin.getLastRow() - 1;
        var values = sPoin.getRange(2, 1, jumlahBaris, 1).getValues();
        for (var i = values.length - 1; i >= 0; i--) {
            if (String(values[i][0] || '').trim() === target) {
                sPoin.deleteRow(i + 2);
                return;
            }
        }
        Logger.log('rollbackPoinKeluar_: ID_Poin ' + target + ' tidak ditemukan di Poin_Anggota.');
    } catch (e) {
        Logger.log('rollbackPoinKeluar_ error: ' + (e && e.message ? e.message : e));
    }
}
function buatItemKatalogTukarPoin(tok, data) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_poin');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Poin',
                'Operasi: buatItemKatalogTukarPoin | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        data = data || {};
        var nama = String(data.nama == null ? '' : data.nama).trim();
        if (nama.length < 1 || nama.length > 100) {
            throw new Error('Nama item katalog wajib diisi dan tidak melebihi 100 karakter');
        }
        var jenis = String(data.jenis_penukaran == null ? '' : data.jenis_penukaran).trim();
        var JENIS_VALID = ['DISKON_PEMBELIAN', 'DISKON_ANGSURAN', 'SALDO_SUKARELA'];
        if (JENIS_VALID.indexOf(jenis) === -1) {
            throw new Error('Jenis penukaran harus salah satu dari DISKON_PEMBELIAN, DISKON_ANGSURAN, atau SALDO_SUKARELA');
        }
        var poin = Number(data.poin_dibutuhkan);
        if (!isFinite(poin) || poin !== Math.floor(poin) || poin < 1 || poin > 1000000) {
            throw new Error('Poin dibutuhkan harus bilangan bulat antara 1 sampai 1.000.000');
        }
        var nilai = Number(data.nilai);
        if (!isFinite(nilai) || nilai <= 0 || nilai > 999999999.99) {
            throw new Error('Nilai penukaran harus lebih dari 0 dan tidak melebihi 999.999.999,99');
        }
        var masa = Number(data.masa_berlaku_hari);
        if (!isFinite(masa) || masa !== Math.floor(masa) || masa < 1 || masa > 3650) {
            throw new Error('Masa berlaku harus bilangan bulat hari antara 1 sampai 3650');
        }
        var sk = String(data.syarat_ketentuan == null ? '' : data.syarat_ketentuan);
        if (sk.length > 1000) {
            throw new Error('Syarat & ketentuan tidak boleh melebihi 1000 karakter');
        }
        var minBelanjaKtp = 0;
        var katBerlakuKtp = 'SEMUA';
        try {
            minBelanjaKtp = _validasiMinBelanjaPayload_(data.min_belanja);
        } catch (eMb) {
            throw new Error(eMb && eMb.message ? eMb.message : String(eMb));
        }
        try {
            katBerlakuKtp = _validasiKategoriBerlakuPayload_(data.kategori_berlaku);
        } catch (eKb) {
            throw new Error(eKb && eKb.message ? eKb.message : String(eKb));
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
        if (!sKtp) {
            setupFase5_TukarPoin_(ss);
            sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
            if (!sKtp) throw new Error('Sheet Katalog_Tukar_Poin tidak ditemukan.');
        }
        var idBaru = withLock_(function () {
            var raw = sKtp.getDataRange().getValues();
            var H = raw[0];
            var iNama = H.indexOf('Nama');
            var iStatus = H.indexOf('Status_Item');
            if (iNama === -1 || iStatus === -1) {
                throw new Error('Skema sheet Katalog_Tukar_Poin tidak valid.');
            }
            var namaLower = nama.toLowerCase();
            for (var r = 1; r < raw.length; r++) {
                var n = String(raw[r][iNama] || '').trim().toLowerCase();
                var s = String(raw[r][iStatus] || '').trim();
                if (n === namaLower && s === 'Aktif') {
                    throw new Error('Nama item katalog sudah digunakan');
                }
            }
            var idKatalog = generateIdKatalog_(ss);
            var tglNow = formatTanggal(new Date(), false, true);
            sKtp.appendRow([
                idKatalog,
                nama,
                jenis,
                poin,
                nilai,
                masa,
                sk,
                'Aktif',
                tglNow,
                '',
                String(sesi && sesi.nama ? sesi.nama : ''),
                minBelanjaKtp,
                katBerlakuKtp
            ]);
            return idKatalog;
        });
        logAktivitas_(sesi, 'BUAT', 'Poin',
            'Buat item katalog: ' + nama + ' (' + idBaru + ')', 'Sukses');
        return {
            success: true,
            message: 'Item katalog berhasil dibuat.',
            data: { id_katalog: idBaru }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            logAktivitas_(sesi, 'BUAT', 'Poin',
                'Gagal buat item katalog: ' + msg, 'Gagal');
        }
        return { success: false, message: msg };
    }
}
function daftarItemKatalogTukarPoin(tok, opts) {
    try {
        var sesi = cekAuth(tok);
        var admin = isAdminRole_(sesi.role);
        var hanyaAktif = admin ? !!(opts && opts.hanya_aktif) : true;
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
        if (!sKtp) {
            setupFase5_TukarPoin_(ss);
            sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
            if (!sKtp) throw new Error('Gagal mengambil katalog tukar poin.');
        }
        var rows = sheetToObjects(sKtp);
        var arr = [];
        for (var i = 0; i < rows.length; i++) {
            var r = rows[i];
            var statusItem = String(r['Status_Item'] || '').trim();
            if (hanyaAktif && statusItem !== 'Aktif') continue;
            var poin = Number(r['Poin_Dibutuhkan']);
            var nilai = Number(r['Nilai']);
            var masa = Number(r['Masa_Berlaku_Hari']);
            arr.push({
                id_katalog: String(r['ID_Katalog'] || ''),
                nama: String(r['Nama'] || ''),
                jenis_penukaran: String(r['Jenis_Penukaran'] || ''),
                poin_dibutuhkan: isFinite(poin) ? Math.floor(poin) : 0,
                nilai: isFinite(nilai) ? nilai : 0,
                masa_berlaku_hari: isFinite(masa) ? Math.floor(masa) : 0,
                syarat_ketentuan: String(r['Syarat_Ketentuan'] || ''),
                status_item: statusItem,
                tgl_dibuat: String(r['Tgl_Dibuat'] || ''),
                tgl_update: String(r['Tgl_Update'] || ''),
                dibuat_oleh: String(r['Dibuat_Oleh'] || ''),
                min_belanja: (function () { var n = Number(r['Min_Belanja']); return isFinite(n) ? n : 0; })(),
                kategori_berlaku: String(r['Kategori_Berlaku'] == null ? 'SEMUA' : r['Kategori_Berlaku'])
            });
        }
        arr.sort(function (a, b) {
            var d = a.poin_dibutuhkan - b.poin_dibutuhkan;
            if (d !== 0) return d;
            return a.nama.toLowerCase().localeCompare(b.nama.toLowerCase());
        });
        return { success: true, data: arr };
    } catch (e) {
        var msg = (e && e.message) ? e.message : 'Gagal mengambil katalog tukar poin.';
        return { success: false, message: msg };
    }
}
function updateItemKatalogTukarPoin(tok, idKatalog, patch) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_poin');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Poin',
                'Operasi: updateItemKatalogTukarPoin | id: ' +
                String(idKatalog == null ? '' : idKatalog) + ' | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idTarget = String(idKatalog == null ? '' : idKatalog).trim();
        if (!idTarget) throw new Error('ID katalog wajib diisi.');
        if (!patch || typeof patch !== 'object') {
            throw new Error('Patch tidak valid.');
        }
        var IMMUTABLE = {
            id_katalog: 'id_katalog', tgl_dibuat: 'tgl_dibuat',
            dibuat_oleh: 'dibuat_oleh'
        };
        var MUTABLE = {
            nama: 1, jenis_penukaran: 1, poin_dibutuhkan: 1,
            nilai: 1, masa_berlaku_hari: 1, syarat_ketentuan: 1,
            status_item: 1, min_belanja: 1, kategori_berlaku: 1
        };
        var canonical = {};
        var pKeys = Object.keys(patch);
        for (var k = 0; k < pKeys.length; k++) {
            var rawKey = pKeys[k];
            var lo = String(rawKey).toLowerCase();
            if (IMMUTABLE.hasOwnProperty(lo)) {
                throw new Error('Field ' + IMMUTABLE[lo] + ' tidak dapat diubah');
            }
            if (MUTABLE.hasOwnProperty(lo)) {
                canonical[lo] = patch[rawKey];
            }
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
        if (!sKtp) {
            setupFase5_TukarPoin_(ss);
            sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
            if (!sKtp) throw new Error('Sheet Katalog_Tukar_Poin tidak ditemukan.');
        }
        withLock_(function () {
            var found = ambilItemKatalog_(ss, idTarget);
            if (!found) throw new Error('Item katalog tidak ditemukan');
            var cur = found.row;
            var rowIdx = found.rowIdx;
            var newNama = cur['Nama'];
            var newJenis = cur['Jenis_Penukaran'];
            var newPoin = cur['Poin_Dibutuhkan'];
            var newNilai = cur['Nilai'];
            var newMasa = cur['Masa_Berlaku_Hari'];
            var newSk = cur['Syarat_Ketentuan'];
            var newStat = cur['Status_Item'];
            if (canonical.hasOwnProperty('nama')) {
                var n = String(canonical.nama == null ? '' : canonical.nama).trim();
                if (n.length < 1 || n.length > 100) {
                    throw new Error('Nama item katalog wajib diisi dan tidak melebihi 100 karakter');
                }
                newNama = n;
            }
            if (canonical.hasOwnProperty('jenis_penukaran')) {
                var j = String(canonical.jenis_penukaran == null ? '' :
                    canonical.jenis_penukaran).trim();
                var JENIS_VALID = ['DISKON_PEMBELIAN', 'DISKON_ANGSURAN', 'SALDO_SUKARELA'];
                if (JENIS_VALID.indexOf(j) === -1) {
                    throw new Error('Jenis penukaran harus salah satu dari DISKON_PEMBELIAN, DISKON_ANGSURAN, atau SALDO_SUKARELA');
                }
                newJenis = j;
            }
            if (canonical.hasOwnProperty('poin_dibutuhkan')) {
                var p = Number(canonical.poin_dibutuhkan);
                if (!isFinite(p) || p !== Math.floor(p) || p < 1 || p > 1000000) {
                    throw new Error('Poin dibutuhkan harus bilangan bulat antara 1 sampai 1.000.000');
                }
                newPoin = p;
            }
            if (canonical.hasOwnProperty('nilai')) {
                var v = Number(canonical.nilai);
                if (!isFinite(v) || v <= 0 || v > 999999999.99) {
                    throw new Error('Nilai penukaran harus lebih dari 0 dan tidak melebihi 999.999.999,99');
                }
                newNilai = v;
            }
            if (canonical.hasOwnProperty('masa_berlaku_hari')) {
                var m = Number(canonical.masa_berlaku_hari);
                if (!isFinite(m) || m !== Math.floor(m) || m < 1 || m > 3650) {
                    throw new Error('Masa berlaku harus bilangan bulat hari antara 1 sampai 3650');
                }
                newMasa = m;
            }
            if (canonical.hasOwnProperty('syarat_ketentuan')) {
                var s = String(canonical.syarat_ketentuan == null ? '' :
                    canonical.syarat_ketentuan);
                if (s.length > 1000) {
                    throw new Error('Syarat & ketentuan tidak boleh melebihi 1000 karakter');
                }
                newSk = s;
            }
            if (canonical.hasOwnProperty('status_item')) {
                var st = String(canonical.status_item == null ? '' :
                    canonical.status_item).trim();
                if (st !== 'Aktif' && st !== 'Nonaktif') {
                    throw new Error('Status tidak valid');
                }
                newStat = st;
            }
            var newMb = cur['Min_Belanja'] != null ? Number(cur['Min_Belanja']) || 0 : 0;
            var newKb = String(cur['Kategori_Berlaku'] == null ? 'SEMUA' : cur['Kategori_Berlaku']);
            if (canonical.hasOwnProperty('min_belanja')) {
                newMb = _validasiMinBelanjaPayload_(canonical.min_belanja);
            }
            if (canonical.hasOwnProperty('kategori_berlaku')) {
                newKb = _validasiKategoriBerlakuPayload_(canonical.kategori_berlaku);
            }
            var perluCekUnique = canonical.hasOwnProperty('nama') ||
                (canonical.hasOwnProperty('status_item') && newStat === 'Aktif');
            if (perluCekUnique && newStat === 'Aktif') {
                var raw = sKtp.getDataRange().getValues();
                var H = raw[0];
                var iId = H.indexOf('ID_Katalog');
                var iNama = H.indexOf('Nama');
                var iStatus = H.indexOf('Status_Item');
                if (iId === -1 || iNama === -1 || iStatus === -1) {
                    throw new Error('Skema sheet Katalog_Tukar_Poin tidak valid.');
                }
                var namaLower = String(newNama).toLowerCase();
                for (var r = 1; r < raw.length; r++) {
                    if (String(raw[r][iId]).trim() === idTarget) continue;
                    var n2 = String(raw[r][iNama] || '').trim().toLowerCase();
                    var s2 = String(raw[r][iStatus] || '').trim();
                    if (n2 === namaLower && s2 === 'Aktif') {
                        throw new Error('Nama item katalog sudah digunakan');
                    }
                }
            }
            var tglUpdate = formatTanggal(new Date(), false, true);
            sKtp.getRange(rowIdx, 1, 1, 13).setValues([[
                cur['ID_Katalog'],
                newNama,
                newJenis,
                newPoin,
                newNilai,
                newMasa,
                newSk,
                newStat,
                cur['Tgl_Dibuat'],
                tglUpdate,
                cur['Dibuat_Oleh'],
                newMb,
                newKb
            ]]);
        });
        var keys = Object.keys(canonical).join(',');
        logAktivitas_(sesi, 'EDIT', 'Poin',
            'Update item katalog: ' + idTarget + ' | fields: ' + keys, 'Sukses');
        return {
            success: true,
            message: 'Item katalog diperbarui.',
            data: { id_katalog: idTarget }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            logAktivitas_(sesi, 'EDIT', 'Poin',
                'Gagal update item katalog ' +
                String(idKatalog == null ? '' : idKatalog) + ': ' + msg, 'Gagal');
        }
        return { success: false, message: msg };
    }
}
function setStatusItemKatalogTukarPoin(tok, idKatalog, status) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_poin');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Poin',
                'Operasi: setStatusItemKatalogTukarPoin | id: ' +
                String(idKatalog == null ? '' : idKatalog) + ' | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idTarget = String(idKatalog == null ? '' : idKatalog).trim();
        if (!idTarget) throw new Error('ID katalog wajib diisi.');
        var statusBaru = String(status == null ? '' : status).trim();
        if (statusBaru !== 'Aktif' && statusBaru !== 'Nonaktif') {
            throw new Error('Status tidak valid');
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
        if (!sKtp) {
            setupFase5_TukarPoin_(ss);
            sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
            if (!sKtp) throw new Error('Sheet Katalog_Tukar_Poin tidak ditemukan.');
        }
        var statusLama = '';
        withLock_(function () {
            var found = ambilItemKatalog_(ss, idTarget);
            if (!found) throw new Error('Item katalog tidak ditemukan');
            var cur = found.row;
            var rowIdx = found.rowIdx;
            statusLama = String(cur['Status_Item'] || '').trim();
            var H = sKtp.getRange(1, 1, 1, sKtp.getLastColumn()).getValues()[0];
            var iStatus = H.indexOf('Status_Item');
            var iTglUpdate = H.indexOf('Tgl_Update');
            if (iStatus === -1 || iTglUpdate === -1) {
                throw new Error('Skema sheet Katalog_Tukar_Poin tidak valid.');
            }
            if (statusBaru === 'Aktif') {
                var raw = sKtp.getDataRange().getValues();
                var iId = H.indexOf('ID_Katalog');
                var iNama = H.indexOf('Nama');
                if (iId === -1 || iNama === -1) {
                    throw new Error('Skema sheet Katalog_Tukar_Poin tidak valid.');
                }
                var namaLower = String(cur['Nama'] || '').trim().toLowerCase();
                for (var r = 1; r < raw.length; r++) {
                    if (String(raw[r][iId]).trim() === idTarget) continue;
                    var n2 = String(raw[r][iNama] || '').trim().toLowerCase();
                    var s2 = String(raw[r][iStatus] || '').trim();
                    if (n2 === namaLower && s2 === 'Aktif') {
                        throw new Error('Nama item katalog sudah digunakan');
                    }
                }
            }
            sKtp.getRange(rowIdx, iStatus + 1).setValue(statusBaru);
            sKtp.getRange(rowIdx, iTglUpdate + 1)
                .setValue(formatTanggal(new Date(), false, true));
        });
        logAktivitas_(sesi, 'EDIT', 'Poin',
            'Set status item katalog: ' + idTarget + ' | ' +
            statusLama + ' -> ' + statusBaru, 'Sukses');
        return {
            success: true,
            message: 'Status item katalog diperbarui.',
            data: { id_katalog: idTarget, status_item: statusBaru }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            logAktivitas_(sesi, 'EDIT', 'Poin',
                'Gagal set status item katalog ' +
                String(idKatalog == null ? '' : idKatalog) + ': ' + msg, 'Gagal');
        }
        return { success: false, message: msg };
    }
}
function hapusItemKatalogTukarPoin(tok, idKatalog) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_poin');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Poin',
                'Operasi: hapusItemKatalogTukarPoin | id: ' +
                String(idKatalog == null ? '' : idKatalog) + ' | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idTarget = String(idKatalog == null ? '' : idKatalog).trim();
        if (!idTarget) throw new Error('ID katalog wajib diisi.');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
        if (!sKtp) {
            setupFase5_TukarPoin_(ss);
            sKtp = ss.getSheetByName('Katalog_Tukar_Poin');
            if (!sKtp) throw new Error('Sheet Katalog_Tukar_Poin tidak ditemukan.');
        }
        var found = ambilItemKatalog_(ss, idTarget);
        if (!found) throw new Error('Item katalog tidak ditemukan');
        var pakaiPesan = 'Item katalog sudah pernah dipakai. Nonaktifkan saja item ini.';
        var sheetCek = [
            { nama: 'Voucher', kolom: 'Keterangan' },
            { nama: 'Poin_Anggota', kolom: 'Keterangan' },
            { nama: 'Simpanan', kolom: 'Keterangan' }
        ];
        for (var i = 0; i < sheetCek.length; i++) {
            var sCek = ss.getSheetByName(sheetCek[i].nama);
            if (!sCek || sCek.getLastRow() < 2) continue;
            var rawCek = sCek.getDataRange().getValues();
            var Hcek = rawCek[0];
            var iKet = Hcek.indexOf(sheetCek[i].kolom);
            if (iKet === -1) continue;
            for (var rC = 1; rC < rawCek.length; rC++) {
                var ket = String(rawCek[rC][iKet] == null ? '' : rawCek[rC][iKet]);
                if (ket.indexOf(idTarget) !== -1) {
                    throw new Error(pakaiPesan);
                }
            }
        }
        withLock_(function () {
            var ulang = ambilItemKatalog_(ss, idTarget);
            if (!ulang) throw new Error('Item katalog tidak ditemukan');
            sKtp.deleteRow(ulang.rowIdx);
        });
        logAktivitas_(sesi, 'HAPUS', 'Poin',
            'Hapus item katalog: ' + idTarget, 'Sukses');
        return {
            success: true,
            message: 'Item katalog dihapus.',
            data: { id_katalog: idTarget }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            logAktivitas_(sesi, 'HAPUS', 'Poin',
                'Gagal hapus item katalog ' +
                String(idKatalog == null ? '' : idKatalog) + ': ' + msg, 'Gagal');
        }
        return { success: false, message: msg };
    }
}
function tukarPoinAnggota(tok, idKatalog) {
    var sesi = null;
    var idTarget = String(idKatalog == null ? '' : idKatalog).trim();
    try {
        sesi = cekAuth(tok);
        if (!idTarget) throw new Error('ID katalog wajib diisi.');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var foundPre = ambilItemKatalog_(ss, idTarget);
        if (!foundPre) throw new Error('Item katalog tidak tersedia');
        var itemPre = foundPre.row;
        if (itemPre['Status_Item'] !== 'Aktif') {
            throw new Error('Item katalog tidak tersedia');
        }
        var jenisPre = itemPre['Jenis_Penukaran'];
        if (jenisPre === 'DISKON_PEMBELIAN' || jenisPre === 'DISKON_ANGSURAN') {
            if (!(Number(itemPre['Nilai']) > 0) || Math.floor(Number(itemPre['Masa_Berlaku_Hari']) || 0) < 1) {
                throw new Error('Konfigurasi item katalog tidak valid');
            }
        } else if (jenisPre !== 'SALDO_SUKARELA') {
            throw new Error('Jenis penukaran tidak dikenali: ' + jenisPre);
        }
        var hasil = withLock_(function () {
            var found = ambilItemKatalog_(ss, idTarget);
            if (!found) throw new Error('Item katalog tidak tersedia');
            var item = found.row;
            if (item['Status_Item'] !== 'Aktif') {
                throw new Error('Item katalog tidak tersedia');
            }
            var jenis = item['Jenis_Penukaran'];
            if (jenis === 'DISKON_PEMBELIAN' || jenis === 'DISKON_ANGSURAN') {
                if (!(Number(item['Nilai']) > 0) || Math.floor(Number(item['Masa_Berlaku_Hari']) || 0) < 1) {
                    throw new Error('Konfigurasi item katalog tidak valid');
                }
            } else if (jenis !== 'SALDO_SUKARELA') {
                throw new Error('Jenis penukaran tidak dikenali: ' + jenis);
            }
            var sPoin = ss.getSheetByName('Poin_Anggota');
            var rowsPoin = (sPoin && sPoin.getLastRow() > 1)
                ? sheetToObjects(sPoin).filter(function (r) { return r['ID_Poin']; })
                : [];
            var saldo = hitungSaldoPoin_(rowsPoin, sesi.id);
            var poinDibutuhkan = Math.floor(Number(item['Poin_Dibutuhkan']) || 0);
            if (saldo < poinDibutuhkan) {
                throw new Error('Saldo poin tidak cukup. Saldo Anda: ' + saldo +
                    ', dibutuhkan: ' + poinDibutuhkan);
            }
            if (jenis === 'DISKON_PEMBELIAN' || jenis === 'DISKON_ANGSURAN') {
                var tipeVc = (jenis === 'DISKON_PEMBELIAN') ? 'DISKON' : 'DISKON_ANGSURAN';
                var voucher = terbitkanVoucherDariKatalog_(ss, sesi, item, tipeVc);
                try {
                    catatPoinKeluar_(ss, sesi, item, voucher.kode);
                } catch (ePoin) {
                    throw new Error('Transaksi gagal: ' + ePoin.message);
                }
                return {
                    jenis: jenis,
                    poin_dipotong: poinDibutuhkan,
                    voucher: {
                        kode: voucher.kode,
                        tipe: voucher.tipe,
                        nilai: voucher.nilai,
                        tglExpired: voucher.tglExpired,
                        syaratKetentuan: voucher.syaratKetentuan
                    }
                };
            }
            var idPoin = catatPoinKeluar_(ss, sesi, item, null);
            var simpanan;
            try {
                simpanan = appendSimpananSukarela_(ss, sesi, item);
            } catch (eSp) {
                rollbackPoinKeluar_(ss, idPoin);
                throw new Error('Transaksi gagal: ' + eSp.message);
            }
            return {
                jenis: 'SALDO_SUKARELA',
                poin_dipotong: poinDibutuhkan,
                simpanan: {
                    id_simpanan: simpanan.idSimpanan,
                    jumlah: simpanan.jumlah
                }
            };
        });
        try {
            var pesanNotif = '';
            if (hasil.voucher) {
                pesanNotif = 'Voucher ' + hasil.voucher.kode + ' berlaku sampai ' +
                    hasil.voucher.tglExpired + '. Poin dipotong: ' + hasil.poin_dipotong + '.';
            } else if (hasil.simpanan) {
                var jumlahFmt;
                try { jumlahFmt = Number(hasil.simpanan.jumlah).toLocaleString('id-ID'); }
                catch (_e) { jumlahFmt = String(hasil.simpanan.jumlah); }
                pesanNotif = 'Saldo Simpanan Sukarela bertambah Rp ' + jumlahFmt +
                    '. Poin dipotong: ' + hasil.poin_dipotong + '.';
            }
            if (pesanNotif) {
                tambahNotifikasiInternal_(ss, sesi.id, '🎁 Penukaran Poin Berhasil',
                    pesanNotif, 'SUKSES');
            }
        } catch (exNotif) {
            Logger.log('tukarPoinAnggota: notifikasi gagal — ' +
                (exNotif && exNotif.message ? exNotif.message : exNotif));
        }
        try {
            var detailJson = JSON.stringify({
                id_katalog: idTarget,
                jenis: hasil.jenis,
                poin: hasil.poin_dipotong
            });
            logAktivitas_(sesi, 'TUKAR_POIN', 'Poin', detailJson, 'Sukses');
        } catch (exLog) {
            Logger.log('tukarPoinAnggota: logAktivitas_ gagal — ' +
                (exLog && exLog.message ? exLog.message : exLog));
        }
        return {
            success: true,
            message: 'Penukaran poin berhasil.',
            data: hasil
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            try {
                logAktivitas_(sesi, 'TUKAR_POIN', 'Poin',
                    'Gagal: ' + msg + ' | id_katalog: ' + idTarget, 'Gagal');
            } catch (_ignored) { }
        }
        return { success: false, message: msg };
    }
}
function daftarItemKatalogAktifAnggota(tok) {
    try {
        var sesi = cekAuth(tok);
        var result = daftarItemKatalogTukarPoin(tok, { hanya_aktif: true });
        if (!result || result.success === false) return result;
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPoin = ss.getSheetByName('Poin_Anggota');
        var rowsPoin = (sPoin && sPoin.getLastRow() > 1)
            ? sheetToObjects(sPoin).filter(function (r) { return r['ID_Poin']; })
            : [];
        var saldoPoin = hitungSaldoPoin_(rowsPoin, sesi.id);
        return {
            success: true,
            data: {
                items: result.data || [],
                saldoPoin: saldoPoin
            }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        return { success: false, message: msg };
    }
}