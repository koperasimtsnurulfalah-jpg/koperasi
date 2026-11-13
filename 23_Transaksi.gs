function setupSheetTransaksi() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sT = ss.getSheetByName('Transaksi') || ss.insertSheet('Transaksi');
        if (sT.getLastRow() === 0 || sT.getRange(1, 1).getValue() !== 'ID_Transaksi') {
            sT.clearContents();
            sT.getRange(1, 1, 1, 9).setValues([['ID_Transaksi', 'ID_Anggota', 'Nama_Anggota', 'Tgl_Transaksi', 'Total', 'Metode', 'Status', 'Catatan', 'Tgl_Dibuat']]);
        }
        var sD = ss.getSheetByName('Detail_Transaksi') || ss.insertSheet('Detail_Transaksi');
        if (sD.getLastRow() === 0 || sD.getRange(1, 1).getValue() !== 'ID_Detail') {
            sD.clearContents();
            sD.getRange(1, 1, 1, 7).setValues([['ID_Detail', 'ID_Transaksi', 'ID_Produk', 'Nama_Produk', 'Harga_Satuan', 'Jumlah', 'Subtotal']]);
        }
        return { success: true, message: 'Sheet Transaksi & Detail_Transaksi berhasil dibuat.' };
    } catch (e) { return { success: false, message: e.message }; }
}
function nextIdTransaksi_(sheet) {
    var tglStr = Utilities.formatDate(new Date(), ZONA_WIB, 'yyyyMMdd');
    var prefix = 'TRX-' + tglStr + '-';
    var maxSeq = 0;
    if (sheet.getLastRow() > 1) {
        var raw = sheet.getDataRange().getValues();
        var iId = raw[0].indexOf('ID_Transaksi');
        raw.slice(1).forEach(function (r) {
            var id = String(r[iId] || '');
            if (id.indexOf(prefix) === 0) {
                var seq = parseInt(id.slice(prefix.length), 10);
                if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
            }
        });
    }
    return prefix + String(maxSeq + 1).padStart(3, '0');
}
function checkout(token, items, catatan, kodeVoucher) {
    var lock = null;
    try {
        var sess = cekAuth(token);
        if (!items || !items.length) throw new Error('Keranjang kosong.');
        var cekFormat = cekFormatKodeVoucher_(kodeVoucher);
        if (!cekFormat.valid) {
            try {
                var detailFmt = JSON.stringify({
                    kode_error: cekFormat.kode_error,
                    ID_Anggota: sess.id,
                    Jumlah_Voucher_Dikirim: Array.isArray(kodeVoucher) ? kodeVoucher.length : 0,
                    Kanal: 'checkout'
                });
                logAktivitas_(sess, 'VALIDASI_GAGAL', 'Voucher', detailFmt, 'Gagal');
            } catch (eLogFmt) {
                Logger.log('logAktivitas_ VALIDASI_GAGAL (format) gagal: ' + eLogFmt.message);
            }
            return {
                success: false,
                message: cekFormat.message,
                kode_error: cekFormat.kode_error
            };
        }
        lock = LockService.getScriptLock();
        if (!lock.tryLock(20000)) {
            throw new Error('Sistem sedang sibuk memproses transaksi lain. Mohon coba lagi sebentar.');
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPr = getSheet_('Produk');
        var sT = ss.getSheetByName('Transaksi');
        var sD = ss.getSheetByName('Detail_Transaksi');
        if (!sT || !sD) { setupSheetTransaksi(); sT = ss.getSheetByName('Transaksi'); sD = ss.getSheetByName('Detail_Transaksi'); }
        var rawProd = sPr.getDataRange().getValues();
        var hProd = rawProd[0];
        var iIdPrd = hProd.indexOf('ID_Produk');
        var iStok = hProd.indexOf('Stok');
        var iStatus = hProd.indexOf('Status');
        var iNmPrd = hProd.indexOf('Nama');
        var iHrgPrd = hProd.indexOf('Harga_Tunai');
        if (iHrgPrd === -1) throw new Error('Kolom "Harga_Tunai" tidak ditemukan pada sheet Produk.');
        var rowMap = {};
        for (var r = 1; r < rawProd.length; r++) {
            var pid = String(rawProd[r][iIdPrd]).trim();
            if (pid) rowMap[pid] = r + 1;
        }
        var qtyMap = {};
        var urutanProduk = [];
        for (var k = 0; k < items.length; k++) {
            var itRaw = items[k] || {};
            var pidRaw = String(itRaw.id_produk || '').trim();
            if (!pidRaw) throw new Error('Item keranjang tidak valid (ID produk kosong).');
            var qtyRaw = Number(itRaw.jumlah);
            if (!isFinite(qtyRaw) || qtyRaw <= 0 || Math.floor(qtyRaw) !== qtyRaw) {
                throw new Error('Jumlah produk tidak valid.');
            }
            if (!qtyMap[pidRaw]) { qtyMap[pidRaw] = 0; urutanProduk.push(pidRaw); }
            qtyMap[pidRaw] += qtyRaw;
        }
        if (!urutanProduk.length) throw new Error('Keranjang kosong.');
        var serverItems = [];
        for (var u = 0; u < urutanProduk.length; u++) {
            var pidSrv = urutanProduk[u];
            var rowIdxSrv = rowMap[pidSrv];
            if (!rowIdxSrv) throw new Error('Produk dengan ID "' + pidSrv + '" tidak ditemukan.');
            var rowDataSrv = rawProd[rowIdxSrv - 1];
            var namaSrv = String(rowDataSrv[iNmPrd] || '');
            if (String(rowDataSrv[iStatus]).trim() !== 'Aktif') throw new Error('Produk "' + namaSrv + '" sudah tidak aktif.');
            var qtySrv = qtyMap[pidSrv];
            var stokNow = Number(rowDataSrv[iStok]) || 0;
            if (stokNow < qtySrv) throw new Error('Stok "' + namaSrv + '" tidak cukup. Tersisa: ' + stokNow + ' pcs.');
            var hargaSrv = Number(rowDataSrv[iHrgPrd]) || 0;
            if (hargaSrv <= 0) throw new Error('Harga produk "' + namaSrv + '" tidak valid.');
            serverItems.push({
                id_produk: pidSrv,
                nama: namaSrv,
                harga: hargaSrv,
                jumlah: qtySrv,
                subtotal: hargaSrv * qtySrv
            });
        }
        items = serverItems;
        var idTrx = nextIdTransaksi_(sT);
        var subtotal = items.reduce(function (s, it) { return s + (Number(it.subtotal) || 0); }, 0);
        var tgl = formatTanggal(new Date(), false, true);
        var voucherInfo = null;
        var diskon = 0;
        var subtotalBerlaku = 0;
        var subtotalBerlakuTercatat = false;
        var kdVoucher = String(kodeVoucher || '').trim();
        if (kdVoucher) {
            var sVc = getSheet_('Voucher');
            var rawVc = sVc.getDataRange().getValues();
            var headerVc = rawVc[0] || [];
            var idxKdVc = headerVc.indexOf('Kode_Voucher');
            var idxMb = headerVc.indexOf('Min_Belanja');
            var idxKb = headerVc.indexOf('Kategori_Berlaku');
            var kdUpper = kdVoucher.toUpperCase();
            var rowVc = null;
            if (idxKdVc !== -1) {
                for (var rVc = 1; rVc < rawVc.length; rVc++) {
                    if (String(rawVc[rVc][idxKdVc]).trim().toUpperCase() === kdUpper) {
                        rowVc = rawVc[rVc];
                        break;
                    }
                }
            }
            var rawMinBelanja = (rowVc && idxMb !== -1) ? rowVc[idxMb] : 0;
            var rawKategoriBerlaku = (rowVc && idxKb !== -1) ? rowVc[idxKb] : 'SEMUA';
            var minBelanja = parseMinBelanja_(rawMinBelanja, kdUpper);
            var kategoriBerlaku = parseKategoriBerlaku_(rawKategoriBerlaku, kdUpper);
            subtotalBerlaku = hitungSubtotalBerlaku_(items, kategoriBerlaku, sPr);
            subtotalBerlakuTercatat = true;
            if (minBelanja > 0 || kategoriBerlaku !== 'SEMUA') {
                var sheetKategori = ss.getSheetByName('Kategori');
                var namaKategori = resolveNamaKategori_(kategoriBerlaku, sheetKategori);
                var hasilSk = validasiSkVoucher_({
                    voucher: { Nilai_Diskon: 0 },
                    subtotalBerlaku: subtotalBerlaku,
                    kategoriBerlaku: kategoriBerlaku,
                    minBelanja: minBelanja,
                    namaKategori: namaKategori,
                    modePreview: false
                });
                if (!hasilSk.sukses) {
                    try {
                        var detailSk = JSON.stringify({
                            Kode_Voucher: kdUpper,
                            ID_Anggota: sess.id,
                            kode_error: hasilSk.kode_error,
                            Min_Belanja: minBelanja,
                            Subtotal_Berlaku: subtotalBerlaku,
                            Jumlah_Item: items.length
                        });
                        logAktivitas_(sess, 'VALIDASI_GAGAL', 'Voucher', detailSk, 'Gagal');
                    } catch (eLogSk) {
                        Logger.log('logAktivitas_ VALIDASI_GAGAL (S&K) gagal: ' + eLogSk.message);
                    }
                    return {
                        success: false,
                        message: hasilSk.message,
                        kode_error: hasilSk.kode_error
                    };
                }
            }
            voucherInfo = validasiVoucher_(ss, kdVoucher, sess.id, subtotalBerlaku);
            diskon = voucherInfo.diskon;
        }
        var total = Math.max(0, subtotal - diskon);
        var catatanFinal = String(catatan || '');
        if (voucherInfo) {
            catatanFinal += (catatanFinal ? ' | ' : '') +
                'Voucher ' + voucherInfo.kode + ' (-Rp ' + diskon.toLocaleString('id-ID') + ')';
        }
        sT.appendRow([idTrx, sess.id, sess.nama, tgl, total, 'Tunai', 'Menunggu Konfirmasi', catatanFinal, tgl]);
        sT.getRange(sT.getLastRow(), 5).setNumberFormat('#,##0');
        var threshold = parseInt(getKonfigurasi_('stok_kritis_threshold')) || STOK_KRITIS;
        var stokKritisBaru = [];
        for (var j = 0; j < items.length; j++) {
            var item = items[j];
            var idDet = idTrx + '-' + String(j + 1).padStart(2, '0');
            sD.appendRow([idDet, idTrx, item.id_produk, item.nama, Number(item.harga), Number(item.jumlah), Number(item.subtotal)]);
            var lr2 = sD.getLastRow();
            sD.getRange(lr2, 5).setNumberFormat('#,##0');
            sD.getRange(lr2, 7).setNumberFormat('#,##0');
            var rIdx = rowMap[item.id_produk];
            var stokLama = Number(rawProd[rIdx - 1][iStok]) || 0;
            var stokBaru2 = stokLama - Number(item.jumlah);
            sPr.getRange(rIdx, iStok + 1).setValue(stokBaru2);
            logPerubahanStok_(ss, item.id_produk, item.nama, 'CHECKOUT', stokLama, Number(item.jumlah), stokBaru2, idTrx, 'Checkout oleh ' + sess.nama, sess.nama);
            if (stokBaru2 < threshold) stokKritisBaru.push({ nama: item.nama, stok: stokBaru2 });
        }
        try {
            tambahNotifikasiInternal_(ss, sess.id, '🕒 Pesanan Menunggu Konfirmasi',
                'Pesanan ' + idTrx + ' senilai Rp ' + total.toLocaleString('id-ID') + ' telah dibuat dan menunggu konfirmasi pembayaran oleh admin. Poin loyalitas akan diberikan setelah pembayaran dikonfirmasi.', 'INFO');
        } catch (ex) { }
        if (stokKritisBaru.length) {
            try {
                var emailAdmin = getEmailAdmin_();
                if (emailAdmin) kirimEmailAlertStokKritis_(emailAdmin, stokKritisBaru);
            } catch (ex) { }
        }
        var voucherWarning = null;
        if (voucherInfo) {
            try {
                markVoucherDipakai_(ss, voucherInfo.kode, idTrx, sess.id);
            } catch (exV) {
                Logger.log('markVoucherDipakai_ error (idTrx=' + idTrx + ', kode=' +
                    voucherInfo.kode + '): ' + exV.message);
                voucherWarning = 'Voucher ' + voucherInfo.kode +
                    ' tidak dapat ditandai terpakai (transaksi tetap tersimpan): ' + exV.message;
            }
            try {
                tambahNotifikasiInternal_(ss, sess.id, '🎟️ Voucher Digunakan',
                    'Voucher ' + voucherInfo.kode + ' senilai Rp ' + diskon.toLocaleString('id-ID') +
                    ' telah dipakai pada transaksi ' + idTrx + '.', 'INFO');
            } catch (ex) { }
        }
        logAktivitas_(sess, 'BUAT', 'Transaksi', 'Checkout: ' + idTrx + ' | Total: Rp ' + total.toLocaleString('id-ID') +
            (voucherInfo
                ? ' | Voucher: ' + voucherInfo.kode + ' (-Rp ' + diskon.toLocaleString('id-ID') + ')' +
                ' | Subtotal_Berlaku: Rp ' +
                (subtotalBerlakuTercatat ? subtotalBerlaku : subtotal).toLocaleString('id-ID')
                : ''), 'Sukses');
        return {
            success: true,
            message: 'Pesanan berhasil dibuat! Menunggu konfirmasi pembayaran oleh admin.',
            status: 'Menunggu Konfirmasi',
            id_transaksi: idTrx,
            subtotal: subtotal,
            diskon: diskon,
            total: total,
            jumlah_item: items.length,
            voucher: voucherInfo ? { kode: voucherInfo.kode, nilai: voucherInfo.nilai, diskon: diskon } : null,
            voucher_warning: voucherWarning
        };
    } catch (e) {
        return { success: false, message: e.message };
    } finally {
        if (lock) { try { lock.releaseLock(); } catch (eRel) { } }
    }
}
function getEmailAnggota_(idAnggota) {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sA = ss.getSheetByName('Anggota');
        if (!sA) return '';
        var raw = sA.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Anggota'), iE = H.indexOf('Email');
        var row = raw.slice(1).find(function (r) { return String(r[iId]).trim() === idAnggota; });
        return row ? String(row[iE] || '') : '';
    } catch (e) { return ''; }
}
function getRiwayatTransaksi(token) {
    try {
        var sess = cekAuth(token);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sT = ss.getSheetByName('Transaksi');
        if (!sT) return { success: true, data: [] };
        var all = sheetToObjects(sT).filter(function (r) { return r['ID_Transaksi']; });
        var hasil = sess.role === 'Admin' ? all : all.filter(function (r) { return r['ID_Anggota'] === sess.id; });
        hasil.reverse();
        return { success: true, data: hasil };
    } catch (e) { return { success: false, message: e.message }; }
}
function getDetailTransaksi(token, idTransaksi) {
    try {
        var sess = cekAuth(token);
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sT = ss.getSheetByName('Transaksi');
        var sD = ss.getSheetByName('Detail_Transaksi');
        if (!sT || !sD) throw new Error('Sheet transaksi belum ada. Jalankan setupSheetTransaksi().');
        var headers = sheetToObjects(sT).filter(function (r) { return r['ID_Transaksi'] === idTransaksi; });
        if (!headers.length) throw new Error('Transaksi tidak ditemukan.');
        var trx = headers[0];
        if (sess.role !== 'Admin' && trx['ID_Anggota'] !== sess.id) throw new Error('Akses ditolak.');
        var details = sheetToObjects(sD).filter(function (r) { return r['ID_Transaksi'] === idTransaksi; });
        return { success: true, data: { header: trx, details: details } };
    } catch (e) { return { success: false, message: e.message }; }
}
function updateStatusTransaksi(token, idTransaksi, status) {
    try {
        var sesi = cekAuth(token, ['Admin']);
        var valid = ['Pending', 'Selesai', 'Dibatalkan'];
        if (valid.indexOf(status) === -1) throw new Error('Status tidak valid.');
        var sT = getSheet_('Transaksi');
        var raw = sT.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Transaksi'), iSt = H.indexOf('Status');
        var rowIdx = -1;
        for (var i = 1; i < raw.length; i++) {
            if (String(raw[i][iId]).trim() === idTransaksi) { rowIdx = i + 1; break; }
        }
        if (rowIdx === -1) throw new Error('Transaksi tidak ditemukan.');
        sT.getRange(rowIdx, iSt + 1).setValue(status);
        logAktivitas_(sesi, 'UPDATE_STATUS', 'Transaksi', 'Update status ' + idTransaksi + ' → ' + status, 'Sukses');
        return { success: true, message: 'Status diperbarui menjadi ' + status + '.' };
    } catch (e) { return { success: false, message: e.message }; }
}

function berikanPoinPembelian_(ss, idAnggota, namaAnggota, total, idTrx, olehNama) {
    try {
        var rasioRaw = getKonfigurasi_('rupiah_per_poin_dasar');
        var rasio = parseInt(rasioRaw, 10);
        if (!isFinite(rasio) || rasio < 1) rasio = 10000;
        var poinDasar = (Number(total) || 0) / rasio;
        var rowsPoin = sheetToObjects(ss.getSheetByName('Poin_Anggota'));
        var saldoSebelum = hitungSaldoPoin_(rowsPoin, idAnggota);
        var detailLvl = hitungLevelLoyalitas_(saldoSebelum);
        var poinAkhir = bulatkanPoin_(poinDasar * detailLvl.pengganda);
        if (poinAkhir > 0) {
            tambahPoin_(ss, idAnggota, namaAnggota, poinAkhir,
                'Pembelian ' + idTrx + ' (Rp ' + (Number(total) || 0).toLocaleString('id-ID') +
                ', Lv ' + detailLvl.level + ' x' + detailLvl.pengganda.toFixed(1) + ')',
                olehNama || namaAnggota, 'Masuk');
            try {
                tambahNotifikasiInternal_(ss, idAnggota,
                    '🎁 +' + poinAkhir + ' Poin Diperoleh!',
                    'Anda mendapat ' + poinAkhir + ' poin dari transaksi ' + idTrx +
                    ' (Lv ' + detailLvl.namaLevel + ' x' + detailLvl.pengganda.toFixed(1) + ').', 'SUKSES');
            } catch (exNotif) { }
        }
        return poinAkhir;
    } catch (e) { Logger.log('berikanPoinPembelian_ error: ' + e.message); return 0; }
}
function getPembelianMenungguKonfirmasi(token) {
    try {
        // FIX #3: gunakan cekIzin('proses_transaksi') sesuai PERMISSION_MATRIX
        // — izin ini mencakup Super_Admin, Admin, Bendahara, Operator (sesuai desain)
        cekIzin(token, 'proses_transaksi');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sT = ss.getSheetByName('Transaksi');
        var sD = ss.getSheetByName('Detail_Transaksi');
        if (!sT) return { success: true, data: [] };
        var trxList = sheetToObjects(sT).filter(function (r) {
            return r['ID_Transaksi'] && String(r['Status']).trim() === 'Menunggu Konfirmasi';
        });
        var detailMap = {};
        if (sD) {
            sheetToObjects(sD).forEach(function (d) {
                var idt = String(d['ID_Transaksi'] || '').trim();
                if (!idt) return;
                if (!detailMap[idt]) detailMap[idt] = [];
                detailMap[idt].push({
                    nama: String(d['Nama_Produk'] || ''),
                    jumlah: Number(d['Jumlah']) || 0,
                    subtotal: Number(d['Subtotal']) || 0
                });
            });
        }
        var data = trxList.map(function (t) {
            var id = String(t['ID_Transaksi'] || '').trim();
            return {
                ID_Transaksi: id,
                ID_Anggota: String(t['ID_Anggota'] || ''),
                Nama_Anggota: String(t['Nama_Anggota'] || ''),
                Tgl_Transaksi: String(t['Tgl_Transaksi'] || ''),
                Total: Number(t['Total']) || 0,
                Metode: String(t['Metode'] || ''),
                Catatan: String(t['Catatan'] || ''),
                items: detailMap[id] || []
            };
        });
        data.reverse();
        return { success: true, data: data };
    } catch (e) { return { success: false, message: e.message }; }
}
function konfirmasiPembelian(token, idTransaksi, disetujui, alasanTolak) {
    var lock = null;
    try {
        // FIX #3: gunakan cekIzin('proses_transaksi') sesuai PERMISSION_MATRIX
        var sesi = cekIzin(token, 'proses_transaksi');
        if (!disetujui) {
            if (!alasanTolak || String(alasanTolak).trim().length < 5) {
                return { success: false, message: 'Alasan penolakan minimal 5 karakter.' };
            }
        }
        lock = LockService.getScriptLock();
        if (!lock.tryLock(20000)) throw new Error('Sistem sedang sibuk memproses. Mohon coba lagi.');
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sT = getSheet_('Transaksi');
        var raw = sT.getDataRange().getValues();
        var H = raw[0];
        var iId = H.indexOf('ID_Transaksi'), iSt = H.indexOf('Status'),
            iIdA = H.indexOf('ID_Anggota'), iNm = H.indexOf('Nama_Anggota'),
            iTot = H.indexOf('Total'), iTgl = H.indexOf('Tgl_Transaksi');
        var rowIdx = -1, rowData = null;
        for (var i = 1; i < raw.length; i++) {
            if (String(raw[i][iId]).trim() === String(idTransaksi).trim()) { rowIdx = i + 1; rowData = raw[i]; break; }
        }
        if (rowIdx === -1) throw new Error('Transaksi tidak ditemukan.');
        if (String(rowData[iSt]).trim() !== 'Menunggu Konfirmasi') {
            return { success: false, message: 'Status transaksi telah berubah. Silakan refresh halaman.' };
        }
        var idAnggota = String(rowData[iIdA] || '');
        var namaAnggota = String(rowData[iNm] || '');
        var total = Number(rowData[iTot]) || 0;
        if (disetujui) {
            sT.getRange(rowIdx, iSt + 1).setValue('Selesai');
            var poinDiberi = berikanPoinPembelian_(ss, idAnggota, namaAnggota, total, idTransaksi, sesi.nama);
            try {
                var emailMbr = getEmailAnggota_(idAnggota);
                if (emailMbr) {
                    var sD = ss.getSheetByName('Detail_Transaksi');
                    var detailProduk = '';
                    if (sD) {
                        detailProduk = sheetToObjects(sD)
                            .filter(function (d) { return String(d['ID_Transaksi']).trim() === String(idTransaksi).trim(); })
                            .map(function (d) { return '- ' + d['Nama_Produk'] + ' x' + d['Jumlah'] + ' = Rp ' + (Number(d['Subtotal']) || 0).toLocaleString('id-ID'); })
                            .join('\n');
                    }
                    kirimEmailKonfirmasiTrx_(emailMbr, namaAnggota, idTransaksi, String(rowData[iTgl] || ''), total, detailProduk);
                }
            } catch (exMail) { Logger.log('konfirmasiPembelian email error: ' + exMail.message); }
            try {
                tambahNotifikasiInternal_(ss, idAnggota, '✅ Pembayaran Dikonfirmasi',
                    'Pembayaran transaksi ' + idTransaksi + ' senilai Rp ' + total.toLocaleString('id-ID') + ' telah dikonfirmasi oleh admin. Terima kasih!', 'SUKSES');
            } catch (exN) { }
            logAktivitas_(sesi, 'KONFIRMASI_PEMBELIAN', 'Transaksi',
                'Konfirmasi pembayaran ' + idTransaksi + ' | Total Rp ' + total.toLocaleString('id-ID') + ' | Poin: ' + poinDiberi, 'Sukses');
            return { success: true, message: 'Pembayaran pembelian berhasil dikonfirmasi.' };
        } else {
            sT.getRange(rowIdx, iSt + 1).setValue('Dibatalkan');
            // FIX #12: rollback voucher yang digunakan saat checkout jika ada
            // Sheet Transaksi tidak menyimpan kode voucher, tapi sheet Voucher
            // menyimpan ID_Transaksi_Pakai — gunakan rollbackVoucherAngsuran_
            // (yang bekerja pada ID_Transaksi_Pakai) untuk mengembalikan voucher
            try {
                var sVcRb = ss.getSheetByName('Voucher');
                if (sVcRb) {
                    var rawVcRb = sVcRb.getDataRange().getValues();
                    var hVcRb = rawVcRb[0];
                    var iKdRb = hVcRb.indexOf('Kode_Voucher');
                    var iItRb = hVcRb.indexOf('ID_Transaksi_Pakai');
                    if (iKdRb !== -1 && iItRb !== -1) {
                        for (var rv = 1; rv < rawVcRb.length; rv++) {
                            if (String(rawVcRb[rv][iItRb]).trim() === String(idTransaksi).trim()) {
                                var kodeVcRb = String(rawVcRb[rv][iKdRb]).trim();
                                if (kodeVcRb) {
                                    try {
                                        rollbackVoucherAngsuran_(ss, kodeVcRb, idTransaksi);
                                        Logger.log('konfirmasiPembelian rollback voucher: ' + kodeVcRb + ' untuk ' + idTransaksi);
                                    } catch (exRb) {
                                        Logger.log('konfirmasiPembelian rollback voucher error: ' + exRb.message);
                                    }
                                }
                                break;
                            }
                        }
                    }
                }
            } catch (exVcRb) { Logger.log('konfirmasiPembelian cek voucher rollback error: ' + exVcRb.message); }
            try {
                var sD2 = ss.getSheetByName('Detail_Transaksi');
                var sPr = getSheet_('Produk');
                if (sD2 && sPr) {
                    var rawPr = sPr.getDataRange().getValues();
                    var hPr = rawPr[0];
                    var iPid = hPr.indexOf('ID_Produk'), iStk = hPr.indexOf('Stok'), iNmP = hPr.indexOf('Nama');
                    var prMap = {};
                    for (var p = 1; p < rawPr.length; p++) { var pid = String(rawPr[p][iPid]).trim(); if (pid) prMap[pid] = p + 1; }
                    sheetToObjects(sD2)
                        .filter(function (d) { return String(d['ID_Transaksi']).trim() === String(idTransaksi).trim(); })
                        .forEach(function (d) {
                            var pid = String(d['ID_Produk'] || '').trim();
                            var qty = Number(d['Jumlah']) || 0;
                            var ridx = prMap[pid];
                            if (ridx && qty > 0) {
                                var stokLama = Number(rawPr[ridx - 1][iStk]) || 0;
                                var stokBaru = stokLama + qty;
                                sPr.getRange(ridx, iStk + 1).setValue(stokBaru);
                                logPerubahanStok_(ss, pid, String(d['Nama_Produk'] || rawPr[ridx - 1][iNmP] || ''),
                                    'KOREKSI', stokLama, qty, stokBaru, idTransaksi, 'Pembatalan pembelian (tolak konfirmasi)', sesi.nama);
                            }
                        });
                }
            } catch (exStok) { Logger.log('konfirmasiPembelian restore stok error: ' + exStok.message); }
            try {
                tambahNotifikasiInternal_(ss, idAnggota, '❌ Pembayaran Ditolak',
                    'Pembayaran transaksi ' + idTransaksi + ' ditolak oleh admin. Alasan: ' + String(alasanTolak || '-') + '. Stok produk telah dikembalikan.', 'PERINGATAN');
            } catch (exN2) { }
            logAktivitas_(sesi, 'TOLAK_PEMBELIAN', 'Transaksi',
                'Tolak pembayaran ' + idTransaksi + ' | Alasan: ' + String(alasanTolak || '-'), 'Sukses');
            return { success: true, message: 'Pembayaran pembelian ditolak & transaksi dibatalkan.' };
        }
    } catch (e) {
        return { success: false, message: e.message };
    } finally {
        if (lock) { try { lock.releaseLock(); } catch (eRel) { } }
    }
}
