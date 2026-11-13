function setupSheetCicilan() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sC = ss.getSheetByName('Cicilan') || ss.insertSheet('Cicilan');
    if (sC.getLastRow() === 0 || sC.getRange(1, 1).getValue() !== 'ID_Cicilan') {
      sC.clearContents();
      sC.getRange(1, 1, 1, 14).setValues([['ID_Cicilan', 'ID_Anggota', 'Nama_Anggota', 'ID_Produk', 'Nama_Produk',
        'Total_Cicilan', 'Harga_Perbulan', 'Tenor_Bulan', 'Status', 'Catatan_Pengaju', 'Catatan_Admin',
        'Tgl_Pengajuan', 'Tgl_Diproses', 'Tgl_Mulai_Bayar']]);
    }
    var sA = ss.getSheetByName('Angsuran') || ss.insertSheet('Angsuran');
    if (sA.getLastRow() === 0 || sA.getRange(1, 1).getValue() !== 'ID_Angsuran') {
      sA.clearContents();
      sA.getRange(1, 1, 1, 11).setValues([['ID_Angsuran', 'ID_Cicilan', 'Bulan_Ke', 'Tgl_Jatuh_Tempo', 'Jumlah_Tagihan', 'Tgl_Bayar', 'Status_Bayar', 'Catatan', 'Tgl_Pengajuan_Bayar', 'Kode_Voucher_Dipakai', 'Diskon_Voucher']]);
    } else {
      var headAng = sA.getRange(1, 1, 1, sA.getLastColumn()).getValues()[0];
      if (headAng.indexOf('Tgl_Pengajuan_Bayar') === -1) {
        sA.getRange(1, sA.getLastColumn() + 1).setValue('Tgl_Pengajuan_Bayar');
        headAng = sA.getRange(1, 1, 1, sA.getLastColumn()).getValues()[0];
      }
      if (headAng.indexOf('Kode_Voucher_Dipakai') === -1) {
        sA.getRange(1, sA.getLastColumn() + 1).setValue('Kode_Voucher_Dipakai');
        headAng = sA.getRange(1, 1, 1, sA.getLastColumn()).getValues()[0];
      }
      if (headAng.indexOf('Diskon_Voucher') === -1) {
        sA.getRange(1, sA.getLastColumn() + 1).setValue('Diskon_Voucher');
      }
    }
    return { success: true, message: 'Sheet Cicilan & Angsuran berhasil dibuat.' };
  } catch (e) { return { success: false, message: e.message }; }
}
function nextIdCicilan_(sheet) {
  var raw = sheet.getDataRange().getValues();
  var iId = raw[0].indexOf('ID_Cicilan');
  var ids = raw.slice(1).map(function (r) { return String(r[iId] || ''); })
    .filter(function (id) { return /^CIC\d+$/.test(id); })
    .map(function (id) { return parseInt(id.replace('CIC', ''), 10); });
  var max = ids.length ? Math.max.apply(null, ids) : 0;
  return 'CIC' + String(max + 1).padStart(4, '0');
}
function generateJadwalAngsuran_(sA2, idCicilan, hargaPerBulan, tenor) {
  var now = new Date();
  var tahun = now.getFullYear();
  var bulan = now.getMonth();
  for (var i = 1; i <= tenor; i++) {
    var tglJT = new Date(tahun, bulan + i, 1);
    var tglStr = formatTanggal(tglJT);
    var idAng = idCicilan + '-' + String(i).padStart(2, '0');
    sA2.appendRow([idAng, idCicilan, i, tglStr, hargaPerBulan, '', 'Belum Lunas', '', '', '', 0]);
    sA2.getRange(sA2.getLastRow(), 5).setNumberFormat('#,##0');
  }
}
function ajukanCicilan(token, idProduk, catatan, tenorPilihan, perbulanPilihan) {
  try {
    var sess = cekAuth(token);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sPr = getSheet_('Produk');
    var produkList = sheetToObjects(sPr).filter(function (r) { return r['ID_Produk'] === idProduk && r['Status'] === 'Aktif'; });
    if (!produkList.length) throw new Error('Produk tidak ditemukan atau tidak aktif.');
    var produk = produkList[0];
    if (String(produk['Tersedia_Cicilan']).trim() !== 'Ya') throw new Error('Produk ini tidak tersedia untuk cicilan.');
    var harga = 0; var tenor = 0;
    if (Number(tenorPilihan) > 0 && Number(perbulanPilihan) > 0) {
      var opsiTersedia = getOpsiCicilan_(produk);
      var opsiValid = opsiTersedia.find(function (o) {
        return o.tenor === Number(tenorPilihan);
      });
      if (!opsiValid) throw new Error('Opsi tenor ' + tenorPilihan + ' bulan tidak tersedia untuk produk ini.');
      harga = opsiValid.perbulan;
      tenor = opsiValid.tenor;
    } else {
      var opsi = getOpsiCicilan_(produk);
      if (!opsi.length) throw new Error('Data cicilan produk tidak lengkap.');
      harga = opsi[0].perbulan;
      tenor = opsi[0].tenor;
    }
    if (harga <= 0 || tenor <= 0) throw new Error('Data cicilan produk tidak lengkap.');
    var sC = ss.getSheetByName('Cicilan');
    if (!sC) { setupSheetCicilan(); sC = ss.getSheetByName('Cicilan'); }
    var newId = nextIdCicilan_(sC);
    var tgl = formatTanggal();
    sC.appendRow([newId, sess.id, sess.nama, idProduk, String(produk['Nama']),
      harga * tenor, harga, tenor, 'Pending', String(catatan || ''), '', tgl, '', '']);
    [5, 6].forEach(function (c) { sC.getRange(sC.getLastRow(), c).setNumberFormat('#,##0'); });
    try {
      tambahNotifikasiInternal_(ss, sess.id, '📋 Pengajuan Cicilan Dikirim',
        'Pengajuan cicilan ' + newId + ' untuk produk "' + String(produk['Nama']) + '" (tenor ' + tenor + ' bln) sedang diproses.', 'INFO');
    } catch (ex) { }
    logAktivitas_(sess, 'AJUKAN', 'Cicilan', 'Ajukan cicilan: ' + newId + ' | ' + String(produk['Nama']) + ' | tenor ' + tenor + ' bln', 'Sukses');
    return { success: true, message: 'Pengajuan cicilan berhasil dikirim! ID: ' + newId, id: newId };
  } catch (e) { return { success: false, message: e.message }; }
}
function getCicilanSaya(token) {
  try {
    var sess = cekAuth(token);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sC = ss.getSheetByName('Cicilan');
    if (!sC) return { success: true, data: [] };
    var data = sheetToObjects(sC).filter(function (r) { return r['ID_Cicilan'] && r['ID_Anggota'] === sess.id; });
    data.reverse();
    return { success: true, data: data };
  } catch (e) { return { success: false, message: e.message }; }
}
function getAllCicilan(token) {
  try {
    // FIX #9: gunakan cekIzin('approve_cicilan') sesuai PERMISSION_MATRIX
    // agar Operator tidak bisa melihat semua data cicilan
    cekIzin(token, 'approve_cicilan');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sC = ss.getSheetByName('Cicilan');
    if (!sC) return { success: true, data: [] };
    var data = sheetToObjects(sC).filter(function (r) { return r['ID_Cicilan']; });
    data.reverse();
    return { success: true, data: data };
  } catch (e) { return { success: false, message: e.message }; }
}
function prosesApproval(token, idCicilan, disetujui, catatanAdmin) {
  try {
    var sesi = cekIzin(token, 'approve_cicilan');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sC = getSheet_('Cicilan');
    // FIX #10: tambahkan LockService agar dua admin tidak bisa approve cicilan
    // yang sama bersamaan — mencegah duplikat jadwal angsuran
    var lock = LockService.getScriptLock();
    try { lock.waitLock(10000); } catch (eLock) {
      return { success: false, message: 'Server sedang sibuk. Silakan coba lagi.' };
    }
    try {
    var raw = sC.getDataRange().getValues();
    var H = raw[0];
    var iId = H.indexOf('ID_Cicilan'), iSt = H.indexOf('Status'), iCA = H.indexOf('Catatan_Admin');
    var iTP = H.indexOf('Tgl_Diproses'), iTM = H.indexOf('Tgl_Mulai_Bayar');
    var iHP = H.indexOf('Harga_Perbulan'), iTn = H.indexOf('Tenor_Bulan');
    var iNm = H.indexOf('Nama_Anggota'), iIdA = H.indexOf('ID_Anggota'), iNmP = H.indexOf('Nama_Produk');
    var rowIdx = -1; var rowData = null;
    for (var i = 1; i < raw.length; i++) {
      if (String(raw[i][iId]).trim() === idCicilan) { rowIdx = i + 1; rowData = raw[i]; break; }
    }
    if (!rowData) throw new Error('Cicilan tidak ditemukan.');
    if (String(rowData[iSt]).trim() !== 'Pending') throw new Error('Hanya cicilan berstatus Pending yang bisa diproses.');
    var tgl = formatTanggal();
    var status = disetujui ? 'Berjalan' : 'Ditolak';
    sC.getRange(rowIdx, iSt + 1).setValue(status);
    sC.getRange(rowIdx, iCA + 1).setValue(String(catatanAdmin || ''));
    sC.getRange(rowIdx, iTP + 1).setValue(tgl);
    var jadwalAngsuran = [];
    if (disetujui) {
      sC.getRange(rowIdx, iTM + 1).setValue(tgl);
      var sA2 = ss.getSheetByName('Angsuran');
      if (!sA2) { setupSheetCicilan(); sA2 = ss.getSheetByName('Angsuran'); }
      generateJadwalAngsuran_(sA2, idCicilan, Number(rowData[iHP]) || 0, Number(rowData[iTn]) || 0);
      var angsuranRows = sheetToObjects(sA2).filter(function (r) { return r['ID_Cicilan'] === idCicilan; });
      jadwalAngsuran = angsuranRows.map(function (a) {
        return 'Angsuran ke-' + a['Bulan_Ke'] + ': ' + a['Tgl_Jatuh_Tempo'] + ' — Rp ' + Number(a['Jumlah_Tagihan']).toLocaleString('id-ID');
      }).join('\n');
    }
    var idAnggota = String(rowData[iIdA] || '');
    var emailMbr = getEmailAnggota_(idAnggota);
    var namaMbr = String(rowData[iNm] || '');
    var namaPrd = String(rowData[iNmP] || '');
    if (emailMbr) {
      try {
        if (disetujui) kirimEmailCicilanDisetujui_(emailMbr, namaMbr, idCicilan, namaPrd, Number(rowData[iHP]), Number(rowData[iTn]), jadwalAngsuran);
        else kirimEmailCicilanDitolak_(emailMbr, namaMbr, idCicilan, namaPrd, String(catatanAdmin || ''));
      } catch (ex) { Logger.log('Email cicilan error: ' + ex.message); }
    }
    try {
      var msgNotif = disetujui
        ? '✅ Cicilan ' + idCicilan + ' Anda untuk produk "' + namaPrd + '" telah DISETUJUI. Jadwal angsuran sudah tersedia.'
        : '❌ Cicilan ' + idCicilan + ' Anda untuk produk "' + namaPrd + '" DITOLAK. Alasan: ' + String(catatanAdmin || '-');
      tambahNotifikasiInternal_(ss, idAnggota, disetujui ? 'Cicilan Disetujui ✅' : 'Cicilan Ditolak ❌', msgNotif, disetujui ? 'SUKSES' : 'PERINGATAN');
    } catch (ex) { }
    logAktivitas_(sesi, disetujui ? 'APPROVE' : 'TOLAK', 'Cicilan',
      (disetujui ? 'Setujui' : 'Tolak') + ' cicilan: ' + idCicilan + ' | ' + namaPrd, 'Sukses');
    return { success: true, message: 'Cicilan berhasil ' + (disetujui ? 'disetujui! Jadwal angsuran telah dibuat.' : 'ditolak.') };
    } finally {
      lock.releaseLock();
    }
  } catch (e) { return { success: false, message: e.message }; }
}
function getAngsuran(token, idCicilan) {
  try {
    var sess = cekAuth(token);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sC = ss.getSheetByName('Cicilan');
    var sA2 = ss.getSheetByName('Angsuran');
    if (!sC || !sA2) throw new Error('Sheet cicilan belum ada.');
    var cicilanList = sheetToObjects(sC).filter(function (r) { return r['ID_Cicilan'] === idCicilan; });
    if (!cicilanList.length) throw new Error('Cicilan tidak ditemukan.');
    var cicilan = cicilanList[0];
    if (!isAdminRole_(sess.role) && cicilan['ID_Anggota'] !== sess.id) throw new Error('Akses ditolak.');
    var angsuran = sheetToObjects(sA2)
      .filter(function (r) { return r['ID_Cicilan'] === idCicilan; })
      .sort(function (a, b) { return Number(a['Bulan_Ke']) - Number(b['Bulan_Ke']); });
    var serverDateError = false;
    try {
      var now = new Date();
      var opsi = { timeZone: ZONA_WIB, year: 'numeric', month: '2-digit', day: '2-digit' };
      new Intl.DateTimeFormat('en-CA', opsi).format(now);
    } catch (dateErr) {
      serverDateError = true;
    }
    if (serverDateError) {
      return { success: true, data: { cicilan: cicilan, angsuran: angsuran, _serverDateError: true } };
    }
    for (var i = 0; i < angsuran.length; i++) {
      var ang = angsuran[i];
      var statusBayar = String(ang['Status_Bayar'] || '').trim();
      var tglJT = String(ang['Tgl_Jatuh_Tempo'] || '').trim();
      ang._statusH7 = hitungStatusH7_(tglJT);
      if (statusBayar === 'Belum Lunas' && !ang._statusH7.dalamH7 && !ang._statusH7.lewatJT) {
        var bulanKe = Number(ang['Bulan_Ke']);
        var precedingOk = true;
        for (var j = 0; j < i; j++) {
          var prevStatus = String(angsuran[j]['Status_Bayar'] || '').trim();
          if (prevStatus !== 'Lunas' && prevStatus !== 'Menunggu Verifikasi') {
            precedingOk = false;
            break;
          }
        }
        if (!precedingOk) {
          ang._bisaBayarAwal = false;
          ang._alasanTidakBisaBayar = 'PRECEDING_UNPAID';
        } else {
          var countPending = 0;
          for (var k = 0; k < angsuran.length; k++) {
            if (String(angsuran[k]['Status_Bayar'] || '').trim() === 'Menunggu Verifikasi') {
              countPending++;
            } else {
              countPending = 0;
            }
            if (countPending >= 3) {
              break;
            }
          }
          if (countPending >= 3) {
            ang._bisaBayarAwal = false;
            ang._alasanTidakBisaBayar = 'MAX_PENDING';
          } else {
            ang._bisaBayarAwal = true;
            ang._alasanTidakBisaBayar = null;
          }
        }
      } else if (statusBayar === 'Belum Lunas' && (ang._statusH7.dalamH7 || ang._statusH7.lewatJT)) {
        ang._bisaBayarAwal = false;
        ang._alasanTidakBisaBayar = null;
      } else {
        ang._bisaBayarAwal = false;
        ang._alasanTidakBisaBayar = 'NOT_ELIGIBLE';
      }
    }
    return { success: true, data: { cicilan: cicilan, angsuran: angsuran } };
  } catch (e) { return { success: false, message: e.message }; }
}
function bayarAngsuran(token, idAngsuran, kodeVoucher) {
  kodeVoucher = kodeVoucher || null;
  try {
    var sesi = cekAuth(token, ['Admin']);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sA2 = getSheet_('Angsuran');
    var raw = sA2.getDataRange().getValues();
    var H = raw[0];
    var iId = H.indexOf('ID_Angsuran'),
      iSt = H.indexOf('Status_Bayar'),
      iTgl = H.indexOf('Tgl_Bayar'),
      iCic = H.indexOf('ID_Cicilan'),
      iJT = H.indexOf('Jumlah_Tagihan');
    var rowIdx = -1; var idCicilan = '';
    var jumlahTagihanLama = 0;
    var statusBayarLama = '';
    var tglBayarLama = '';
    for (var i = 1; i < raw.length; i++) {
      if (String(raw[i][iId]).trim() === idAngsuran) {
        if (String(raw[i][iSt]).trim() === 'Lunas') throw new Error('Angsuran ini sudah dilunasi.');
        rowIdx = i + 1;
        idCicilan = String(raw[i][iCic]).trim();
        jumlahTagihanLama = Number(raw[i][iJT]) || 0;
        statusBayarLama = String(raw[i][iSt] || '');
        tglBayarLama = raw[i][iTgl];
        break;
      }
    }
    if (rowIdx === -1) throw new Error('Angsuran tidak ditemukan.');
    var tgl = formatTanggal();
    var diskonAngsuran = 0;
    var voucherDipakai = null;
    var subtotalBerlakuAng = 0;
    var subtotalBerlakuAngTercatat = false;
    if (kodeVoucher) {
      var sCikup = ss.getSheetByName('Cicilan');
      var idAnggotaCic = '';
      if (sCikup) {
        var cicLookup = sheetToObjects(sCikup).find(function (r) { return r['ID_Cicilan'] === idCicilan; });
        if (cicLookup) idAnggotaCic = String(cicLookup['ID_Anggota'] || '');
      }
      if (!idAnggotaCic) throw new Error('Data cicilan tidak ditemukan untuk validasi voucher.');
      var hasilLock = withLock_(function () {
        var cekFormat = cekFormatKodeVoucher_(kodeVoucher);
        if (!cekFormat.valid) {
          try {
            var detailFmt = JSON.stringify({
              kode_error: cekFormat.kode_error,
              ID_Anggota: idAnggotaCic,
              Jumlah_Voucher_Dikirim: Array.isArray(kodeVoucher) ? kodeVoucher.length : 0,
              Kanal: 'bayarAngsuran'
            });
            logAktivitas_(sesi, 'VALIDASI_GAGAL', 'Voucher', detailFmt, 'Gagal');
          } catch (eLogFmt) {
            Logger.log('logAktivitas_ VALIDASI_GAGAL (format) gagal: ' + eLogFmt.message);
          }
          return {
            gagal: true,
            respons: {
              success: false,
              message: cekFormat.message,
              kode_error: cekFormat.kode_error
            }
          };
        }
        var sVc = getSheet_('Voucher');
        var rawVc = sVc.getDataRange().getValues();
        var headerVc = rawVc[0] || [];
        var idxKdVc = headerVc.indexOf('Kode_Voucher');
        var idxMb = headerVc.indexOf('Min_Belanja');
        var idxKb = headerVc.indexOf('Kategori_Berlaku');
        var kdUpper = String(kodeVoucher).trim().toUpperCase();
        var rowVcData = null;
        if (idxKdVc !== -1) {
          for (var rVc = 1; rVc < rawVc.length; rVc++) {
            if (String(rawVc[rVc][idxKdVc]).trim().toUpperCase() === kdUpper) {
              rowVcData = rawVc[rVc];
              break;
            }
          }
        }
        var rawMinBelanja = (rowVcData && idxMb !== -1) ? rowVcData[idxMb] : 0;
        var rawKategoriBerlaku = (rowVcData && idxKb !== -1) ? rowVcData[idxKb] : 'SEMUA';
        var minBelanja = parseMinBelanja_(rawMinBelanja, kdUpper);
        var kategoriBerlaku = parseKategoriBerlaku_(rawKategoriBerlaku, kdUpper);
        if (minBelanja > 0 || kategoriBerlaku !== 'SEMUA') {
          var sheetsCalc = {
            angsuran: sA2,
            cicilan: ss.getSheetByName('Cicilan'),
            produk: ss.getSheetByName('Produk')
          };
          var hitung = hitungSubtotalBerlakuAngsuran_(idAngsuran, kategoriBerlaku, sheetsCalc);
          subtotalBerlakuAng = hitung.subtotalBerlaku;
          subtotalBerlakuAngTercatat = true;
          if (hitung.idKategori === null && kategoriBerlaku !== 'SEMUA') {
            try {
              var detailEdge = JSON.stringify({
                Kode_Voucher: kdUpper,
                ID_Anggota: idAnggotaCic,
                ID_Angsuran: idAngsuran,
                kode_error: 'KATEGORI_TIDAK_BERLAKU',
                Min_Belanja: minBelanja,
                Subtotal_Berlaku: 0,
                Jumlah_Tagihan: jumlahTagihanLama
              });
              logAktivitas_(sesi, 'VALIDASI_GAGAL', 'Voucher', detailEdge, 'Gagal');
            } catch (eLogEdge) {
              Logger.log('logAktivitas_ VALIDASI_GAGAL (Req 3.5) gagal: ' + eLogEdge.message);
            }
            return {
              gagal: true,
              respons: {
                success: false,
                message: 'Kategori produk cicilan tidak dapat ditentukan.',
                kode_error: 'KATEGORI_TIDAK_BERLAKU'
              }
            };
          }
          var sheetKategori = ss.getSheetByName('Kategori');
          var namaKategori = resolveNamaKategori_(kategoriBerlaku, sheetKategori);
          var hasilSk = validasiSkVoucher_({
            voucher: { Nilai_Diskon: 0 },
            subtotalBerlaku: subtotalBerlakuAng,
            kategoriBerlaku: kategoriBerlaku,
            minBelanja: minBelanja,
            namaKategori: namaKategori,
            modePreview: false
          });
          if (!hasilSk.sukses) {
            try {
              var detailSk = JSON.stringify({
                Kode_Voucher: kdUpper,
                ID_Anggota: idAnggotaCic,
                ID_Angsuran: idAngsuran,
                kode_error: hasilSk.kode_error,
                Min_Belanja: minBelanja,
                Subtotal_Berlaku: subtotalBerlakuAng,
                Jumlah_Tagihan: jumlahTagihanLama
              });
              logAktivitas_(sesi, 'VALIDASI_GAGAL', 'Voucher', detailSk, 'Gagal');
            } catch (eLogSk) {
              Logger.log('logAktivitas_ VALIDASI_GAGAL (S&K) gagal: ' + eLogSk.message);
            }
            return {
              gagal: true,
              respons: {
                success: false,
                message: hasilSk.message,
                kode_error: hasilSk.kode_error
              }
            };
          }
        }
        var voucherInfo = pakaiVoucherAngsuran_(ss, kodeVoucher, idAnggotaCic);
        diskonAngsuran = Math.min(Number(voucherInfo.nilai) || 0, jumlahTagihanLama);
        var tagihanBaru = jumlahTagihanLama - diskonAngsuran;
        sA2.getRange(rowIdx, iJT + 1).setValue(tagihanBaru);
        sA2.getRange(rowIdx, iSt + 1).setValue('Lunas');
        sA2.getRange(rowIdx, iTgl + 1).setValue(tgl);
        try {
          markVoucherAngsuranTerpakai_(ss, voucherInfo.kode, idAngsuran, idAnggotaCic);
        } catch (eMark) {
          try { sA2.getRange(rowIdx, iJT + 1).setValue(jumlahTagihanLama); } catch (_) { }
          try { sA2.getRange(rowIdx, iSt + 1).setValue(statusBayarLama); } catch (_) { }
          try { sA2.getRange(rowIdx, iTgl + 1).setValue(tglBayarLama); } catch (_) { }
          throw new Error('Gagal menandai voucher terpakai: ' +
            (eMark && eMark.message ? eMark.message : eMark));
        }
        voucherDipakai = { kode: voucherInfo.kode, diskon: diskonAngsuran };
        return { gagal: false };
      });
      if (hasilLock && hasilLock.gagal) {
        return hasilLock.respons;
      }
    } else {
      // FIX #3: tambahkan LockService pada path non-voucher agar konsisten
      // dengan path voucher — mencegah double-bayar jika dua admin klik bersamaan
      var lock2 = LockService.getScriptLock();
      try { lock2.waitLock(10000); } catch (eLock2) {
        return { success: false, message: 'Server sedang sibuk. Silakan coba lagi.' };
      }
      try {
        // Re-read status setelah mendapatkan lock untuk memastikan belum Lunas
        var rawCheck = sA2.getRange(rowIdx, iSt + 1).getValue();
        if (String(rawCheck).trim() === 'Lunas') throw new Error('Angsuran ini sudah dilunasi.');
        sA2.getRange(rowIdx, iSt + 1).setValue('Lunas');
        sA2.getRange(rowIdx, iTgl + 1).setValue(tgl);
      } finally {
        lock2.releaseLock();
      }
    }
    var semuaAngsuran = sheetToObjects(sA2).filter(function (r) { return r['ID_Cicilan'] === idCicilan; });
    var semuaLunas = semuaAngsuran.length > 0 && semuaAngsuran.every(function (r) { return r['Status_Bayar'] === 'Lunas'; });
    if (semuaLunas) {
      var sC = ss.getSheetByName('Cicilan');
      if (sC) {
        var rawC = sC.getDataRange().getValues();
        var HC = rawC[0];
        var iIdC = HC.indexOf('ID_Cicilan'), iStC = HC.indexOf('Status');
        for (var j = 1; j < rawC.length; j++) {
          if (String(rawC[j][iIdC]).trim() === idCicilan) { sC.getRange(j + 1, iStC + 1).setValue('Lunas'); break; }
        }
        try {
          var cicData = sheetToObjects(sC).find(function (r) { return r['ID_Cicilan'] === idCicilan; });
          if (cicData) {
            tambahNotifikasiInternal_(ss, cicData['ID_Anggota'], '🎉 Cicilan Lunas!',
              'Selamat! Semua angsuran untuk cicilan ' + idCicilan + ' (' + cicData['Nama_Produk'] + ') telah LUNAS.', 'SUKSES');
          }
        } catch (ex) { }
      }
    }
    logAktivitas_(sesi, 'BAYAR', 'Angsuran',
      'Bayar angsuran: ' + idAngsuran + ' dari cicilan: ' + idCicilan +
      (voucherDipakai
        ? ' | voucher: ' + voucherDipakai.kode + ' diskon Rp ' +
        (diskonAngsuran.toLocaleString ? diskonAngsuran.toLocaleString('id-ID') : diskonAngsuran) +
        ' | Subtotal_Berlaku: Rp ' +
        (subtotalBerlakuAngTercatat ? subtotalBerlakuAng : jumlahTagihanLama).toLocaleString('id-ID')
        : ''),
      'Sukses');
    if (voucherDipakai) {
      try {
        var sCikupN = ss.getSheetByName('Cicilan');
        var idAnggotaNotif = '';
        if (sCikupN) {
          var cicNotif = sheetToObjects(sCikupN).find(function (r) { return r['ID_Cicilan'] === idCicilan; });
          if (cicNotif) idAnggotaNotif = String(cicNotif['ID_Anggota'] || '');
        }
        if (idAnggotaNotif) {
          tambahNotifikasiInternal_(ss, idAnggotaNotif, '🎟️ Voucher Angsuran Digunakan',
            'Voucher ' + voucherDipakai.kode + ' memberikan diskon Rp ' +
            diskonAngsuran.toLocaleString('id-ID') +
            ' pada angsuran ' + idAngsuran + '.', 'INFO');
        }
      } catch (exNotV) { Logger.log('Notif voucher angsuran error: ' + exNotV.message); }
    }
    try {
      var poinDasarRaw = parseInt(getKonfigurasi_('poin_bayar_angsuran'), 10);
      var poinDasar = (isFinite(poinDasarRaw) && poinDasarRaw >= 1) ? poinDasarRaw : 5;
      var sC3 = ss.getSheetByName('Cicilan');
      if (sC3) {
        var cic3 = sheetToObjects(sC3).find(function (r) { return r['ID_Cicilan'] === idCicilan; });
        if (cic3) {
          var angRow3 = sheetToObjects(sA2).find(function (r) { return r['ID_Angsuran'] === idAngsuran; });
          var tglJT = String(angRow3 ? angRow3['Tgl_Jatuh_Tempo'] || '' : '');
          var tglBayar = tgl;
          var tepatWaktu = !tglJT || tglBayar <= tglJT;
          if (tepatWaktu) {
            var idAnggotaCic = cic3['ID_Anggota'];
            var namaAnggota = cic3['Nama_Anggota'];
            var pengganda = 1.0;
            var levelNum = 0;
            var namaLevel = 'Basic';
            try {
              var sPoinSnap = ss.getSheetByName('Poin_Anggota');
              var rowsPoin = (sPoinSnap && sPoinSnap.getLastRow() > 1)
                ? sheetToObjects(sPoinSnap).filter(function (r) { return r['ID_Poin']; })
                : [];
              var saldoSebelum = hitungSaldoPoin_(rowsPoin, idAnggotaCic);
              var detail = hitungLevelLoyalitas_(saldoSebelum);
              pengganda = detail.pengganda;
              levelNum = detail.level;
              namaLevel = detail.namaLevel;
            } catch (eLv) {
              Logger.log('bayarAngsuran level-loyalitas snapshot gagal (idAngsuran=' +
                idAngsuran + ', idAnggota=' + idAnggotaCic + '): ' + eLv.message);
            }
            var poinAkhir = bulatkanPoin_(poinDasar * pengganda);
            if (poinAkhir > 0) {
              tambahPoin_(ss, idAnggotaCic, namaAnggota, poinAkhir,
                'Bayar Angsuran ' + idAngsuran +
                ' (Lv ' + levelNum + ' x' + pengganda.toFixed(1) + ')',
                'Sistem', 'Masuk');
              tambahNotifikasiInternal_(ss, idAnggotaCic,
                '⭐ +' + poinAkhir + ' Poin!',
                'Anda mendapat ' + poinAkhir + ' poin dari pembayaran angsuran ' +
                idAngsuran + ' (Lv ' + namaLevel + ' x' + pengganda.toFixed(1) + ').',
                'SUKSES');
            }
          }
        }
      }
    } catch (exPoinAng) {
      Logger.log('Poin angsuran (level loyalitas) error pada idAngsuran=' +
        idAngsuran + ': ' + exPoinAng.message);
    }
    var resp = {
      success: true,
      message: 'Angsuran berhasil ditandai Lunas' + (semuaLunas ? ' — Cicilan selesai!' : '.'),
      semua_lunas: semuaLunas
    };
    if (voucherDipakai) {
      resp.data = { voucher: { kode: voucherDipakai.kode, diskon: diskonAngsuran } };
    }
    return resp;
  } catch (e) { return { success: false, message: e.message }; }
}
function batalkanCicilan(token, idCicilan, alasan) {
  try {
    var sess = cekAuth(token);
    var sC = getSheet_('Cicilan');
    var raw = sC.getDataRange().getValues();
    var H = raw[0];
    var iId = H.indexOf('ID_Cicilan'), iSt = H.indexOf('Status');
    var iCA = H.indexOf('Catatan_Admin'), iAng = H.indexOf('ID_Anggota');
    var rowIdx = -1; var rowData = null;
    for (var i = 1; i < raw.length; i++) {
      if (String(raw[i][iId]).trim() === idCicilan) { rowIdx = i + 1; rowData = raw[i]; break; }
    }
    if (rowIdx === -1) throw new Error('Cicilan tidak ditemukan.');
    var stNow = String(rowData[iSt]).trim();
    if (sess.role !== 'Admin') {
      if (String(rowData[iAng]).trim() !== sess.id) throw new Error('Akses ditolak.');
      if (stNow !== 'Pending') throw new Error('Hanya cicilan Pending yang bisa dibatalkan.');
    }
    if (stNow === 'Lunas') throw new Error('Cicilan yang sudah Lunas tidak bisa dibatalkan.');
    sC.getRange(rowIdx, iSt + 1).setValue('Dibatalkan');
    sC.getRange(rowIdx, iCA + 1).setValue('Dibatalkan: ' + String(alasan || ''));
    logAktivitas_(sess, 'BATAL_CICILAN', 'Cicilan', 'Batalkan cicilan: ' + idCicilan + ' | Alasan: ' + String(alasan || ''), 'Sukses');
    return { success: true, message: 'Cicilan berhasil dibatalkan.' };
  } catch (e) { return { success: false, message: e.message }; }
}
function generatePerjanjianCicilan(tok, idCicilan) {
  try {
    var sesi = cekAuth(tok, ['Admin']);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sCic = ss.getSheetByName('Cicilan');
    var sAng = ss.getSheetByName('Angsuran');
    if (!sCic) throw new Error('Sheet Cicilan tidak ditemukan.');
    var rawCic = sCic.getDataRange().getValues();
    var HC = rawCic[0];
    var iId = HC.indexOf('ID_Cicilan');
    var iURL = HC.indexOf('URL_Dokumen');
    if (iURL === -1) throw new Error('Kolom URL_Dokumen belum ada. Jalankan setupFase2() terlebih dahulu.');
    var rowIdx = -1;
    rawCic.slice(1).forEach(function (r, i) {
      if (String(r[iId]).trim() === idCicilan) rowIdx = i + 2;
    });
    if (rowIdx === -1) throw new Error('Cicilan tidak ditemukan.');
    var cicObj = {};
    HC.forEach(function (h, i) { cicObj[h] = safeVal(rawCic[rowIdx - 1][i]); });
    var jadwalData = [];
    var totalTagihan = 0;
    var totalTerbayar = 0;
    if (sAng && sAng.getLastRow() > 1) {
      sheetToObjects(sAng)
        .filter(function (r) { return r['ID_Cicilan'] === idCicilan; })
        .sort(function (a, b) { return (Number(a['Bulan_Ke']) || 0) - (Number(b['Bulan_Ke']) || 0); })
        .forEach(function (a) {
          var tagihan = Number(a['Jumlah_Tagihan']) || 0;
          totalTagihan += tagihan;
          if (a['Status_Bayar'] === 'Lunas') totalTerbayar += tagihan;
          jadwalData.push({
            bulan: a['Bulan_Ke'],
            jatuhTempo: a['Tgl_Jatuh_Tempo'] || '—',
            tagihan: tagihan,
            status: a['Status_Bayar'] || 'Belum Bayar',
            tglBayar: a['Tgl_Bayar'] || ''
          });
        });
    }
    var deskripsiProduk = '';
    try {
      var sProd = ss.getSheetByName('Produk');
      if (sProd && cicObj['ID_Produk']) {
        var produkData = sheetToObjects(sProd).find(function (r) { return r['ID_Produk'] === cicObj['ID_Produk']; });
        if (produkData) deskripsiProduk = String(produkData['Deskripsi'] || '');
      }
    } catch (eProd) { Logger.log('Gagal ambil deskripsi produk: ' + eProd.message); }
    var namaDoc = 'Perjanjian_' + idCicilan + '_' + String(cicObj['Nama_Anggota'] || '').replace(/\s+/g, '_');
    var doc = DocumentApp.create(namaDoc);
    var body = doc.getBody();
    var tglCetak = formatTanggal(new Date(), true, false);
    var stylePrimary = '#047857';
    var styleGray = '#374151';
    var headerPara = body.appendParagraph('KOPERASI MADRASAH NURUL FALAH');
    headerPara.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    headerPara.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    headerPara.setForegroundColor(stylePrimary);
    headerPara.setAttributes({
      FONT_SIZE: 18,
      BOLD: true
    });
    var subHeader = body.appendParagraph('Musi Rawas, Sumatera Selatan');
    subHeader.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    subHeader.setForegroundColor('#6B7280');
    subHeader.setAttributes({ FONT_SIZE: 10 });
    body.appendParagraph('');
    body.appendHorizontalRule();
    body.appendParagraph('');
    var titlePara = body.appendParagraph('PERJANJIAN PEMBIAYAAN CICILAN TANPA BUNGA');
    titlePara.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    titlePara.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    titlePara.setForegroundColor(styleGray);
    titlePara.setAttributes({ FONT_SIZE: 14, BOLD: true });
    var nomorDoc = body.appendParagraph('No. Dokumen: ' + idCicilan + ' | Tanggal Cetak: ' + tglCetak);
    nomorDoc.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    nomorDoc.setForegroundColor('#6B7280');
    nomorDoc.setAttributes({ FONT_SIZE: 9, ITALIC: true });
    body.appendParagraph('');
    var pihakTitle = body.appendParagraph('PARA PIHAK');
    pihakTitle.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    pihakTitle.setForegroundColor(stylePrimary);
    pihakTitle.setAttributes({ FONT_SIZE: 12, BOLD: true });
    body.appendParagraph('Pihak Pertama (Kreditur):').setBold(true);
    body.appendParagraph('Koperasi Madrasah Nurul Falah, yang berkedudukan di Musi Rawas, Sumatera Selatan.');
    body.appendParagraph('');
    body.appendParagraph('Pihak Kedua (Debitur):').setBold(true);
    var pihakDuaCells = [
      ['Nama', cicObj['Nama_Anggota'] || '—'],
      ['ID Anggota', cicObj['ID_Anggota'] || '—']
    ];
    var pihakDuaTable = body.appendTable(pihakDuaCells);
    pihakDuaTable.setBorderWidth(0);
    for (var pd = 0; pd < pihakDuaTable.getNumRows(); pd++) {
      pihakDuaTable.getRow(pd).getCell(0).editAsText().setBold(true).setFontSize(10);
      pihakDuaTable.getRow(pd).getCell(0).setWidth(120);
      pihakDuaTable.getRow(pd).getCell(1).editAsText().setFontSize(10);
    }
    body.appendParagraph('');
    var dataTitle = body.appendParagraph('DATA PEMBIAYAAN');
    dataTitle.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    dataTitle.setForegroundColor(stylePrimary);
    dataTitle.setAttributes({ FONT_SIZE: 12, BOLD: true });
    var dataCells = [
      ['Komponen', 'Detail'],
      ['ID Cicilan', cicObj['ID_Cicilan'] || '—'],
      ['Nama Produk', cicObj['Nama_Produk'] || '—'],
      ['Deskripsi Produk', deskripsiProduk || '—'],
      ['Total Pembiayaan', 'Rp ' + (Number(cicObj['Total_Cicilan']) || 0).toLocaleString('id-ID')],
      ['Cicilan Per Bulan', 'Rp ' + (Number(cicObj['Harga_Perbulan']) || 0).toLocaleString('id-ID')],
      ['Tenor', (cicObj['Tenor_Bulan'] || '—') + ' bulan'],
      ['Margin/Bunga', '0% (Tanpa Bunga)'],
      ['Tanggal Pengajuan', cicObj['Tgl_Pengajuan'] || '—'],
      ['Tanggal Disetujui', cicObj['Tgl_Diproses'] || tglCetak],
      ['Status', cicObj['Status_Cicilan'] || 'Aktif']
    ];
    var dataTable = body.appendTable(dataCells);
    dataTable.setBorderColor('#E5E7EB');
    dataTable.setBorderWidth(1);
    var headerRow = dataTable.getRow(0);
    for (var c = 0; c < headerRow.getNumCells(); c++) {
      headerRow.getCell(c).setBackgroundColor('#047857');
      headerRow.getCell(c).editAsText().setForegroundColor('#FFFFFF').setBold(true).setFontSize(9);
    }
    for (var r = 1; r < dataTable.getNumRows(); r++) {
      var row = dataTable.getRow(r);
      row.getCell(0).editAsText().setBold(true).setFontSize(9);
      row.getCell(1).editAsText().setFontSize(9);
      if (r % 2 === 0) {
        row.getCell(0).setBackgroundColor('#F9FAFB');
        row.getCell(1).setBackgroundColor('#F9FAFB');
      }
    }
    body.appendParagraph('');
    var jadwalTitle = body.appendParagraph('JADWAL ANGSURAN');
    jadwalTitle.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    jadwalTitle.setForegroundColor(stylePrimary);
    jadwalTitle.setAttributes({ FONT_SIZE: 12, BOLD: true });
    if (jadwalData.length) {
      var jadwalCells = [['No.', 'Jatuh Tempo', 'Tagihan', 'Status', 'Tgl Bayar']];
      jadwalData.forEach(function (j) {
        jadwalCells.push([
          String(j.bulan),
          j.jatuhTempo,
          'Rp ' + j.tagihan.toLocaleString('id-ID'),
          j.status,
          j.tglBayar || '—'
        ]);
      });
      var jadwalTable = body.appendTable(jadwalCells);
      jadwalTable.setBorderColor('#E5E7EB');
      jadwalTable.setBorderWidth(1);
      var jHeader = jadwalTable.getRow(0);
      for (var jc = 0; jc < jHeader.getNumCells(); jc++) {
        jHeader.getCell(jc).setBackgroundColor('#047857');
        jHeader.getCell(jc).editAsText().setForegroundColor('#FFFFFF').setBold(true).setFontSize(8);
      }
      for (var jr = 1; jr < jadwalTable.getNumRows(); jr++) {
        var jRow = jadwalTable.getRow(jr);
        for (var jcc = 0; jcc < jRow.getNumCells(); jcc++) {
          jRow.getCell(jcc).editAsText().setFontSize(8);
        }
        var statusCell = jRow.getCell(3);
        var statusText = statusCell.getText();
        if (statusText === 'Lunas') {
          statusCell.editAsText().setForegroundColor('#059669');
          statusCell.setBackgroundColor('#ECFDF5');
        } else {
          statusCell.editAsText().setForegroundColor('#D97706');
          statusCell.setBackgroundColor('#FFFBEB');
        }
        if (jr % 2 === 0) {
          jRow.getCell(0).setBackgroundColor('#F9FAFB');
          jRow.getCell(1).setBackgroundColor('#F9FAFB');
          jRow.getCell(2).setBackgroundColor('#F9FAFB');
          jRow.getCell(4).setBackgroundColor('#F9FAFB');
        }
      }
      body.appendParagraph('');
      var ringkasanPara = body.appendParagraph(
        'Total Tagihan: Rp ' + totalTagihan.toLocaleString('id-ID') +
        ' | Terbayar: Rp ' + totalTerbayar.toLocaleString('id-ID') +
        ' | Sisa: Rp ' + (totalTagihan - totalTerbayar).toLocaleString('id-ID')
      );
      ringkasanPara.setForegroundColor('#374151');
      ringkasanPara.setAttributes({ FONT_SIZE: 9, BOLD: true });
    } else {
      body.appendParagraph('Jadwal angsuran belum tersedia.').setForegroundColor('#9CA3AF');
    }
    body.appendParagraph('');
    var ketentuanTitle = body.appendParagraph('KETENTUAN & SYARAT');
    ketentuanTitle.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    ketentuanTitle.setForegroundColor(stylePrimary);
    ketentuanTitle.setAttributes({ FONT_SIZE: 12, BOLD: true });
    var ketentuan = [
      'Pembiayaan ini tidak dikenakan bunga (0%) selama cicilan dibayar tepat waktu sesuai jadwal yang telah disepakati.',
      'Keterlambatan pembayaran dapat mengakibatkan peninjauan ulang kelayakan layanan cicilan berikutnya.',
      'Perjanjian ini berlaku sejak tanggal disetujui oleh admin koperasi dan mengikat kedua belah pihak.',
      'Pihak Kedua wajib membayar cicilan sesuai jadwal yang telah ditentukan tanpa perlu pemberitahuan terlebih dahulu.',
      'Apabila Pihak Kedua mengalami kesulitan pembayaran, wajib menghubungi Admin Koperasi minimal 7 hari sebelum jatuh tempo.',
      'Segala perubahan terhadap perjanjian ini harus disetujui oleh kedua belah pihak secara tertulis.',
      'Jika ada pertanyaan atau perselisihan, diselesaikan secara musyawarah mufakat.'
    ];
    ketentuan.forEach(function (k, idx) {
      var listItem = body.appendListItem(k);
      listItem.setGlyphType(DocumentApp.GlyphType.NUMBER);
      listItem.setForegroundColor(styleGray);
      listItem.setAttributes({ FONT_SIZE: 9 });
      listItem.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);
      listItem.setIndentStart(18);
      listItem.setIndentFirstLine(0);
    });
    body.appendParagraph('');
    var ttdTitle = body.appendParagraph('TANDA TANGAN');
    ttdTitle.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    ttdTitle.setForegroundColor(stylePrimary);
    ttdTitle.setAttributes({ FONT_SIZE: 12, BOLD: true });
    body.appendParagraph('Dengan menandatangani dokumen ini, kedua belah pihak menyatakan telah membaca, memahami, dan menyetujui seluruh isi perjanjian.')
      .setForegroundColor('#6B7280').setAttributes({ FONT_SIZE: 9, ITALIC: true });
    body.appendParagraph('');
    var ttdCells = [
      ['Pihak Pertama\n(Admin Koperasi)', 'Pihak Kedua\n(' + (cicObj['Nama_Anggota'] || '—') + ')'],
      ['\n\n\n\n', '\n\n\n\n'],
      ['( _________________________ )\nAdmin Koperasi Madrasah Nurul Falah', '( _________________________ )\n' + (cicObj['Nama_Anggota'] || '—')]
    ];
    var ttdTable = body.appendTable(ttdCells);
    ttdTable.setBorderWidth(0);
    for (var tr = 0; tr < ttdTable.getNumRows(); tr++) {
      for (var tc = 0; tc < ttdTable.getRow(tr).getNumCells(); tc++) {
        ttdTable.getRow(tr).getCell(tc).editAsText().setFontSize(9);
        var cellPara = ttdTable.getRow(tr).getCell(tc).getChild(0);
        if (cellPara && cellPara.setAlignment) cellPara.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      }
    }
    body.appendParagraph('');
    body.appendParagraph('Musi Rawas, ' + tglCetak).setAlignment(DocumentApp.HorizontalAlignment.CENTER)
      .setForegroundColor('#6B7280').setAttributes({ FONT_SIZE: 9 });
    body.appendParagraph('');
    body.appendHorizontalRule();
    var footerPara = body.appendParagraph('Dokumen ini digenerate secara otomatis oleh Sistem Koperasi Madrasah Nurul Falah. Berlaku tanpa tanda tangan basah apabila diakses melalui link resmi.');
    footerPara.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    footerPara.setForegroundColor('#9CA3AF');
    footerPara.setAttributes({ FONT_SIZE: 8, ITALIC: true });
    doc.saveAndClose();
    var docUrl = 'https://docs.google.com/document/d/' + doc.getId() + '/edit';
    try {
      var docFile = DriveApp.getFileById(doc.getId());
      docFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {
      Logger.log('Gagal set sharing dokumen perjanjian: ' + shareErr.message);
    }
    try {
      var sPg = ss.getSheetByName('Pengaturan');
      var perjanjianFolderId = '';
      if (sPg) {
        sheetToObjects(sPg).forEach(function (r) {
          if (r['Key'] === 'perjanjian_folder_id' && r['Value']) perjanjianFolderId = String(r['Value']).trim();
        });
      }
      if (perjanjianFolderId) {
        var docFileMove = DriveApp.getFileById(doc.getId());
        var targetFolder = DriveApp.getFolderById(perjanjianFolderId);
        targetFolder.addFile(docFileMove);
        var rootFolder = DriveApp.getRootFolder();
        rootFolder.removeFile(docFileMove);
      }
    } catch (moveErr) {
      Logger.log('Gagal memindahkan dokumen ke folder perjanjian: ' + moveErr.message);
    }
    sCic.getRange(rowIdx, iURL + 1).setValue(docUrl);
    try {
      var emailAngg = getEmailAnggota_(cicObj['ID_Anggota']);
      if (emailAngg) {
        GmailApp.sendEmail(emailAngg,
          '[' + NAMA_KOPERASI + '] 📄 Dokumen Perjanjian Cicilan ' + idCicilan,
          'Assalamualaikum ' + cicObj['Nama_Anggota'] + ',\n\n' +
          'Dokumen perjanjian cicilan Anda telah berhasil dibuat.\n\n' +
          '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
          '📋 DETAIL PEMBIAYAAN\n' +
          '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
          'ID Cicilan    : ' + idCicilan + '\n' +
          'Produk        : ' + cicObj['Nama_Produk'] + '\n' +
          'Total         : Rp ' + (Number(cicObj['Total_Cicilan']) || 0).toLocaleString('id-ID') + '\n' +
          'Cicilan/Bulan : Rp ' + (Number(cicObj['Harga_Perbulan']) || 0).toLocaleString('id-ID') + '\n' +
          'Tenor         : ' + cicObj['Tenor_Bulan'] + ' bulan\n' +
          '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n' +
          '📄 Akses dokumen perjanjian:\n' + docUrl + '\n\n' +
          'Silakan baca dan pahami isi perjanjian tersebut.\n' +
          'Jika ada pertanyaan, hubungi Admin Koperasi.\n\n' +
          'Wassalamualaikum,\nAdmin Koperasi Madrasah Nurul Falah'
        );
      }
    } catch (ex) { Logger.log('Email perjanjian error: ' + ex.message); }
    logAktivitas_(sesi, 'GENERATE_PERJANJIAN', 'Cicilan',
      'Generate perjanjian cicilan: ' + idCicilan + ' → ' + namaDoc, 'Sukses');
    return { success: true, message: 'Dokumen perjanjian berhasil dibuat.', url: docUrl, nama: namaDoc };
  } catch (e) { return { success: false, message: e.message }; }
}
function getPerjanjianCicilan(tok, idCicilan) {
  try {
    var sesi = cekAuth(tok);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sCic = ss.getSheetByName('Cicilan');
    if (!sCic) return { success: true, url: '' };
    var raw = sCic.getDataRange().getValues();
    var HC = raw[0];
    var iId = HC.indexOf('ID_Cicilan');
    var iURL = HC.indexOf('URL_Dokumen');
    var iAng = HC.indexOf('ID_Anggota');
    if (iURL === -1) return { success: true, url: '' };
    var url = '';
    raw.slice(1).forEach(function (r) {
      if (String(r[iId]).trim() === idCicilan) {
        if (sesi.role !== 'Admin' && String(r[iAng]).trim() !== sesi.id) return;
        url = String(r[iURL] || '');
      }
    });
    return { success: true, url: url };
  } catch (e) { return { success: false, message: e.message }; }
}
function hitungStatusH7_(tglJatuhTempo) {
  var bulanMap = {
    'januari': 0, 'februari': 1, 'maret': 2, 'april': 3, 'mei': 4, 'juni': 5,
    'juli': 6, 'agustus': 7, 'september': 8, 'oktober': 9, 'november': 10, 'desember': 11
  };
  var str = String(tglJatuhTempo || '').trim();
  var match = str.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/);
  if (!match) {
    return { dalamH7: false, lewatJT: true, sisaHari: 0 };
  }
  var dd = parseInt(match[1], 10);
  var bulanIdx = bulanMap[match[2].toLowerCase()];
  var yyyy = parseInt(match[3], 10);
  if (bulanIdx === undefined || isNaN(dd) || isNaN(yyyy)) {
    return { dalamH7: false, lewatJT: true, sisaHari: 0 };
  }
  var jatuhTempo = new Date(yyyy, bulanIdx, dd);
  var now = new Date();
  var opsi = { timeZone: ZONA_WIB, year: 'numeric', month: '2-digit', day: '2-digit' };
  var parts = new Intl.DateTimeFormat('en-CA', opsi).format(now).split('-');
  var todayYear = parseInt(parts[0], 10);
  var todayMonth = parseInt(parts[1], 10) - 1;
  var todayDay = parseInt(parts[2], 10);
  var today = new Date(todayYear, todayMonth, todayDay);
  var diffMs = jatuhTempo.getTime() - today.getTime();
  var selisihHari = Math.round(diffMs / (24 * 60 * 60 * 1000));
  var dalamH7 = (selisihHari >= 0 && selisihHari <= 7);
  var lewatJT = (selisihHari < 0);
  var sisaHari = selisihHari > 7 ? selisihHari - 7 : 0;
  return { dalamH7: dalamH7, lewatJT: lewatJT, sisaHari: sisaHari };
}
function cekCicilanLunas_(ss, idCicilan) {
  var sC = ss.getSheetByName('Cicilan');
  var sA2 = ss.getSheetByName('Angsuran');
  if (!sC || !sA2) return false;
  var rawC = sC.getDataRange().getValues();
  var hC = rawC[0].map(function (h) { return String(h).trim(); });
  var iIdC = hC.indexOf('ID_Cicilan');
  var iStC = hC.indexOf('Status');
  var rowIdxC = -1;
  for (var i = 1; i < rawC.length; i++) {
    if (String(rawC[i][iIdC]).trim() === idCicilan) {
      rowIdxC = i + 1;
      break;
    }
  }
  if (rowIdxC === -1) return false;
  var statusCicilan = String(rawC[rowIdxC - 1][iStC]).trim();
  if (statusCicilan === 'Lunas') return true;
  var rawA = sA2.getDataRange().getValues();
  var hA = rawA[0].map(function (h) { return String(h).trim(); });
  var iIdCicA = hA.indexOf('ID_Cicilan');
  var iStA = hA.indexOf('Status_Bayar');
  var semuaLunas = true;
  var adaAngsuran = false;
  for (var j = 1; j < rawA.length; j++) {
    if (String(rawA[j][iIdCicA]).trim() === idCicilan) {
      adaAngsuran = true;
      if (String(rawA[j][iStA]).trim() !== 'Lunas') {
        semuaLunas = false;
        break;
      }
    }
  }
  if (!adaAngsuran || !semuaLunas) return false;
  try {
    sC.getRange(rowIdxC, iStC + 1).setValue('Lunas');
    try {
      var iIdAnggotaC = hC.indexOf('ID_Anggota');
      var iNamaProdukC = hC.indexOf('Nama_Produk');
      var iTenorC = hC.indexOf('Tenor_Bulan');
      var idAnggotaCic = (iIdAnggotaC !== -1) ? String(rawC[rowIdxC - 1][iIdAnggotaC]).trim() : '';
      var namaProdukCic = (iNamaProdukC !== -1) ? String(rawC[rowIdxC - 1][iNamaProdukC]).trim() : idCicilan;
      var tenorCic = (iTenorC !== -1) ? Number(rawC[rowIdxC - 1][iTenorC]) || 0 : 0;
      if (idAnggotaCic) {
        var judulLunas = '🎉 Cicilan Lunas!';
        var pesanLunas = 'Selamat! Semua angsuran untuk cicilan "' + namaProdukCic + '"' +
          (tenorCic > 0 ? ' (tenor ' + tenorCic + ' bulan)' : '') +
          ' telah LUNAS. Kewajiban cicilan Anda telah selesai.';
        tambahNotifikasiInternal_(ss, idAnggotaCic, judulLunas, pesanLunas, 'SUKSES');
      }
    } catch (exNotif) {
      Logger.log('cekCicilanLunas_ notifikasi error: ' + exNotif.message);
    }
    return true;
  } catch (e) {
    try {
      logAktivitas_(null, 'GAGAL_UPDATE_CICILAN_LUNAS', 'Angsuran',
        'Gagal update status cicilan ' + idCicilan + ' ke Lunas. Error: ' + e.message, 'Gagal');
    } catch (ex) { }
    return false;
  }
}
function cascadeRevertAngsuran_(ss, idCicilan, bulanKe) {
  var sA2 = ss.getSheetByName('Angsuran');
  if (!sA2) return [];
  var rawA = sA2.getDataRange().getValues();
  var hA = rawA[0].map(function (h) { return String(h).trim(); });
  var iIdAng = hA.indexOf('ID_Angsuran');
  var iIdCic = hA.indexOf('ID_Cicilan');
  var iBulan = hA.indexOf('Bulan_Ke');
  var iStBayar = hA.indexOf('Status_Bayar');
  var iTglPengajuan = hA.indexOf('Tgl_Pengajuan_Bayar');
  var iKodeVoucher = hA.indexOf('Kode_Voucher_Dipakai');
  var iDiskonVoucher = hA.indexOf('Diskon_Voucher');
  var reverted = [];
  var bulanKeNum = Number(bulanKe);
  for (var i = 1; i < rawA.length; i++) {
    var rowIdCic = String(rawA[i][iIdCic]).trim();
    var rowBulanKe = Number(rawA[i][iBulan]);
    var rowStatus = String(rawA[i][iStBayar]).trim();
    if (rowIdCic === idCicilan && rowBulanKe > bulanKeNum && rowStatus === 'Menunggu Verifikasi') {
      var rowIdx = i + 1;
      var rowIdAngsuran = String(rawA[i][iIdAng]).trim();
      if (iKodeVoucher !== -1) {
        var kodeVoucherCascade = String(rawA[i][iKodeVoucher] || '').trim();
        if (kodeVoucherCascade) {
          try {
            var rbResult = rollbackVoucherAngsuran_(ss, kodeVoucherCascade, rowIdAngsuran);
            if (rbResult && rbResult.success) {
              Logger.log('cascadeRevertAngsuran_ rollback voucher sukses: ID_Angsuran=' + rowIdAngsuran + ', Kode_Voucher=' + kodeVoucherCascade);
            } else {
              Logger.log('cascadeRevertAngsuran_ rollback voucher warning: ' + (rbResult && rbResult.warning || 'unknown') + ' | ID_Angsuran: ' + rowIdAngsuran + ', Kode_Voucher: ' + kodeVoucherCascade);
            }
          } catch (exCascade) {
            Logger.log('cascadeRevertAngsuran_ rollback voucher error: ' + exCascade.message + ' | ID_Angsuran: ' + rowIdAngsuran + ', Kode_Voucher: ' + kodeVoucherCascade);
          }
          sA2.getRange(rowIdx, iKodeVoucher + 1).setValue('');
          if (iDiskonVoucher !== -1) {
            sA2.getRange(rowIdx, iDiskonVoucher + 1).setValue(0);
          }
        }
      }
      sA2.getRange(rowIdx, iStBayar + 1).setValue('Belum Lunas');
      if (iTglPengajuan !== -1) {
        sA2.getRange(rowIdx, iTglPengajuan + 1).setValue('');
      }
      reverted.push(rowIdAngsuran);
    }
  }
  return reverted;
}
function ajukanBayarAngsuran(token, idAngsuran, kodeVoucher) {
  kodeVoucher = kodeVoucher || '';
  try {
    var sesi = cekAuth(token);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sA = ss.getSheetByName('Angsuran');
    if (!sA) throw new Error('Terjadi kesalahan server. Silakan coba lagi.');
    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
    } catch (e) {
      return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
    }
    try {
      var raw = sA.getDataRange().getValues();
      var H = raw[0].map(function (h) { return String(h).trim(); });
      var iId = H.indexOf('ID_Angsuran');
      var iSt = H.indexOf('Status_Bayar');
      var iJT = H.indexOf('Tgl_Jatuh_Tempo');
      var iCic = H.indexOf('ID_Cicilan');
      var iBulan = H.indexOf('Bulan_Ke');
      var iJumlah = H.indexOf('Jumlah_Tagihan');
      var iTglPengajuan = H.indexOf('Tgl_Pengajuan_Bayar');
      var iKodeVoucher = H.indexOf('Kode_Voucher_Dipakai');
      var iDiskonVoucher = H.indexOf('Diskon_Voucher');
      var rowIdx = -1;
      var rowData = null;
      for (var i = 1; i < raw.length; i++) {
        if (String(raw[i][iId]).trim() === String(idAngsuran).trim()) {
          rowIdx = i + 1;
          rowData = raw[i];
          break;
        }
      }
      if (rowIdx === -1) {
        return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
      }
      var statusBayar = String(rowData[iSt]).trim();
      if (statusBayar !== 'Belum Lunas') {
        return { success: false, message: 'Status angsuran telah berubah. Silakan refresh halaman.' };
      }
      var tglJatuhTempo = String(rowData[iJT]).trim();
      var statusH7 = hitungStatusH7_(tglJatuhTempo);
      if (!statusH7.dalamH7 && !statusH7.lewatJT) {
        return { success: false, message: 'Angsuran ini belum memasuki periode pembayaran.' };
      }
      var diskonVoucher = 0;
      var voucherKodeTerpakai = '';
      var jumlahTagihan = Number(rowData[iJumlah]) || 0;
      if (kodeVoucher && String(kodeVoucher).trim() !== '') {
        var idAnggota = String(sesi.id || '').trim();
        var cekFormat = cekFormatKodeVoucher_(kodeVoucher);
        if (!cekFormat.valid) {
          return { success: false, message: cekFormat.message };
        }
        var voucherInfo;
        try {
          voucherInfo = pakaiVoucherAngsuran_(ss, kodeVoucher, idAnggota);
        } catch (eVoucher) {
          return { success: false, message: eVoucher.message };
        }
        var sVc = ss.getSheetByName('Voucher');
        var rawVc = sVc.getDataRange().getValues();
        var headerVc = rawVc[0] || [];
        var idxMb = headerVc.indexOf('Min_Belanja');
        var idxKb = headerVc.indexOf('Kategori_Berlaku');
        var rowVcData = rawVc[voucherInfo.rowIdx - 1] || [];
        var rawMinBelanja = (idxMb !== -1) ? rowVcData[idxMb] : 0;
        var rawKategoriBerlaku = (idxKb !== -1) ? rowVcData[idxKb] : 'SEMUA';
        var minBelanja = parseMinBelanja_(rawMinBelanja, voucherInfo.kode);
        var kategoriBerlaku = parseKategoriBerlaku_(rawKategoriBerlaku, voucherInfo.kode);
        if (minBelanja > 0 || kategoriBerlaku !== 'SEMUA') {
          var sheetsCalc = {
            angsuran: sA,
            cicilan: ss.getSheetByName('Cicilan'),
            produk: ss.getSheetByName('Produk')
          };
          var hitung = hitungSubtotalBerlakuAngsuran_(idAngsuran, kategoriBerlaku, sheetsCalc);
          var subtotalBerlaku = hitung.subtotalBerlaku;
          if (hitung.idKategori === null && kategoriBerlaku !== 'SEMUA') {
            return { success: false, message: 'Kategori produk cicilan tidak dapat ditentukan.' };
          }
          var sheetKategori = ss.getSheetByName('Kategori');
          var namaKategori = resolveNamaKategori_(kategoriBerlaku, sheetKategori);
          var hasilSk = validasiSkVoucher_({
            voucher: { Nilai_Diskon: voucherInfo.nilai },
            subtotalBerlaku: subtotalBerlaku,
            kategoriBerlaku: kategoriBerlaku,
            minBelanja: minBelanja,
            namaKategori: namaKategori,
            modePreview: false
          });
          if (!hasilSk.sukses) {
            return { success: false, message: hasilSk.message };
          }
        }
        diskonVoucher = Math.min(Number(voucherInfo.nilai) || 0, jumlahTagihan);
        voucherKodeTerpakai = voucherInfo.kode;
        try {
          markVoucherAngsuranTerpakai_(ss, voucherInfo.kode, idAngsuran, idAnggota);
        } catch (eMark) {
          return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
        }
        if (iKodeVoucher !== -1) {
          sA.getRange(rowIdx, iKodeVoucher + 1).setValue(voucherKodeTerpakai);
        }
        if (iDiskonVoucher !== -1) {
          sA.getRange(rowIdx, iDiskonVoucher + 1).setValue(diskonVoucher);
        }
      }
      var tglPengajuan = formatTanggal(new Date(), false, true);
      try {
        sA.getRange(rowIdx, iSt + 1).setValue('Menunggu Verifikasi');
        if (iTglPengajuan !== -1) {
          simpanSebagaiTeks(sA, rowIdx, iTglPengajuan + 1, tglPengajuan);
        }
      } catch (eStatus) {
        if (voucherKodeTerpakai) {
          try { rollbackVoucherAngsuran_(ss, voucherKodeTerpakai, idAngsuran); } catch (_) { }
          if (iKodeVoucher !== -1) {
            try { sA.getRange(rowIdx, iKodeVoucher + 1).setValue(''); } catch (_) { }
          }
          if (iDiskonVoucher !== -1) {
            try { sA.getRange(rowIdx, iDiskonVoucher + 1).setValue(0); } catch (_) { }
          }
        }
        return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
      }
      try {
        var sAnggota = ss.getSheetByName('Anggota');
        if (sAnggota) {
          var anggotaData = sheetToObjects(sAnggota);
          var adminRoles = ['Super_Admin', 'Admin', 'Bendahara'];
          var bulanKe = String(rowData[iBulan]).trim();
          var judul = '💳 Pengajuan Pembayaran Angsuran';
          var pesan = sesi.nama + ' mengajukan pembayaran angsuran bulan ke-' + bulanKe +
            ' sebesar Rp ' + jumlahTagihan.toLocaleString('id-ID');
          if (voucherKodeTerpakai) {
            pesan += ' (Voucher: ' + voucherKodeTerpakai + ', Diskon: Rp ' +
              diskonVoucher.toLocaleString('id-ID') + ')';
          }
          pesan += '. Silakan verifikasi.';
          anggotaData.forEach(function (a) {
            var role = String(a['Role'] || '').trim();
            if (adminRoles.indexOf(role) !== -1 && String(a['Status'] || '').trim() === 'Aktif') {
              tambahNotifikasiInternal_(ss, a['ID_Anggota'], judul, pesan, 'INFO');
            }
          });
        }
      } catch (ex) {
        Logger.log('ajukanBayarAngsuran notifikasi error: ' + ex.message);
      }
      try {
        var detail = 'ID_Angsuran: ' + idAngsuran + ', Jumlah_Tagihan: Rp ' +
          jumlahTagihan.toLocaleString('id-ID');
        if (voucherKodeTerpakai) {
          detail += ', Kode_Voucher: ' + voucherKodeTerpakai +
            ', Diskon_Voucher: Rp ' + diskonVoucher.toLocaleString('id-ID');
        }
        try {
          logAktivitas_(sesi, 'AJUKAN_BAYAR', 'Angsuran', detail, 'Sukses');
        } catch (retryEx) {
          try { logAktivitas_(sesi, 'AJUKAN_BAYAR', 'Angsuran', detail, 'Sukses'); } catch (e2) { }
        }
      } catch (ex) {
        Logger.log('ajukanBayarAngsuran logAktivitas_ error: ' + ex.message);
      }
      return { success: true, message: 'Pembayaran berhasil diajukan. Menunggu verifikasi admin.' };
    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    if (e.message === 'Sesi berakhir. Silakan login kembali.') {
      return { success: false, message: 'Sesi berakhir. Silakan login kembali.' };
    }
    return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
  }
}
function ajukanBayarLebihAwal(token, idAngsuran, kodeVoucher) {
  kodeVoucher = kodeVoucher || '';
  try {
    var sesi = cekAuth(token);
    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
    } catch (e) {
      return { success: false, message: 'Server sedang sibuk. Silakan coba lagi.' };
    }
    try {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sA = getSheet_('Angsuran');
      var raw = sA.getDataRange().getValues();
      var H = raw[0].map(function (h) { return String(h).trim(); });
      var iId = H.indexOf('ID_Angsuran');
      var iCic = H.indexOf('ID_Cicilan');
      var iBulan = H.indexOf('Bulan_Ke');
      var iSt = H.indexOf('Status_Bayar');
      var iTglPengajuan = H.indexOf('Tgl_Pengajuan_Bayar');
      var iJumlah = H.indexOf('Jumlah_Tagihan');
      var iTglJT = H.indexOf('Tgl_Jatuh_Tempo');
      var iKodeVoucher = H.indexOf('Kode_Voucher_Dipakai');
      var iDiskonVoucher = H.indexOf('Diskon_Voucher');
      var rowIdx = -1;
      var idCicilan = '';
      var bulanKe = 0;
      var jumlahTagihan = 0;
      var tglJatuhTempo = '';
      for (var i = 1; i < raw.length; i++) {
        if (String(raw[i][iId]).trim() === idAngsuran) {
          rowIdx = i + 1;
          idCicilan = String(raw[i][iCic]).trim();
          bulanKe = Number(raw[i][iBulan]);
          jumlahTagihan = Number(raw[i][iJumlah]) || 0;
          tglJatuhTempo = String(raw[i][iTglJT] || '').trim();
          var statusSaatIni = String(raw[i][iSt]).trim();
          if (statusSaatIni !== 'Belum Lunas') {
            return { success: false, message: 'Status angsuran telah berubah. Silakan refresh halaman.' };
          }
          break;
        }
      }
      if (rowIdx === -1) {
        return { success: false, message: 'Angsuran tidak ditemukan.' };
      }
      var angsuranSamaCicilan = [];
      for (var j = 1; j < raw.length; j++) {
        if (String(raw[j][iCic]).trim() === idCicilan) {
          angsuranSamaCicilan.push({
            bulanKe: Number(raw[j][iBulan]),
            status: String(raw[j][iSt]).trim()
          });
        }
      }
      angsuranSamaCicilan.sort(function (a, b) { return a.bulanKe - b.bulanKe; });
      for (var k = 0; k < angsuranSamaCicilan.length; k++) {
        var ang = angsuranSamaCicilan[k];
        if (ang.bulanKe < bulanKe) {
          if (ang.status !== 'Lunas' && ang.status !== 'Menunggu Verifikasi') {
            return { success: false, message: 'Angsuran sebelumnya belum dibayar.' };
          }
        }
      }
      var countPending = 0;
      for (var m = 0; m < angsuranSamaCicilan.length; m++) {
        if (angsuranSamaCicilan[m].status === 'Menunggu Verifikasi') {
          countPending++;
        } else {
          countPending = 0;
        }
        if (countPending >= 3) {
          return { success: false, message: 'Maksimal 3 angsuran berturut-turut yang menunggu verifikasi.' };
        }
      }
      var diskonVoucher = 0;
      var voucherKodeTerpakai = '';
      if (kodeVoucher && String(kodeVoucher).trim() !== '') {
        var idAnggota = String(sesi.id || '').trim();
        var cekFormat = cekFormatKodeVoucher_(kodeVoucher);
        if (!cekFormat.valid) {
          return { success: false, message: cekFormat.message };
        }
        var voucherInfo;
        try {
          voucherInfo = pakaiVoucherAngsuran_(ss, kodeVoucher, idAnggota);
        } catch (eVoucher) {
          return { success: false, message: eVoucher.message };
        }
        var sVc = ss.getSheetByName('Voucher');
        var rawVc = sVc.getDataRange().getValues();
        var headerVc = rawVc[0] || [];
        var idxMb = headerVc.indexOf('Min_Belanja');
        var idxKb = headerVc.indexOf('Kategori_Berlaku');
        var rowVcData = rawVc[voucherInfo.rowIdx - 1] || [];
        var rawMinBelanja = (idxMb !== -1) ? rowVcData[idxMb] : 0;
        var rawKategoriBerlaku = (idxKb !== -1) ? rowVcData[idxKb] : 'SEMUA';
        var minBelanja = parseMinBelanja_(rawMinBelanja, voucherInfo.kode);
        var kategoriBerlaku = parseKategoriBerlaku_(rawKategoriBerlaku, voucherInfo.kode);
        if (minBelanja > 0 || kategoriBerlaku !== 'SEMUA') {
          var sheetsCalc = {
            angsuran: sA,
            cicilan: ss.getSheetByName('Cicilan'),
            produk: ss.getSheetByName('Produk')
          };
          var hitung = hitungSubtotalBerlakuAngsuran_(idAngsuran, kategoriBerlaku, sheetsCalc);
          var subtotalBerlaku = hitung.subtotalBerlaku;
          if (hitung.idKategori === null && kategoriBerlaku !== 'SEMUA') {
            return { success: false, message: 'Kategori produk cicilan tidak dapat ditentukan.' };
          }
          var sheetKategori = ss.getSheetByName('Kategori');
          var namaKategori = resolveNamaKategori_(kategoriBerlaku, sheetKategori);
          var hasilSk = validasiSkVoucher_({
            voucher: { Nilai_Diskon: voucherInfo.nilai },
            subtotalBerlaku: subtotalBerlaku,
            kategoriBerlaku: kategoriBerlaku,
            minBelanja: minBelanja,
            namaKategori: namaKategori,
            modePreview: false
          });
          if (!hasilSk.sukses) {
            return { success: false, message: hasilSk.message };
          }
        }
        diskonVoucher = Math.min(Number(voucherInfo.nilai) || 0, jumlahTagihan);
        voucherKodeTerpakai = voucherInfo.kode;
        try {
          markVoucherAngsuranTerpakai_(ss, voucherInfo.kode, idAngsuran, idAnggota);
        } catch (eMark) {
          return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
        }
        if (iKodeVoucher !== -1) {
          sA.getRange(rowIdx, iKodeVoucher + 1).setValue(voucherKodeTerpakai);
        }
        if (iDiskonVoucher !== -1) {
          sA.getRange(rowIdx, iDiskonVoucher + 1).setValue(diskonVoucher);
        }
      }
      var tglPengajuan = formatTanggal(new Date(), false, true);
      try {
        sA.getRange(rowIdx, iSt + 1).setValue('Menunggu Verifikasi');
        if (iTglPengajuan !== -1) {
          simpanSebagaiTeks(sA, rowIdx, iTglPengajuan + 1, tglPengajuan);
        }
      } catch (eStatus) {
        if (voucherKodeTerpakai) {
          try { rollbackVoucherAngsuran_(ss, voucherKodeTerpakai, idAngsuran); } catch (_) { }
          if (iKodeVoucher !== -1) {
            try { sA.getRange(rowIdx, iKodeVoucher + 1).setValue(''); } catch (_) { }
          }
          if (iDiskonVoucher !== -1) {
            try { sA.getRange(rowIdx, iDiskonVoucher + 1).setValue(0); } catch (_) { }
          }
        }
        return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
      }
      try {
        var sAnggota = ss.getSheetByName('Anggota');
        if (sAnggota) {
          var adminRolesNotif = ['Super_Admin', 'Admin', 'Bendahara'];
          var anggotaData = sheetToObjects(sAnggota);
          var judul = '💳 Pengajuan Bayar Lebih Awal';
          var pesan = sesi.nama + ' mengajukan pembayaran lebih awal untuk angsuran ke-' + bulanKe +
            ' sebesar Rp ' + jumlahTagihan.toLocaleString('id-ID');
          if (voucherKodeTerpakai) {
            pesan += ' (Voucher: ' + voucherKodeTerpakai + ', Diskon: Rp ' +
              diskonVoucher.toLocaleString('id-ID') + ')';
          }
          pesan += '. Silakan verifikasi.';
          anggotaData.forEach(function (a) {
            var role = String(a['Role'] || '').trim();
            if (adminRolesNotif.indexOf(role) !== -1 && String(a['Status'] || '').trim() === 'Aktif') {
              tambahNotifikasiInternal_(ss, a['ID_Anggota'], judul, pesan, 'INFO');
            }
          });
        }
      } catch (ex) {
        Logger.log('ajukanBayarLebihAwal notifikasi error: ' + ex.message);
      }
      try {
        var detail = 'ID_Angsuran: ' + idAngsuran + ', Jumlah_Tagihan: Rp ' +
          jumlahTagihan.toLocaleString('id-ID');
        if (voucherKodeTerpakai) {
          detail += ', Kode_Voucher: ' + voucherKodeTerpakai +
            ', Diskon_Voucher: Rp ' + diskonVoucher.toLocaleString('id-ID');
        }
        try {
          logAktivitas_(sesi, 'AJUKAN_BAYAR', 'Angsuran', detail, 'Sukses');
        } catch (retryEx) {
          try { logAktivitas_(sesi, 'AJUKAN_BAYAR', 'Angsuran', detail, 'Sukses'); } catch (e2) { }
        }
      } catch (ex) {
        Logger.log('ajukanBayarLebihAwal logAktivitas_ error: ' + ex.message);
      }
      return { success: true, message: 'Pengajuan pembayaran lebih awal berhasil. Menunggu verifikasi admin.' };
    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    if (e.message === 'Sesi berakhir. Silakan login kembali.') {
      return { success: false, message: e.message };
    }
    return { success: false, message: e.message || 'Terjadi kesalahan server. Silakan coba lagi.' };
  }
}
function getPendingVerifikasi(token) {
  try {
    // FIX #3: gunakan cekIzin('approve_cicilan') sesuai PERMISSION_MATRIX
    // agar Operator tidak bisa mengakses daftar pending verifikasi angsuran
    cekIzin(token, 'approve_cicilan');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sA = ss.getSheetByName('Angsuran');
    if (!sA) return { success: true, data: [] };
    var headCheck = sA.getRange(1, 1, 1, sA.getLastColumn()).getValues()[0];
    if (headCheck.indexOf('Tgl_Pengajuan_Bayar') === -1) {
      sA.getRange(1, sA.getLastColumn() + 1).setValue('Tgl_Pengajuan_Bayar');
    }
    var angsuranData = sheetToObjects(sA);
    var pendingAngsuran = angsuranData.filter(function (r) {
      return String(r['Status_Bayar'] || '').trim() === 'Menunggu Verifikasi';
    });
    var sC = ss.getSheetByName('Cicilan');
    var cicilanMap = {};
    if (sC) {
      var cicilanData = sheetToObjects(sC);
      cicilanData.forEach(function (c) {
        cicilanMap[String(c['ID_Cicilan'] || '').trim()] = {
          Nama_Anggota: String(c['Nama_Anggota'] || ''),
          Nama_Produk: String(c['Nama_Produk'] || '')
        };
      });
    }
    var result = pendingAngsuran.map(function (a) {
      var idCicilan = String(a['ID_Cicilan'] || '').trim();
      var cicilan = cicilanMap[idCicilan] || { Nama_Anggota: '', Nama_Produk: '' };
      return {
        ID_Angsuran: String(a['ID_Angsuran'] || ''),
        Nama_Anggota: cicilan.Nama_Anggota,
        Nama_Produk: cicilan.Nama_Produk,
        Bulan_Ke: a['Bulan_Ke'],
        Jumlah_Tagihan: a['Jumlah_Tagihan'],
        Tgl_Jatuh_Tempo: String(a['Tgl_Jatuh_Tempo'] || ''),
        Tgl_Pengajuan_Bayar: (function (v) {
          if (!v) return '';
          if (v instanceof Date) return formatTanggal(v, false, true);
          return String(v);
        })(a['Tgl_Pengajuan_Bayar']),
        Kode_Voucher_Dipakai: String(a['Kode_Voucher_Dipakai'] || ''),
        Diskon_Voucher: Number(a['Diskon_Voucher'] || 0)
      };
    });
    result.sort(function (a, b) {
      var tglA = String(a.Tgl_Pengajuan_Bayar || '');
      var tglB = String(b.Tgl_Pengajuan_Bayar || '');
      if (tglA < tglB) return -1;
      if (tglA > tglB) return 1;
      return 0;
    });
    return { success: true, data: result };
  } catch (e) {
    if (e.message === 'Sesi berakhir. Silakan login kembali.' ||
      e.message.indexOf('Akses ditolak') !== -1) {
      return { success: false, message: e.message };
    }
    return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
  }
}
function verifikasiPembayaranAngsuran(token, idAngsuran, disetujui, alasanTolak) {
  try {
    // FIX #3: gunakan cekIzin('approve_cicilan') sesuai PERMISSION_MATRIX
    // agar Operator tidak bisa memverifikasi pembayaran angsuran
    var sesi = cekIzin(token, 'approve_cicilan');
    if (!disetujui) {
      if (!alasanTolak || String(alasanTolak).trim().length < 10) {
        return { success: false, message: 'Alasan penolakan minimal 10 karakter.' };
      }
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sA = ss.getSheetByName('Angsuran');
    if (!sA) throw new Error('Terjadi kesalahan server. Silakan coba lagi.');
    var lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
    } catch (e) {
      return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
    }
    try {
      var raw = sA.getDataRange().getValues();
      var H = raw[0].map(function (h) { return String(h).trim(); });
      var iId = H.indexOf('ID_Angsuran');
      var iSt = H.indexOf('Status_Bayar');
      var iCic = H.indexOf('ID_Cicilan');
      var iBulan = H.indexOf('Bulan_Ke');
      var iJumlah = H.indexOf('Jumlah_Tagihan');
      var iTglBayar = H.indexOf('Tgl_Bayar');
      var iCatatan = H.indexOf('Catatan');
      var iTglPengajuan = H.indexOf('Tgl_Pengajuan_Bayar');
      var iKodeVoucher = H.indexOf('Kode_Voucher_Dipakai');
      var iDiskonVoucher = H.indexOf('Diskon_Voucher');
      var rowIdx = -1;
      var rowData = null;
      for (var i = 1; i < raw.length; i++) {
        if (String(raw[i][iId]).trim() === String(idAngsuran).trim()) {
          rowIdx = i + 1;
          rowData = raw[i];
          break;
        }
      }
      if (rowIdx === -1) {
        return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
      }
      var statusBayar = String(rowData[iSt]).trim();
      if (statusBayar !== 'Menunggu Verifikasi') {
        return { success: false, message: 'Status angsuran telah berubah. Silakan refresh halaman.' };
      }
      var idCicilan = String(rowData[iCic]).trim();
      var bulanKe = Number(rowData[iBulan]);
      var jumlahTagihan = Number(rowData[iJumlah]) || 0;
      if (disetujui) {
        var tglBayar = formatTanggal(new Date(), false, true);
        sA.getRange(rowIdx, iSt + 1).setValue('Lunas');
        if (iTglBayar !== -1) {
          sA.getRange(rowIdx, iTglBayar + 1).setValue(tglBayar);
        }
        // FIX #18: bungkus cekCicilanLunas_ dengan try-catch agar kegagalan
        // update status cicilan induk tidak corrupt state (angsuran sudah Lunas
        // tapi fungsi ini throw error yang menggagalkan seluruh response)
        try {
          cekCicilanLunas_(ss, idCicilan);
        } catch (eCekLunas) {
          Logger.log('verifikasiPembayaranAngsuran: cekCicilanLunas_ gagal untuk ' +
            idCicilan + ': ' + eCekLunas.message);
          try {
            logAktivitas_(sesi, 'GAGAL_CEK_CICILAN_LUNAS', 'Angsuran',
              'cekCicilanLunas_ gagal setelah verifikasi angsuran ' + idAngsuran +
              ' (cicilan ' + idCicilan + '): ' + eCekLunas.message, 'Gagal');
          } catch (_) {}
        }
        try {
          var sC = ss.getSheetByName('Cicilan');
          if (sC) {
            var cicilanData = sheetToObjects(sC);
            var cicilan = null;
            for (var c = 0; c < cicilanData.length; c++) {
              if (String(cicilanData[c]['ID_Cicilan'] || '').trim() === idCicilan) {
                cicilan = cicilanData[c];
                break;
              }
            }
            if (cicilan) {
              var idAnggota = String(cicilan['ID_Anggota'] || '').trim();
              var namaAnggota = String(cicilan['Nama_Anggota'] || '').trim();
              var judul = '✅ Pembayaran Dikonfirmasi';
              var pesan = 'Pembayaran angsuran bulan ke-' + bulanKe +
                ' sebesar Rp ' + jumlahTagihan.toLocaleString('id-ID') +
                ' telah dikonfirmasi oleh admin.';
              tambahNotifikasiInternal_(ss, idAnggota, judul, pesan, 'SUKSES');
            }
          }
        } catch (ex) {
          Logger.log('verifikasiPembayaranAngsuran notifikasi error: ' + ex.message);
        }
        try {
          var namaAnggotaLog = '';
          if (typeof cicilan !== 'undefined' && cicilan) {
            namaAnggotaLog = String(cicilan['Nama_Anggota'] || '');
          }
          var detail = 'ID_Angsuran: ' + idAngsuran + ', Nama_Anggota: ' + namaAnggotaLog +
            ', Jumlah_Tagihan: Rp ' + jumlahTagihan.toLocaleString('id-ID');
          logAktivitas_(sesi, 'KONFIRMASI_BAYAR', 'Angsuran', detail, 'Sukses');
        } catch (ex) {
          Logger.log('verifikasiPembayaranAngsuran logAktivitas_ error: ' + ex.message);
        }
        return { success: true, message: 'Pembayaran berhasil dikonfirmasi.' };
      } else {
        var kodeVoucherDipakai = '';
        var diskonVoucherVal = 0;
        if (iKodeVoucher !== -1) {
          kodeVoucherDipakai = String(rowData[iKodeVoucher] || '').trim();
        }
        if (iDiskonVoucher !== -1) {
          diskonVoucherVal = Number(rowData[iDiskonVoucher]) || 0;
        }
        var voucherDikembalikan = false;
        if (kodeVoucherDipakai) {
          try {
            var rollbackResult = rollbackVoucherAngsuran_(ss, kodeVoucherDipakai, idAngsuran);
            if (rollbackResult.success) {
              voucherDikembalikan = true;
            } else {
              Logger.log('verifikasiPembayaranAngsuran rollback voucher warning: ' + (rollbackResult.warning || 'unknown') + ' | ID_Angsuran: ' + idAngsuran + ', Kode_Voucher: ' + kodeVoucherDipakai);
            }
          } catch (exRb) {
            Logger.log('verifikasiPembayaranAngsuran rollback voucher error: ' + exRb.message + ' | ID_Angsuran: ' + idAngsuran);
          }
          if (iKodeVoucher !== -1) {
            sA.getRange(rowIdx, iKodeVoucher + 1).setValue('');
          }
          if (iDiskonVoucher !== -1) {
            sA.getRange(rowIdx, iDiskonVoucher + 1).setValue(0);
          }
        }
        sA.getRange(rowIdx, iSt + 1).setValue('Belum Lunas');
        if (iCatatan !== -1) {
          sA.getRange(rowIdx, iCatatan + 1).setValue(String(alasanTolak).trim());
        }
        if (iTglPengajuan !== -1) {
          sA.getRange(rowIdx, iTglPengajuan + 1).setValue('');
        }
        cascadeRevertAngsuran_(ss, idCicilan, bulanKe);
        try {
          var sC2 = ss.getSheetByName('Cicilan');
          if (sC2) {
            var cicilanData2 = sheetToObjects(sC2);
            var cicilan2 = null;
            for (var c2 = 0; c2 < cicilanData2.length; c2++) {
              if (String(cicilanData2[c2]['ID_Cicilan'] || '').trim() === idCicilan) {
                cicilan2 = cicilanData2[c2];
                break;
              }
            }
            if (cicilan2) {
              var idAnggota2 = String(cicilan2['ID_Anggota'] || '').trim();
              var judul2 = '❌ Pembayaran Ditolak';
              var pesan2 = 'Pembayaran angsuran bulan ke-' + bulanKe +
                ' sebesar Rp ' + jumlahTagihan.toLocaleString('id-ID') +
                ' ditolak. Alasan: ' + String(alasanTolak).trim();
              if (voucherDikembalikan && kodeVoucherDipakai) {
                pesan2 += '\n\nVoucher ' + kodeVoucherDipakai + ' (diskon Rp ' + diskonVoucherVal.toLocaleString('id-ID') + ') telah dikembalikan dan dapat digunakan kembali.';
              }
              tambahNotifikasiInternal_(ss, idAnggota2, judul2, pesan2, 'PERINGATAN');
            }
          }
        } catch (ex) {
          Logger.log('verifikasiPembayaranAngsuran notifikasi tolak error: ' + ex.message);
        }
        try {
          var namaAnggotaLog2 = '';
          if (typeof cicilan2 !== 'undefined' && cicilan2) {
            namaAnggotaLog2 = String(cicilan2['Nama_Anggota'] || '');
          }
          var detail2 = 'ID_Angsuran: ' + idAngsuran + ', Nama_Anggota: ' + namaAnggotaLog2 +
            ', Alasan: ' + String(alasanTolak).trim();
          logAktivitas_(sesi, 'TOLAK_BAYAR', 'Angsuran', detail2, 'Sukses');
        } catch (ex) {
          Logger.log('verifikasiPembayaranAngsuran logAktivitas_ tolak error: ' + ex.message);
        }
        if (kodeVoucherDipakai) {
          try {
            var detailRollback = 'ID_Angsuran: ' + idAngsuran + ', Kode_Voucher: ' + kodeVoucherDipakai + ', Nilai_Diskon: Rp ' + diskonVoucherVal.toLocaleString('id-ID');
            try {
              logAktivitas_(sesi, 'ROLLBACK_VOUCHER', 'Angsuran', detailRollback, 'Sukses');
            } catch (retryEx) {
              try { logAktivitas_(sesi, 'ROLLBACK_VOUCHER', 'Angsuran', detailRollback, 'Sukses'); } catch (e2) { }
            }
          } catch (ex) {
            Logger.log('verifikasiPembayaranAngsuran logAktivitas_ ROLLBACK_VOUCHER error: ' + ex.message);
          }
        }
        return { success: true, message: 'Pembayaran berhasil ditolak.' };
      }
    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    if (e.message === 'Sesi berakhir. Silakan login kembali.' ||
      e.message.indexOf('Akses ditolak') !== -1) {
      return { success: false, message: e.message };
    }
    return { success: false, message: 'Terjadi kesalahan server. Silakan coba lagi.' };
  }
}