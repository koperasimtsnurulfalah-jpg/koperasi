function generateKodeVoucher_() {
  var alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var bagian = '';
  for (var i = 0; i < 6; i++) {
    bagian += alphabet.charAt(Math.floor(Math.random() * alphabet.length));
  }
  return 'VC-' + Utilities.formatDate(new Date(), ZONA_WIB, 'yyMMdd') + '-' + bagian;
}
function buatVoucher_(ss, idAnggota, namaAngg, jumlahPoin, rewardInfo, ket, oleh) {
  // FIX #10: bungkus snapshot kode + appendRow dengan withLock_ agar
  // tidak ada dua panggilan concurrent (mis. double-click anggota) yang
  // menghasilkan kode sama atau memotong poin dua kali
  return withLock_(function () {
  var sVc2 = ss.getSheetByName('Voucher');
  if (!sVc2) {
    setupFase3(ss);
    sVc2 = ss.getSheetByName('Voucher');
    if (!sVc2) throw new Error('Sheet Voucher tidak ditemukan.');
  }
  var existing = sheetToObjects(sVc2).map(function (r) { return String(r['Kode_Voucher'] || ''); });
  var kode;
  do { kode = generateKodeVoucher_(); } while (existing.indexOf(kode) !== -1);
  var hariExp = parseInt(getKonfigurasi_('voucher_expired_hari'), 10);
  if (isNaN(hariExp) || hariExp <= 0) hariExp = 90;
  var now = new Date();
  var expDate = new Date(now.getTime() + hariExp * 24 * 60 * 60 * 1000);
  var tglDibuat = formatTanggal(now, false, true);
  var tglExp = formatTanggal(expDate, false, false);
  sVc2.appendRow([
    kode,
    String(idAnggota),
    namaAngg || '',
    rewardInfo.tipe,
    Number(rewardInfo.nilai) || 0,
    Number(jumlahPoin) || 0,
    'Aktif',
    tglDibuat,
    tglExp,
    '',
    '',
    ket || ''
  ]);
  return {
    kode: kode,
    tipe: rewardInfo.tipe,
    nilai: Number(rewardInfo.nilai) || 0,
    poinDitukar: Number(jumlahPoin) || 0,
    tglDibuat: tglDibuat,
    tglExpired: tglExp,
    status: 'Aktif',
    label: rewardInfo.label,
  };
  }, 10000);
}
function validasiFieldVoucher_(payload) {
  var p = payload || {};
  var jenis = String(p.jenis_voucher == null ? '' : p.jenis_voucher).trim();
  if (jenis !== 'DISKON' && jenis !== 'DISKON_ANGSURAN') {
    throw new Error('Jenis voucher harus salah satu dari: DISKON, DISKON_ANGSURAN.');
  }
  var nilai = p.nilai_diskon;
  if (typeof nilai !== 'number' || !isFinite(nilai) ||
    Math.floor(nilai) !== nilai || nilai < 1 || nilai > 999999999) {
    throw new Error('Nilai diskon harus bilangan bulat positif paling besar 999.999.999.');
  }
  var masa = p.masa_berlaku_hari;
  if (typeof masa !== 'number' || !isFinite(masa) ||
    Math.floor(masa) !== masa || masa < 1 || masa > 3650) {
    throw new Error('Masa berlaku harus bilangan bulat antara 1 sampai 3650 hari.');
  }
  if (p.syarat_ketentuan != null && p.syarat_ketentuan !== '') {
    if (typeof p.syarat_ketentuan !== 'string' || p.syarat_ketentuan.length > 1000) {
      throw new Error('Syarat & ketentuan tidak boleh melebihi 1000 karakter.');
    }
  }
  if (p.keterangan != null && p.keterangan !== '') {
    if (typeof p.keterangan !== 'string' || p.keterangan.length > 500) {
      throw new Error('Keterangan tidak boleh melebihi 500 karakter.');
    }
  }
}
function isVoucherBersama_(kuotaTotalRaw) {
  if (kuotaTotalRaw == null) return false;
  var n = Number(kuotaTotalRaw);
  return isFinite(n) && Math.floor(n) === n && n >= 1;
}
function hitungPemakaianVoucherAnggota_(ss, kode, idAnggota) {
  if (!ss) return 0;
  var kd = String(kode || '').trim().toUpperCase();
  var ia = String(idAnggota || '').trim();
  if (!kd || !ia) return 0;
  var sP = ss.getSheetByName('Voucher_Pemakaian');
  if (!sP) return 0;
  if (sP.getLastRow() < 2) return 0;
  var data;
  try {
    data = sP.getDataRange().getValues();
  } catch (e) {
    Logger.log('hitungPemakaianVoucherAnggota_: gagal baca sheet — ' + e.message);
    return 0;
  }
  if (!data || data.length < 2) return 0;
  var H = data[0].map(function (h) { return String(h).trim(); });
  var iK = H.indexOf('Kode_Voucher');
  var iA = H.indexOf('ID_Anggota');
  if (iK === -1 || iA === -1) return 0;
  var count = 0;
  for (var r = 1; r < data.length; r++) {
    var k = String(data[r][iK] == null ? '' : data[r][iK]).trim().toUpperCase();
    if (k !== kd) continue;
    var a = String(data[r][iA] == null ? '' : data[r][iA]).trim();
    if (a === ia) count++;
  }
  return count;
}
function _catatPemakaianVoucher_(ss, kode, idAnggota, idTransaksi) {
  try {
    var sP = ss.getSheetByName('Voucher_Pemakaian');
    if (!sP) return;
    var idPakai = 'VPK' + String(Date.now()).slice(-10);
    var H = sP.getRange(1, 1, 1, sP.getLastColumn()).getValues()[0]
      .map(function (h) { return String(h).trim(); });
    var rowMap = {
      'ID_Pemakaian': idPakai,
      'Kode_Voucher': String(kode || '').trim().toUpperCase(),
      'ID_Anggota': String(idAnggota || '').trim(),
      'ID_Transaksi': String(idTransaksi || '').trim(),
      'Tgl_Pakai': formatTanggal(new Date(), false, true)
    };
    var rowVals = H.map(function (h) {
      return Object.prototype.hasOwnProperty.call(rowMap, h) ? rowMap[h] : '';
    });
    sP.appendRow(rowVals);
  } catch (e) {
    Logger.log('_catatPemakaianVoucher_ error — ' + e.message);
  }
}
function terbitkanVoucherManual(tok, payload) {
  var sesi = null;
  try {
    try {
      sesi = cekIzin(tok, 'kelola_voucher');
    } catch (eAuth) {
      var sesiPartial = ambilSesi(tok);
      logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
        'Operasi: terbitkanVoucherManual | alasan: ' +
        (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
      return { success: false, message: eAuth.message };
    }
    payload = payload || {};
    var mode = String(payload.mode || 'PERSONAL').trim().toUpperCase();
    if (mode !== 'PERSONAL' && mode !== 'BERSAMA') {
      throw new Error('Mode voucher harus PERSONAL atau BERSAMA.');
    }
    validasiFieldVoucher_(payload);
    var minBelanjaSnap;
    var katBerlakuSnap;
    try {
      minBelanjaSnap = _validasiMinBelanjaPayload_(payload.min_belanja);
      katBerlakuSnap = _validasiKategoriBerlakuPayload_(payload.kategori_berlaku);
    } catch (eSk) {
      throw new Error(eSk && eSk.message ? eSk.message : String(eSk));
    }
    var kuotaTotal = 0;
    var kuotaPerAnggota = 1;
    if (mode === 'BERSAMA') {
      var kt = Number(payload.kuota_total);
      if (!isFinite(kt) || Math.floor(kt) !== kt || kt < 1 || kt > 1000000) {
        throw new Error('Kuota total harus bilangan bulat antara 1 sampai 1.000.000.');
      }
      var kpa = Number(payload.kuota_per_anggota);
      if (!isFinite(kpa) || Math.floor(kpa) !== kpa || kpa < 1 || kpa > 100) {
        throw new Error('Kuota per anggota harus bilangan bulat antara 1 sampai 100.');
      }
      if (kpa > kt) {
        throw new Error('Kuota per anggota tidak boleh lebih besar dari kuota total.');
      }
      kuotaTotal = kt;
      kuotaPerAnggota = kpa;
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var anggota = null;
    if (mode === 'PERSONAL') {
      var idAnggotaIn = String(payload.id_anggota == null ? '' : payload.id_anggota).trim();
      if (idAnggotaIn === '') {
        throw new Error('Anggota tidak ditemukan atau tidak aktif.');
      }
      anggota = cariAnggotaAktif_(ss, idAnggotaIn);
      if (!anggota) {
        throw new Error('Anggota tidak ditemukan atau tidak aktif.');
      }
    }
    var jenisVoucher = String(payload.jenis_voucher).trim();
    var nilaiDiskon = Number(payload.nilai_diskon);
    var masaBerlakuHari = Number(payload.masa_berlaku_hari);
    var syaratKetentuan = (payload.syarat_ketentuan == null) ?
      '' : String(payload.syarat_ketentuan);
    var keteranganIn = (payload.keterangan == null) ?
      '' : String(payload.keterangan);
    var keterangan;
    if (keteranganIn.trim() === '') {
      keterangan = (mode === 'BERSAMA')
        ? 'Voucher Bersama oleh Admin'
        : 'Pemberian Manual oleh Admin';
    } else {
      keterangan = keteranganIn;
    }
    var hasil = withLock_(function () {
      var sVc = ss.getSheetByName('Voucher');
      if (!sVc) {
        throw new Error('Sheet Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
      }
      var lastCol = sVc.getLastColumn();
      if (lastCol < 1) {
        throw new Error('Sheet Voucher tidak memiliki header.');
      }
      var header = sVc.getRange(1, 1, 1, lastCol).getValues()[0]
        .map(function (h) { return String(h).trim(); });
      var iKode = header.indexOf('Kode_Voucher');
      if (iKode === -1) {
        throw new Error('Kolom Kode_Voucher tidak ditemukan di sheet Voucher.');
      }
      var existingKodes = {};
      if (sVc.getLastRow() >= 2) {
        var allKodes = sVc.getRange(2, iKode + 1, sVc.getLastRow() - 1, 1).getValues();
        for (var k = 0; k < allKodes.length; k++) {
          existingKodes[String(allKodes[k][0] == null ? '' : allKodes[k][0]).trim()] = true;
        }
      }
      var kode = '';
      for (var attempt = 0; attempt < 5; attempt++) {
        var candidate = generateKodeVoucher_();
        if (!existingKodes[candidate]) { kode = candidate; break; }
        Utilities.sleep(20);
      }
      if (kode === '') {
        throw new Error('Gagal membuat kode voucher unik setelah 5 percobaan.');
      }
      var now = new Date();
      var expDate = new Date(now.getTime() + masaBerlakuHari * 86400000);
      var tglDibuat = formatTanggal(now, false, true);
      var tglExp = formatTanggal(expDate, false, true);
      var sumber = 'ADMIN_MANUAL';
      var rowMap = {
        'Kode_Voucher': kode,
        'ID_Anggota': anggota ? anggota.id : '',
        'Nama_Anggota': anggota ? anggota.nama : '',
        'Tipe': jenisVoucher,
        'Nilai_Diskon': nilaiDiskon,
        'Poin_Ditukar': 0,
        'Status': 'Aktif',
        'Tgl_Dibuat': tglDibuat,
        'Tgl_Expired': tglExp,
        'ID_Transaksi_Pakai': '',
        'Tgl_Pakai': '',
        'Keterangan': keterangan,
        'Syarat_Ketentuan': syaratKetentuan,
        'Sumber_Penerbitan': sumber,
        'Kuota_Total': (mode === 'BERSAMA') ? kuotaTotal : '',
        'Kuota_Per_Anggota': (mode === 'BERSAMA') ? kuotaPerAnggota : '',
        'Pemakaian': (mode === 'BERSAMA') ? 0 : '',
        'Min_Belanja': minBelanjaSnap,
        'Kategori_Berlaku': katBerlakuSnap
      };
      var rowValues = header.map(function (h) {
        return Object.prototype.hasOwnProperty.call(rowMap, h) ? rowMap[h] : '';
      });
      sVc.appendRow(rowValues);
      return {
        kode: kode,
        tipe: jenisVoucher,
        nilai: nilaiDiskon,
        tglDibuat: tglDibuat,
        tglExpired: tglExp,
        sumberPenerbitan: sumber,
        mode: mode,
        kuotaTotal: kuotaTotal,
        kuotaPerAnggota: kuotaPerAnggota
      };
    }, 10000);
    try {
      var detailJson = JSON.stringify({
        Kode_Voucher: hasil.kode,
        ID_Anggota: (mode === 'BERSAMA') ? 'BERSAMA' : anggota.id,
        mode: mode,
        jenis_voucher: jenisVoucher,
        nilai_diskon: nilaiDiskon,
        masa_berlaku_hari: masaBerlakuHari,
        kuota_total: (mode === 'BERSAMA') ? kuotaTotal : null,
        kuota_per_anggota: (mode === 'BERSAMA') ? kuotaPerAnggota : null,
        Sumber_Penerbitan: hasil.sumberPenerbitan
      });
      logAktivitas_(sesi, 'TERBIT', 'Voucher', detailJson, 'Sukses');
    } catch (exLog) {
      Logger.log('terbitkanVoucherManual: logAktivitas_ gagal — ' +
        (exLog && exLog.message ? exLog.message : exLog));
    }
    if (mode === 'PERSONAL') {
      try {
        var nilaiFmt;
        try { nilaiFmt = ringkasanRupiah_(nilaiDiskon); }
        catch (_eFmt) { nilaiFmt = 'Rp ' + Number(nilaiDiskon).toLocaleString('id-ID'); }
        var pesanNotif = 'Anda menerima voucher ' + jenisVoucher + ' senilai ' +
          nilaiFmt + ' (kode ' + hasil.kode + '). Berlaku sampai ' +
          hasil.tglExpired + '.';
        tambahNotifikasiInternal_(ss, anggota.id, '🎟️ Voucher Baru Diterima',
          pesanNotif, 'INFO');
      } catch (exNotif) {
        Logger.log('terbitkanVoucherManual: notifikasi gagal — ' +
          (exNotif && exNotif.message ? exNotif.message : exNotif));
      }
    }
    return { success: true, data: hasil };
  } catch (e) {
    var msg = (e && e.message) ? e.message : String(e);
    if (sesi) {
      try {
        logAktivitas_(sesi, 'TERBIT', 'Voucher',
          'Gagal terbitkan voucher manual: ' + msg, 'Gagal');
      } catch (_ignored) { }
    }
    return { success: false, message: msg };
  }
}
function terbitkanVoucherManualBulk(tok, payload) {
  var sesi = null;
  try {
    try {
      sesi = cekIzin(tok, 'kelola_voucher');
    } catch (eAuth) {
      var sesiPartial = ambilSesi(tok);
      logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
        'Operasi: terbitkanVoucherManualBulk | alasan: ' +
        (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
      return { success: false, message: eAuth.message };
    }
    payload = payload || {};
    var recipients = payload.recipients;
    if (!Array.isArray(recipients)) {
      throw new Error('Daftar penerima (recipients) harus berupa array.');
    }
    if (recipients.length < 1 || recipients.length > 1000) {
      throw new Error('Jumlah penerima harus antara 1 sampai 1000.');
    }
    validasiFieldVoucher_(payload);
    var minBelanjaSnap;
    var katBerlakuSnap;
    try {
      minBelanjaSnap = _validasiMinBelanjaPayload_(payload.min_belanja);
      katBerlakuSnap = _validasiKategoriBerlakuPayload_(payload.kategori_berlaku);
    } catch (eSk) {
      throw new Error(eSk && eSk.message ? eSk.message : String(eSk));
    }
    var jenisVoucher = String(payload.jenis_voucher).trim();
    var nilaiDiskon = Number(payload.nilai_diskon);
    var masaBerlakuHari = Number(payload.masa_berlaku_hari);
    var syaratKetentuan = (payload.syarat_ketentuan == null) ?
      '' : String(payload.syarat_ketentuan);
    var keteranganIn = (payload.keterangan == null) ?
      '' : String(payload.keterangan);
    var keterangan = (keteranganIn.trim() === '') ?
      'Pemberian Manual oleh Admin' : keteranganIn;
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sVc = ss.getSheetByName('Voucher');
    if (!sVc) {
      throw new Error('Sheet Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
    }
    var lastCol = sVc.getLastColumn();
    if (lastCol < 1) {
      throw new Error('Sheet Voucher tidak memiliki header.');
    }
    var header = sVc.getRange(1, 1, 1, lastCol).getValues()[0]
      .map(function (h) { return String(h).trim(); });
    var iKode = header.indexOf('Kode_Voucher');
    if (iKode === -1) {
      throw new Error('Kolom Kode_Voucher tidak ditemukan di sheet Voucher.');
    }
    var existingKodes = {};
    if (sVc.getLastRow() >= 2) {
      var allKodes = sVc.getRange(2, iKode + 1, sVc.getLastRow() - 1, 1).getValues();
      for (var k = 0; k < allKodes.length; k++) {
        existingKodes[String(allKodes[k][0] == null ? '' : allKodes[k][0]).trim()] = true;
      }
    }
    var totalTarget = recipients.length;
    var berhasil = [];
    var gagal = [];
    var seenIds = Object.create(null);
    var sumber = 'ADMIN_MANUAL';
    // FIX #8: bungkus snapshot kode + seluruh loop append dengan withLock_
    // agar snapshot existingKodes dan semua sVc.appendRow terjadi secara atomik
    // — mencegah dua request concurrent menghasilkan kode voucher duplikat
    var bulkResult = withLock_(function () {
      // Re-snapshot kode setelah lock diperoleh agar selalu fresh
      var existingKodesLocked = {};
      if (sVc.getLastRow() >= 2) {
        var kodeSnap = sVc.getRange(2, iKode + 1, sVc.getLastRow() - 1, 1).getValues();
        for (var ks = 0; ks < kodeSnap.length; ks++) {
          existingKodesLocked[String(kodeSnap[ks][0] == null ? '' : kodeSnap[ks][0]).trim()] = true;
        }
      }
      var berhLock = [];
      var gagalLock = [];
      for (var i = 0; i < recipients.length; i++) {
        var rawId = String(recipients[i] == null ? '' : recipients[i]).trim();
        if (Object.prototype.hasOwnProperty.call(seenIds, rawId)) {
          gagalLock.push({ idAnggota: rawId, alasan: 'Duplikat dalam permintaan.' });
          continue;
        }
        seenIds[rawId] = true;
        var anggota;
        try {
          anggota = cariAnggotaAktif_(ss, rawId);
        } catch (eLookup) {
          gagalLock.push({ idAnggota: rawId, alasan: (eLookup && eLookup.message) ? eLookup.message : String(eLookup) });
          continue;
        }
        if (!anggota) {
          gagalLock.push({ idAnggota: rawId, alasan: 'Anggota tidak ditemukan atau tidak aktif.' });
          continue;
        }
        try {
          var kode = '';
          for (var attempt = 0; attempt < 5; attempt++) {
            var candidate = generateKodeVoucher_();
            if (!existingKodesLocked[candidate]) { kode = candidate; break; }
            Utilities.sleep(20);
          }
          if (kode === '') {
            throw new Error('Gagal membuat kode voucher unik setelah 5 percobaan.');
          }
          var now = new Date();
          var expDate = new Date(now.getTime() + masaBerlakuHari * 86400000);
          var tglDibuat = formatTanggal(now, false, true);
          var tglExp = formatTanggal(expDate, false, true);
          var rowMap = {
            'Kode_Voucher': kode,
            'ID_Anggota': anggota.id,
            'Nama_Anggota': anggota.nama,
            'Tipe': jenisVoucher,
            'Nilai_Diskon': nilaiDiskon,
            'Poin_Ditukar': 0,
            'Status': 'Aktif',
            'Tgl_Dibuat': tglDibuat,
            'Tgl_Expired': tglExp,
            'ID_Transaksi_Pakai': '',
            'Tgl_Pakai': '',
            'Keterangan': keterangan,
            'Syarat_Ketentuan': syaratKetentuan,
            'Sumber_Penerbitan': sumber,
            'Min_Belanja': minBelanjaSnap,
            'Kategori_Berlaku': katBerlakuSnap
          };
          var rowValues = header.map(function (h) {
            return Object.prototype.hasOwnProperty.call(rowMap, h) ? rowMap[h] : '';
          });
          sVc.appendRow(rowValues);
          existingKodesLocked[kode] = true;
          berhLock.push({ idAnggota: anggota.id, kode: kode });
          try {
            var nilaiFmt;
            try { nilaiFmt = ringkasanRupiah_(nilaiDiskon); }
            catch (_eFmt) { nilaiFmt = 'Rp ' + Number(nilaiDiskon).toLocaleString('id-ID'); }
            var pesanNotif = 'Anda menerima voucher ' + jenisVoucher + ' senilai ' +
              nilaiFmt + ' (kode ' + kode + '). Berlaku sampai ' + tglExp + '.';
            tambahNotifikasiInternal_(ss, anggota.id, '🎟️ Voucher Baru Diterima', pesanNotif, 'INFO');
          } catch (exNotif) {
            Logger.log('terbitkanVoucherManualBulk: notifikasi gagal untuk ' +
              anggota.id + ' — ' + (exNotif && exNotif.message ? exNotif.message : exNotif));
          }
        } catch (eAppend) {
          gagalLock.push({ idAnggota: rawId, alasan: (eAppend && eAppend.message) ? eAppend.message : String(eAppend) });
        }
      }
      return { berhasil: berhLock, gagal: gagalLock };
    }, 30000);
    berhasil = bulkResult.berhasil;
    gagal    = bulkResult.gagal;
    try {
      var detailJson = JSON.stringify({
        target: totalTarget,
        berhasil: berhasil.length,
        gagal: gagal.length,
        jenis_voucher: jenisVoucher,
        nilai_diskon: nilaiDiskon
      });
      logAktivitas_(sesi, 'TERBIT_BULK', 'Voucher', detailJson, 'Sukses');
    } catch (exLog) {
      Logger.log('terbitkanVoucherManualBulk: logAktivitas_ gagal — ' +
        (exLog && exLog.message ? exLog.message : exLog));
    }
    return {
      success: true,
      data: {
        totalTarget: totalTarget,
        jumlahBerhasil: berhasil.length,
        jumlahGagal: gagal.length,
        berhasil: berhasil,
        gagal: gagal
      }
    };
  } catch (e) {
    var msg = (e && e.message) ? e.message : String(e);
    if (sesi) {
      try {
        logAktivitas_(sesi, 'TERBIT_BULK', 'Voucher',
          'Gagal terbitkan voucher manual bulk: ' + msg, 'Gagal');
      } catch (_ignored) { }
    }
    return { success: false, message: msg };
  }
}
function daftarVoucherAdmin(tok, opts) {
  try {
    try {
      cekIzin(tok, 'kelola_voucher');
    } catch (eAuth) {
      var sesiPartial = ambilSesi(tok);
      logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
        'Operasi: daftarVoucherAdmin | alasan: ' +
        (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
      return { success: false, message: eAuth.message };
    }
    opts = opts || {};
    var fStatus = String(opts.status == null ? '' : opts.status).trim();
    var fIdAng = String(opts.id_anggota == null ? '' : opts.id_anggota).trim();
    var fJenis = String(opts.jenis_voucher == null ? '' : opts.jenis_voucher).trim();
    var fSumber = String(opts.sumber_penerbitan == null ? '' : opts.sumber_penerbitan).trim();
    var fSumberIsProgramPrefix =
      fSumber !== '' && fSumber.indexOf('PROGRAM:') === 0;
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var programLookup = {};
    var sPv = null;
    try {
      sPv = ss.getSheetByName('Program_Voucher');
    } catch (_eSheetPv) {
      sPv = null;
    }
    if (sPv) {
      try {
        if (sPv.getLastRow() >= 2) {
          var rowsPv = sheetToObjects(sPv);
          for (var ip = 0; ip < rowsPv.length; ip++) {
            var idP = String(rowsPv[ip]['ID_Program'] == null ? '' : rowsPv[ip]['ID_Program']).trim();
            var namaP = String(rowsPv[ip]['Nama_Program'] == null ? '' : rowsPv[ip]['Nama_Program']).trim();
            if (idP) programLookup[idP] = namaP;
          }
        }
      } catch (_ePv) {
        programLookup = null;
      }
    }
    var sVc;
    try {
      sVc = ss.getSheetByName('Voucher');
    } catch (_eSheetVc) {
      return { success: false, message: 'Gagal mengambil data voucher.' };
    }
    if (!sVc) return { success: false, message: 'Gagal mengambil data voucher.' };
    if (sVc.getLastRow() <= 1) {
      return { success: true, data: [] };
    }
    var rowsVc;
    try {
      rowsVc = sheetToObjects(sVc).filter(function (r) { return r['Kode_Voucher']; });
    } catch (_eVc) {
      return { success: false, message: 'Gagal mengambil data voucher.' };
    }
    var nowMs = new Date().getTime();
    var items = [];
    for (var i = 0; i < rowsVc.length; i++) {
      var r = rowsVc[i];
      var statusPersist = String(r['Status'] == null ? '' : r['Status']).trim();
      var expDt = parseTanggalVoucher_(r['Tgl_Expired']);
      var statusRuntime = statusPersist;
      if (statusPersist === 'Aktif' && expDt && expDt.getTime() < nowMs) {
        statusRuntime = 'Kedaluwarsa';
      }
      var sumberPenerbitan =
        String(r['Sumber_Penerbitan'] == null ? '' : r['Sumber_Penerbitan']).trim();
      if (fIdAng !== '') {
        var idA = String(r['ID_Anggota'] == null ? '' : r['ID_Anggota']).trim();
        if (idA !== fIdAng) continue;
      }
      if (fJenis !== '') {
        var tipe = String(r['Tipe'] == null ? '' : r['Tipe']).trim();
        if (tipe !== fJenis) continue;
      }
      if (fSumber !== '') {
        if (fSumberIsProgramPrefix) {
          if (sumberPenerbitan.indexOf(fSumber) !== 0) continue;
        } else {
          if (sumberPenerbitan !== fSumber) continue;
        }
      }
      if (fStatus !== '') {
        if (statusPersist !== fStatus && statusRuntime !== fStatus) continue;
      }
      var item = {
        kode: String(r['Kode_Voucher'] == null ? '' : r['Kode_Voucher']).trim().toUpperCase(),
        idAnggota: String(r['ID_Anggota'] == null ? '' : r['ID_Anggota']).trim(),
        namaAnggota: String(r['Nama_Anggota'] == null ? '' : r['Nama_Anggota']),
        tipe: String(r['Tipe'] == null ? '' : r['Tipe']).trim(),
        nilai: (function () { var n = Number(r['Nilai_Diskon']); return isFinite(n) ? n : 0; })(),
        poinDitukar: (function () { var n = Number(r['Poin_Ditukar']); return isFinite(n) ? n : 0; })(),
        status: statusPersist,
        statusRuntime: statusRuntime,
        tglDibuat: String(r['Tgl_Dibuat'] == null ? '' : r['Tgl_Dibuat']),
        tglExpired: String(r['Tgl_Expired'] == null ? '' : r['Tgl_Expired']),
        tglPakai: String(r['Tgl_Pakai'] == null ? '' : r['Tgl_Pakai']),
        idTrx: String(r['ID_Transaksi_Pakai'] == null ? '' : r['ID_Transaksi_Pakai']),
        keterangan: String(r['Keterangan'] == null ? '' : r['Keterangan']),
        syaratKetentuan: String(r['Syarat_Ketentuan'] == null ? '' : r['Syarat_Ketentuan']),
        sumberPenerbitan: sumberPenerbitan,
        sumberLabel: sumberLabel_(r, programLookup),
        bersama: isVoucherBersama_(r['Kuota_Total']),
        kuotaTotal: (function () { var n = Number(r['Kuota_Total']); return isFinite(n) ? n : 0; })(),
        kuotaPerAnggota: (function () { var n = Number(r['Kuota_Per_Anggota']); return isFinite(n) ? n : 0; })(),
        pemakaian: (function () { var n = Number(r['Pemakaian']); return isFinite(n) ? n : 0; })(),
        minBelanja: (function () { var n = Number(r['Min_Belanja']); return isFinite(n) ? n : 0; })(),
        kategoriBerlaku: String(r['Kategori_Berlaku'] == null ? 'SEMUA' : r['Kategori_Berlaku'])
      };
      items.push(item);
    }
    items.sort(function (a, b) {
      var da = parseTanggalVoucher_(a.tglDibuat);
      var db = parseTanggalVoucher_(b.tglDibuat);
      var ta = da ? da.getTime() : NaN;
      var tb = db ? db.getTime() : NaN;
      var aIsValid = !isNaN(ta);
      var bIsValid = !isNaN(tb);
      if (aIsValid && bIsValid) {
        if (tb !== ta) return tb - ta;
      } else if (aIsValid && !bIsValid) {
        return -1;
      } else if (!aIsValid && bIsValid) {
        return 1;
      } else {
        var sa = String(a.tglDibuat || '');
        var sb = String(b.tglDibuat || '');
        if (sb !== sa) return sb < sa ? -1 : 1;
      }
      var ka = String(a.kode || '').toUpperCase();
      var kb = String(b.kode || '').toUpperCase();
      if (ka < kb) return -1;
      if (ka > kb) return 1;
      return 0;
    });
    return { success: true, data: items };
  } catch (e) {
    var msg = (e && e.message) ? e.message : String(e);
    Logger.log('daftarVoucherAdmin: error tak-tertangani — ' + msg);
    return { success: false, message: 'Gagal mengambil data voucher.' };
  }
}
function updateVoucherManual(tok, kodeVoucher, patch) {
  var sesi = null;
  try {
    try {
      sesi = cekIzin(tok, 'kelola_voucher');
    } catch (eAuth) {
      var sesiPartial = ambilSesi(tok);
      logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
        'Operasi: updateVoucherManual | alasan: ' +
        (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
      return { success: false, message: eAuth.message };
    }
    var kodeIn = String(kodeVoucher == null ? '' : kodeVoucher).trim();
    if (kodeIn === '') {
      throw new Error('Kode voucher wajib diisi.');
    }
    var kodeUpper = kodeIn.toUpperCase();
    patch = patch || {};
    if (typeof patch !== 'object' || Array.isArray(patch)) {
      throw new Error('Patch tidak valid.');
    }
    var IMMUTABLE_KEYS = [
      'KODE_VOUCHER', 'ID_ANGGOTA', 'NAMA_ANGGOTA', 'TIPE', 'POIN_DITUKAR',
      'SUMBER_PENERBITAN', 'TGL_DIBUAT', 'ID_TRANSAKSI_PAKAI', 'TGL_PAKAI'
    ];
    for (var keyPatch in patch) {
      if (!Object.prototype.hasOwnProperty.call(patch, keyPatch)) continue;
      var keyUp = String(keyPatch).trim().toUpperCase();
      if (IMMUTABLE_KEYS.indexOf(keyUp) !== -1) {
        throw new Error('Field "' + keyPatch + '" tidak dapat diubah.');
      }
    }
    var hasNilai = Object.prototype.hasOwnProperty.call(patch, 'nilai_diskon');
    var hasMasa = Object.prototype.hasOwnProperty.call(patch, 'masa_berlaku_hari');
    var hasTglExp = Object.prototype.hasOwnProperty.call(patch, 'tgl_expired');
    var hasSyarat = Object.prototype.hasOwnProperty.call(patch, 'syarat_ketentuan');
    var hasKet = Object.prototype.hasOwnProperty.call(patch, 'keterangan');
    var hasMinBelanja = Object.prototype.hasOwnProperty.call(patch, 'min_belanja');
    var hasKatBerlaku = Object.prototype.hasOwnProperty.call(patch, 'kategori_berlaku');
    if (!hasNilai && !hasMasa && !hasTglExp && !hasSyarat && !hasKet && !hasMinBelanja && !hasKatBerlaku) {
      throw new Error('Tidak ada field yang akan diperbarui.');
    }
    validasiFieldVoucher_({
      jenis_voucher: 'DISKON',
      nilai_diskon: hasNilai ? patch.nilai_diskon : 1,
      masa_berlaku_hari: hasMasa ? patch.masa_berlaku_hari : 1,
      syarat_ketentuan: hasSyarat ? patch.syarat_ketentuan : '',
      keterangan: hasKet ? patch.keterangan : ''
    });
    var tglExpiredPatchDate = null;
    if (hasTglExp) {
      try {
        tglExpiredPatchDate = parseTglIso_(patch.tgl_expired);
      } catch (eTglExp) {
        throw new Error('Tanggal expired tidak valid (harus dd/MM/yyyy).');
      }
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hasil = withLock_(function () {
      var sVc = ss.getSheetByName('Voucher');
      if (!sVc) {
        throw new Error('Sheet Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
      }
      if (sVc.getLastRow() < 2) {
        throw new Error('Voucher "' + kodeIn + '" tidak ditemukan.');
      }
      var lastCol = sVc.getLastColumn();
      var raw = sVc.getRange(1, 1, sVc.getLastRow(), lastCol).getValues();
      var H = raw[0].map(function (h) { return String(h).trim(); });
      var iKode = H.indexOf('Kode_Voucher');
      var iIdAng = H.indexOf('ID_Anggota');
      var iNamaAng = H.indexOf('Nama_Anggota');
      var iTipe = H.indexOf('Tipe');
      var iNilai = H.indexOf('Nilai_Diskon');
      var iStatus = H.indexOf('Status');
      var iTgDib = H.indexOf('Tgl_Dibuat');
      var iTgExp = H.indexOf('Tgl_Expired');
      var iKet = H.indexOf('Keterangan');
      var iSyarat = H.indexOf('Syarat_Ketentuan');
      if (iKode === -1 || iStatus === -1 || iTgDib === -1 || iTgExp === -1) {
        throw new Error('Header sheet Voucher tidak lengkap.');
      }
      var rowIdxAbs = -1;
      var rowData = null;
      for (var r = 1; r < raw.length; r++) {
        var kodeRow = String(raw[r][iKode] == null ? '' : raw[r][iKode]).trim().toUpperCase();
        if (kodeRow === kodeUpper) {
          rowIdxAbs = r + 1;
          rowData = raw[r];
          break;
        }
      }
      if (rowIdxAbs === -1) {
        throw new Error('Voucher "' + kodeIn + '" tidak ditemukan.');
      }
      var statusNow = String(rowData[iStatus] == null ? '' : rowData[iStatus]).trim();
      if (statusNow !== 'Aktif') {
        throw new Error('Voucher dengan status ' + statusNow +
          ' tidak dapat diperbarui.');
      }
      var nilaiBefore = (iNilai !== -1) ? rowData[iNilai] : '';
      var ketBefore = (iKet !== -1)
        ? String(rowData[iKet] == null ? '' : rowData[iKet]) : '';
      var syaratBefore = (iSyarat !== -1)
        ? String(rowData[iSyarat] == null ? '' : rowData[iSyarat]) : '';
      var tglExpBeforeStr = String(rowData[iTgExp] == null ? '' : rowData[iTgExp]);
      var tglDibuatStr = String(rowData[iTgDib] == null ? '' : rowData[iTgDib]);
      var tglDibuatDate = parseTanggalVoucher_(tglDibuatStr);
      if (!tglDibuatDate || isNaN(tglDibuatDate.getTime())) {
        throw new Error('Tgl_Dibuat voucher tidak dapat di-parse.');
      }
      var tglExpAfterDate = null;
      var tglExpAfterStr = null;
      var willUpdateTglExp = false;
      if (hasTglExp) {
        var todayMs;
        try {
          todayMs = parseTglIso_(formatTglIso_(new Date())).getTime();
        } catch (_eToday) {
          todayMs = (new Date()).getTime();
        }
        var patchMs = tglExpiredPatchDate.getTime();
        if (patchMs < todayMs) {
          throw new Error('Tanggal expired baru harus lebih besar atau sama dengan tanggal hari ini.');
        }
        var maxMs = tglDibuatDate.getTime() + 3650 * 86400000;
        if (patchMs > maxMs) {
          throw new Error('Tanggal expired baru paling jauh 3650 hari setelah Tgl_Dibuat voucher.');
        }
        tglExpAfterDate = tglExpiredPatchDate;
        tglExpAfterStr = formatTanggal(tglExpiredPatchDate, false, true);
        willUpdateTglExp = true;
      } else if (hasMasa) {
        var masa = Number(patch.masa_berlaku_hari);
        var newExp = new Date(tglDibuatDate.getTime() + masa * 86400000);
        tglExpAfterDate = newExp;
        tglExpAfterStr = formatTanggal(newExp, false, true);
        willUpdateTglExp = true;
      }
      var fieldDiubah = [];
      if (hasNilai) {
        var nilaiAfter = Number(patch.nilai_diskon);
        if (iNilai === -1) {
          throw new Error('Kolom Nilai_Diskon tidak ditemukan.');
        }
        sVc.getRange(rowIdxAbs, iNilai + 1).setValue(nilaiAfter);
        fieldDiubah.push({
          nama: 'Nilai_Diskon',
          sebelum: (function () { var n = Number(nilaiBefore); return isFinite(n) ? n : nilaiBefore; })(),
          sesudah: nilaiAfter
        });
      }
      if (willUpdateTglExp) {
        sVc.getRange(rowIdxAbs, iTgExp + 1).setValue(tglExpAfterStr);
        fieldDiubah.push({
          nama: 'Tgl_Expired',
          sebelum: tglExpBeforeStr,
          sesudah: tglExpAfterStr
        });
      }
      if (hasSyarat) {
        if (iSyarat === -1) {
          throw new Error('Kolom Syarat_Ketentuan tidak ditemukan.');
        }
        var syaratAfter = (patch.syarat_ketentuan == null)
          ? '' : String(patch.syarat_ketentuan);
        sVc.getRange(rowIdxAbs, iSyarat + 1).setValue(syaratAfter);
        fieldDiubah.push({
          nama: 'Syarat_Ketentuan',
          sebelum: syaratBefore,
          sesudah: syaratAfter
        });
      }
      if (hasKet) {
        if (iKet === -1) {
          throw new Error('Kolom Keterangan tidak ditemukan.');
        }
        var ketAfter = (patch.keterangan == null)
          ? '' : String(patch.keterangan);
        sVc.getRange(rowIdxAbs, iKet + 1).setValue(ketAfter);
        fieldDiubah.push({
          nama: 'Keterangan',
          sebelum: ketBefore,
          sesudah: ketAfter
        });
      }
      if (hasMinBelanja) {
        var iMb = H.indexOf('Min_Belanja');
        if (iMb === -1) throw new Error('Kolom Min_Belanja tidak ditemukan. Jalankan setupMigrasiVoucher_().');
        var mbAfter = _validasiMinBelanjaPayload_(patch.min_belanja);
        var mbBefore = (rowData[iMb] != null) ? Number(rowData[iMb]) || 0 : 0;
        sVc.getRange(rowIdxAbs, iMb + 1).setValue(mbAfter);
        fieldDiubah.push({ nama: 'Min_Belanja', sebelum: mbBefore, sesudah: mbAfter });
      }
      if (hasKatBerlaku) {
        var iKb = H.indexOf('Kategori_Berlaku');
        if (iKb === -1) throw new Error('Kolom Kategori_Berlaku tidak ditemukan. Jalankan setupMigrasiVoucher_().');
        var kbAfter = _validasiKategoriBerlakuPayload_(patch.kategori_berlaku);
        var kbBefore = String(rowData[iKb] == null ? 'SEMUA' : rowData[iKb]);
        sVc.getRange(rowIdxAbs, iKb + 1).setValue(kbAfter);
        fieldDiubah.push({ nama: 'Kategori_Berlaku', sebelum: kbBefore, sesudah: kbAfter });
      }
      var idAnggotaRow = (iIdAng !== -1)
        ? String(rowData[iIdAng] == null ? '' : rowData[iIdAng]).trim() : '';
      return {
        kode: kodeUpper,
        idAnggota: idAnggotaRow,
        fieldDiubah: fieldDiubah,
        nilaiDiskon: hasNilai ? Number(patch.nilai_diskon) : null,
        tglExpired: willUpdateTglExp ? tglExpAfterStr : null
      };
    }, 10000);
    try {
      var detailJson = JSON.stringify({
        Kode_Voucher: hasil.kode,
        ID_Anggota: hasil.idAnggota,
        fieldDiubah: hasil.fieldDiubah
      });
      logAktivitas_(sesi, 'EDIT', 'Voucher', detailJson, 'Sukses');
    } catch (exLog) {
      Logger.log('updateVoucherManual: logAktivitas_ gagal — ' +
        (exLog && exLog.message ? exLog.message : exLog));
    }
    return {
      success: true,
      data: {
        kode: hasil.kode,
        fieldDiubah: hasil.fieldDiubah,
        nilaiDiskon: hasil.nilaiDiskon,
        tglExpired: hasil.tglExpired
      }
    };
  } catch (e) {
    var msg = (e && e.message) ? e.message : String(e);
    if (sesi) {
      try {
        logAktivitas_(sesi, 'EDIT', 'Voucher',
          'Gagal update voucher manual: ' + msg, 'Gagal');
      } catch (_ignored) { }
    }
    return { success: false, message: msg };
  }
}
function batalkanVoucher(tok, kodeVoucher, alasan) {
  var sesi = null;
  try {
    try {
      sesi = cekIzin(tok, 'kelola_voucher');
    } catch (eAuth) {
      var sesiPartial = ambilSesi(tok);
      logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
        'Operasi: batalkanVoucher | alasan: ' +
        (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
      return { success: false, message: eAuth.message };
    }
    var kodeIn = String(kodeVoucher == null ? '' : kodeVoucher).trim();
    if (kodeIn === '') {
      throw new Error('Kode voucher wajib diisi.');
    }
    var kodeUpper = kodeIn.toUpperCase();
    var alasanIn = (alasan == null) ? '' : String(alasan);
    var alasanTrim = alasanIn.trim();
    if (alasanTrim.length === 0) {
      throw new Error('Alasan pembatalan wajib diisi.');
    }
    if (alasanTrim.length > 500) {
      throw new Error('Alasan pembatalan maksimal 500 karakter.');
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hasil = withLock_(function () {
      var sVc = ss.getSheetByName('Voucher');
      if (!sVc) {
        throw new Error('Sheet Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
      }
      if (sVc.getLastRow() < 2) {
        throw new Error('Voucher "' + kodeIn + '" tidak ditemukan.');
      }
      var lastCol = sVc.getLastColumn();
      var raw = sVc.getRange(1, 1, sVc.getLastRow(), lastCol).getValues();
      var H = raw[0].map(function (h) { return String(h).trim(); });
      var iKode = H.indexOf('Kode_Voucher');
      var iIdAng = H.indexOf('ID_Anggota');
      var iNamaAng = H.indexOf('Nama_Anggota');
      var iTipe = H.indexOf('Tipe');
      var iNilai = H.indexOf('Nilai_Diskon');
      var iStatus = H.indexOf('Status');
      var iIdTrx = H.indexOf('ID_Transaksi_Pakai');
      var iTglPk = H.indexOf('Tgl_Pakai');
      var iKet = H.indexOf('Keterangan');
      // FIX #13: tambahkan lookup kolom Pemakaian dan Kuota_Total agar bisa
      // di-reset ke 0 saat voucher Bersama dibatalkan
      var iPm = H.indexOf('Pemakaian');
      var iKT = H.indexOf('Kuota_Total');
      if (iKode === -1 || iStatus === -1 || iKet === -1 ||
        iIdTrx === -1 || iTglPk === -1) {
        throw new Error('Header sheet Voucher tidak lengkap.');
      }
      var rowIdxAbs = -1;
      var rowData = null;
      for (var r = 1; r < raw.length; r++) {
        var kodeRow = String(raw[r][iKode] == null ? '' : raw[r][iKode]).trim().toUpperCase();
        if (kodeRow === kodeUpper) {
          rowIdxAbs = r + 1;
          rowData = raw[r];
          break;
        }
      }
      if (rowIdxAbs === -1) {
        throw new Error('Voucher "' + kodeIn + '" tidak ditemukan.');
      }
      var statusNow = String(rowData[iStatus] == null ? '' : rowData[iStatus]).trim();
      if (statusNow === 'Terpakai') {
        throw new Error('Voucher yang sudah dipakai tidak dapat dibatalkan.');
      }
      if (statusNow !== 'Aktif') {
        throw new Error('Voucher dengan status ' + statusNow +
          ' tidak dapat dibatalkan.');
      }
      var idAnggotaRow = (iIdAng !== -1)
        ? String(rowData[iIdAng] == null ? '' : rowData[iIdAng]).trim() : '';
      var namaAnggotaRow = (iNamaAng !== -1)
        ? String(rowData[iNamaAng] == null ? '' : rowData[iNamaAng]).trim() : '';
      var tipeRow = (iTipe !== -1)
        ? String(rowData[iTipe] == null ? '' : rowData[iTipe]).trim() : '';
      var nilaiRow = (iNilai !== -1)
        ? Number(rowData[iNilai]) : 0;
      var ketBefore = String(rowData[iKet] == null ? '' : rowData[iKet]);
      var ketAfter = (ketBefore === '')
        ? ('Dibatalkan: ' + alasanTrim)
        : (ketBefore + ' | Dibatalkan: ' + alasanTrim);
      sVc.getRange(rowIdxAbs, iStatus + 1).setValue('Dibatalkan');
      sVc.getRange(rowIdxAbs, iIdTrx + 1).setValue('');
      sVc.getRange(rowIdxAbs, iTglPk + 1).setValue('');
      sVc.getRange(rowIdxAbs, iKet + 1).setValue(ketAfter);
      // FIX #13: reset Pemakaian ke 0 untuk voucher Bersama agar laporan
      // analitik berbasis kolom ini tetap akurat setelah pembatalan
      var kuotaTotalRow = (iKT !== -1) ? Number(rowData[iKT]) : 0;
      if (isVoucherBersama_(kuotaTotalRow) && iPm !== -1) {
        sVc.getRange(rowIdxAbs, iPm + 1).setValue(0);
      }
      return {
        kode: kodeUpper,
        idAnggota: idAnggotaRow,
        namaAnggota: namaAnggotaRow,
        tipe: tipeRow,
        nilai: isFinite(nilaiRow) ? nilaiRow : 0,
        statusBefore: statusNow,
        ketBefore: ketBefore,
        ketAfter: ketAfter
      };
    }, 10000);
    try {
      var detailJson = JSON.stringify({
        Kode_Voucher: hasil.kode,
        ID_Anggota: hasil.idAnggota,
        alasan: alasanTrim
      });
      logAktivitas_(sesi, 'BATAL', 'Voucher', detailJson, 'Sukses');
    } catch (exLog) {
      Logger.log('batalkanVoucher: logAktivitas_ gagal — ' +
        (exLog && exLog.message ? exLog.message : exLog));
    }
    try {
      if (hasil.idAnggota) {
        var pesanNotif = 'Voucher ' + hasil.kode +
          ' Anda telah dibatalkan oleh Admin. Alasan: ' + alasanTrim +
          '. Mohon maaf atas ketidaknyamanannya.';
        tambahNotifikasiInternal_(ss, hasil.idAnggota,
          '⚠️ Voucher Dibatalkan', pesanNotif, 'INFO');
      }
    } catch (exNotif) {
      Logger.log('batalkanVoucher: notifikasi gagal — ' +
        (exNotif && exNotif.message ? exNotif.message : exNotif));
    }
    return {
      success: true,
      data: {
        kode: hasil.kode,
        status: 'Dibatalkan'
      }
    };
  } catch (e) {
    var msg = (e && e.message) ? e.message : String(e);
    if (sesi) {
      try {
        logAktivitas_(sesi, 'BATAL', 'Voucher',
          'Gagal batalkan voucher: ' + msg, 'Gagal');
      } catch (_ignored) { }
    }
    return { success: false, message: msg };
  }
}
function hapusVoucher(tok, kodeVoucher) {
  var sesi = null;
  try {
    try {
      sesi = cekIzin(tok, 'kelola_voucher');
    } catch (eAuth) {
      var sesiPartial = ambilSesi(tok);
      logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
        'Operasi: hapusVoucher | alasan: ' +
        (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
      return { success: false, message: eAuth.message };
    }
    var kodeIn = String(kodeVoucher == null ? '' : kodeVoucher).trim();
    if (kodeIn === '') {
      throw new Error('Kode voucher wajib diisi.');
    }
    var kodeUpper = kodeIn.toUpperCase();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hasil = withLock_(function () {
      var sVc = ss.getSheetByName('Voucher');
      if (!sVc) {
        throw new Error('Sheet Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
      }
      if (sVc.getLastRow() < 2) {
        throw new Error('Voucher "' + kodeIn + '" tidak ditemukan.');
      }
      var lastCol = sVc.getLastColumn();
      var raw = sVc.getRange(1, 1, sVc.getLastRow(), lastCol).getValues();
      var H = raw[0].map(function (h) { return String(h).trim(); });
      var iKode = H.indexOf('Kode_Voucher');
      var iIdAng = H.indexOf('ID_Anggota');
      var iStatus = H.indexOf('Status');
      var iSumber = H.indexOf('Sumber_Penerbitan');
      if (iKode === -1 || iStatus === -1) {
        throw new Error('Header sheet Voucher tidak lengkap.');
      }
      var rowIdxAbs = -1;
      var rowData = null;
      for (var r = 1; r < raw.length; r++) {
        var kodeRow = String(raw[r][iKode] == null ? '' : raw[r][iKode]).trim().toUpperCase();
        if (kodeRow === kodeUpper) {
          rowIdxAbs = r + 1;
          rowData = raw[r];
          break;
        }
      }
      if (rowIdxAbs === -1) {
        throw new Error('Voucher "' + kodeIn + '" tidak ditemukan.');
      }
      var statusNow = String(rowData[iStatus] == null ? '' : rowData[iStatus]).trim();
      var sumberNow = (iSumber !== -1)
        ? String(rowData[iSumber] == null ? '' : rowData[iSumber]).trim() : '';
      var idAnggotaRow = (iIdAng !== -1)
        ? String(rowData[iIdAng] == null ? '' : rowData[iIdAng]).trim() : '';
      if (statusNow === 'Terpakai' || sumberNow === 'PENUKARAN_POIN') {
        throw new Error(
          'Voucher yang sudah dipakai atau berasal dari penukaran poin ' +
          'tidak dapat dihapus permanen. Gunakan operasi pembatalan ' +
          'jika status masih Aktif.');
      }
      if (statusNow !== 'Aktif' && statusNow !== 'Kedaluwarsa' &&
        statusNow !== 'Dibatalkan') {
        throw new Error('Voucher dengan status ' + statusNow +
          ' tidak dapat dihapus.');
      }
      sVc.deleteRow(rowIdxAbs);
      return {
        kode: kodeUpper,
        idAnggota: idAnggotaRow,
        statusSebelum: statusNow,
        sumber: sumberNow
      };
    }, 10000);
    try {
      var detailJson = JSON.stringify({
        Kode_Voucher: hasil.kode,
        ID_Anggota: hasil.idAnggota,
        Status_sebelum: hasil.statusSebelum,
        Sumber_Penerbitan: hasil.sumber
      });
      logAktivitas_(sesi, 'HAPUS', 'Voucher', detailJson, 'Sukses');
    } catch (exLog) {
      Logger.log('hapusVoucher: logAktivitas_ gagal — ' +
        (exLog && exLog.message ? exLog.message : exLog));
    }
    return {
      success: true,
      data: {
        kode: hasil.kode
      }
    };
  } catch (e) {
    var msg = (e && e.message) ? e.message : String(e);
    if (sesi) {
      try {
        logAktivitas_(sesi, 'HAPUS', 'Voucher',
          'Gagal hapus voucher: ' + msg, 'Gagal');
      } catch (_ignored) { }
    }
    return { success: false, message: msg };
  }
}
// Shared status/expiry/quota/ownership validation block, byte-identical in
// validasiVoucher_ and pakaiVoucherAngsuran_. It runs AFTER each caller's
// (divergent) Tipe check, so error order is preserved. Performs the same
// side effects (status writes) and throws the same messages in the same order,
// and returns the computed {kuotaTotal, kuotaPerAng, pemakaian, bersama} the
// callers need for their (divergent) return objects. `idx` carries the column
// indices each caller already computed identically.
function _validasiKuotaKepemilikanVoucher_(ss, sVc, data, rowIdx, idx, kode, idAnggota) {
  var status = String(data[idx.iSt]).trim();
  if (status !== 'Aktif') {
    if (status === 'Terpakai') throw new Error('Voucher sudah pernah digunakan.');
    if (status === 'Kedaluwarsa') throw new Error('Voucher sudah kedaluwarsa.');
    throw new Error('Voucher tidak aktif (' + status + ').');
  }
  var expDate = parseTanggalVoucher_(data[idx.iEx]);
  if (expDate && expDate.getTime() < new Date().getTime()) {
    sVc.getRange(rowIdx, idx.iSt + 1).setValue('Kedaluwarsa');
    throw new Error('Voucher sudah kedaluwarsa pada ' + String(data[idx.iEx]) + '.');
  }
  var kuotaTotal = (idx.iKT !== -1) ? Number(data[idx.iKT]) : 0;
  var kuotaPerAng = (idx.iKpa !== -1) ? Number(data[idx.iKpa]) : 1;
  var pemakaian = (idx.iPm !== -1) ? Number(data[idx.iPm]) : 0;
  if (!isFinite(kuotaTotal)) kuotaTotal = 0;
  if (!isFinite(kuotaPerAng)) kuotaPerAng = 1;
  if (!isFinite(pemakaian)) pemakaian = 0;
  var bersama = isVoucherBersama_(kuotaTotal);
  if (bersama) {
    if (kuotaTotal > 0 && pemakaian >= kuotaTotal) {
      sVc.getRange(rowIdx, idx.iSt + 1).setValue('Terpakai');
      throw new Error('Kuota voucher sudah habis (' + pemakaian + '/' + kuotaTotal + ').');
    }
    if (idAnggota && kuotaPerAng >= 1) {
      var sudahPakai = hitungPemakaianVoucherAnggota_(ss, kode, idAnggota);
      if (sudahPakai >= kuotaPerAng) {
        throw new Error('Anda sudah mencapai batas pemakaian voucher ini (' +
          sudahPakai + '/' + kuotaPerAng + ').');
      }
    }
  } else {
    if (idAnggota && String(data[idx.iIA]).trim() !== idAnggota) {
      throw new Error('Voucher ini bukan milik Anda.');
    }
  }
  return {
    kuotaTotal: kuotaTotal,
    kuotaPerAng: kuotaPerAng,
    pemakaian: pemakaian,
    bersama: bersama
  };
}
function validasiVoucher_(ss, kode, idAnggota, totalTrx) {
  kode = String(kode || '').trim().toUpperCase();
  idAnggota = String(idAnggota || '').trim();
  totalTrx = Number(totalTrx) || 0;
  if (!kode) throw new Error('Kode voucher wajib diisi.');
  var sVc = ss.getSheetByName('Voucher');
  if (!sVc) throw new Error('Sheet Voucher belum ada. Jalankan setupFase3().');
  if (sVc.getLastRow() <= 1) throw new Error('Voucher tidak ditemukan.');
  var raw = sVc.getDataRange().getValues();
  var H = raw[0];
  var iKd = H.indexOf('Kode_Voucher'),
    iIA = H.indexOf('ID_Anggota'),
    iTp = H.indexOf('Tipe'),
    iNi = H.indexOf('Nilai_Diskon'),
    iSt = H.indexOf('Status'),
    iEx = H.indexOf('Tgl_Expired'),
    iKT = H.indexOf('Kuota_Total'),
    iKpa = H.indexOf('Kuota_Per_Anggota'),
    iPm = H.indexOf('Pemakaian');
  var rowIdx = -1;
  var data = null;
  for (var r = 1; r < raw.length; r++) {
    if (String(raw[r][iKd]).trim().toUpperCase() === kode) { rowIdx = r + 1; data = raw[r]; break; }
  }
  if (rowIdx === -1) throw new Error('Voucher "' + kode + '" tidak ditemukan.');
  if (String(data[iTp]).trim() !== 'DISKON') {
    throw new Error('Tipe voucher ini tidak dapat digunakan saat checkout.');
  }
  var infoKuota = _validasiKuotaKepemilikanVoucher_(ss, sVc, data, rowIdx, {
    iSt: iSt, iEx: iEx, iKT: iKT, iKpa: iKpa, iPm: iPm, iIA: iIA
  }, kode, idAnggota);
  var kuotaTotal = infoKuota.kuotaTotal;
  var kuotaPerAng = infoKuota.kuotaPerAng;
  var pemakaian = infoKuota.pemakaian;
  var bersama = infoKuota.bersama;
  var nilai = Number(data[iNi]) || 0;
  var diskon = totalTrx > 0 ? Math.min(nilai, totalTrx) : nilai;
  return {
    kode: String(data[iKd]).trim().toUpperCase(),
    tipe: 'DISKON',
    nilai: nilai,
    diskon: diskon,
    rowIdx: rowIdx,
    expired: String(data[iEx] || ''),
    bersama: bersama,
    kuotaTotal: kuotaTotal,
    pemakaian: pemakaian,
    kuotaPerAng: kuotaPerAng
  };
}
// Shared core for markVoucherDipakai_ / markVoucherAngsuranTerpakai_.
// The two public-internal helpers were byte-identical except for the name of
// the 3rd positional argument (ID transaksi vs ID angsuran), which is written
// to the ID_Transaksi_Pakai column and passed to _catatPemakaianVoucher_.
// idRef is that 3rd positional value; behavior is identical for both callers.
function _markVoucherTerpakaiCore_(ss, kode, idRef, idAnggota) {
  var sVc = ss.getSheetByName('Voucher');
  if (!sVc) return;
  var raw = sVc.getDataRange().getValues();
  var H = raw[0];
  var iKd = H.indexOf('Kode_Voucher'),
    iSt = H.indexOf('Status'),
    iIT = H.indexOf('ID_Transaksi_Pakai'),
    iTP = H.indexOf('Tgl_Pakai'),
    iKT = H.indexOf('Kuota_Total'),
    iPm = H.indexOf('Pemakaian');
  var target = String(kode || '').trim().toUpperCase();
  for (var r = 1; r < raw.length; r++) {
    if (String(raw[r][iKd]).trim().toUpperCase() !== target) continue;
    var rowIdxAbs = r + 1;
    var kuotaTotal = (iKT !== -1) ? Number(raw[r][iKT]) : 0;
    if (!isFinite(kuotaTotal)) kuotaTotal = 0;
    var bersama = isVoucherBersama_(kuotaTotal);
    if (bersama) {
      var pakai = (iPm !== -1) ? Number(raw[r][iPm]) : 0;
      if (!isFinite(pakai)) pakai = 0;
      var pakaiBaru = pakai + 1;
      if (iPm !== -1) sVc.getRange(rowIdxAbs, iPm + 1).setValue(pakaiBaru);
      if (kuotaTotal > 0 && pakaiBaru >= kuotaTotal) {
        sVc.getRange(rowIdxAbs, iSt + 1).setValue('Terpakai');
      }
      _catatPemakaianVoucher_(ss, target, idAnggota || '', idRef || '');
    } else {
      sVc.getRange(rowIdxAbs, iSt + 1).setValue('Terpakai');
      sVc.getRange(rowIdxAbs, iIT + 1).setValue(idRef || '');
      sVc.getRange(rowIdxAbs, iTP + 1).setValue(formatTanggal(new Date(), false, true));
    }
    return;
  }
}
function markVoucherDipakai_(ss, kode, idTransaksi, idAnggota) {
  return _markVoucherTerpakaiCore_(ss, kode, idTransaksi, idAnggota);
}
function validasiVoucher(tok, kode, itemsAtauTotal) {
  try {
    var sesi = cekAuth(tok);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!Array.isArray(itemsAtauTotal)) {
      var totalTrx = Number(itemsAtauTotal);
      if (!isFinite(totalTrx)) totalTrx = 0;
      var info = validasiVoucher_(ss, kode, sesi.id, totalTrx);
      return {
        success: true,
        data: {
          kode: info.kode, nilai: info.nilai, diskon: info.diskon, expired: info.expired
        }
      };
    }
    var cekFormat = cekFormatKodeVoucher_(kode);
    if (!cekFormat.valid) {
      return {
        success: false,
        message: cekFormat.message,
        kode_error: cekFormat.kode_error
      };
    }
    var info2 = validasiVoucher_(ss, kode, sesi.id, 0);
    var sVc = ss.getSheetByName('Voucher');
    var rawVc = sVc.getDataRange().getValues();
    var headerVc = rawVc[0] || [];
    var idxMb = headerVc.indexOf('Min_Belanja');
    var idxKb = headerVc.indexOf('Kategori_Berlaku');
    var rowVc = rawVc[info2.rowIdx - 1] || [];
    var rawMinBelanja = (idxMb !== -1) ? rowVc[idxMb] : 0;
    var rawKategoriBerlaku = (idxKb !== -1) ? rowVc[idxKb] : 'SEMUA';
    var minBelanja = parseMinBelanja_(rawMinBelanja, info2.kode);
    var kategoriBerlaku = parseKategoriBerlaku_(rawKategoriBerlaku, info2.kode);
    var sheetProduk = ss.getSheetByName('Produk');
    var subtotalBerlaku = hitungSubtotalBerlaku_(itemsAtauTotal, kategoriBerlaku, sheetProduk);
    var subtotalKeseluruhan = 0;
    for (var i = 0; i < itemsAtauTotal.length; i++) {
      var subItem = Number((itemsAtauTotal[i] || {}).subtotal);
      if (isFinite(subItem) && subItem > 0) subtotalKeseluruhan += subItem;
    }
    var subtotalTidakBerlaku = subtotalKeseluruhan - subtotalBerlaku;
    if (subtotalTidakBerlaku < 0) subtotalTidakBerlaku = 0;
    var diskon;
    if (minBelanja === 0 && kategoriBerlaku === 'SEMUA') {
      var nilaiD = Number(info2.nilai);
      if (!isFinite(nilaiD) || nilaiD < 0) nilaiD = 0;
      diskon = Math.min(nilaiD, subtotalBerlaku);
    } else {
      var sheetKategori = ss.getSheetByName('Kategori');
      var namaKategori = resolveNamaKategori_(kategoriBerlaku, sheetKategori);
      var hasilSk = validasiSkVoucher_({
        voucher: { Nilai_Diskon: info2.nilai },
        subtotalBerlaku: subtotalBerlaku,
        kategoriBerlaku: kategoriBerlaku,
        minBelanja: minBelanja,
        namaKategori: namaKategori,
        modePreview: true
      });
      if (!hasilSk.sukses) {
        return {
          success: false,
          message: hasilSk.message,
          kode_error: hasilSk.kode_error
        };
      }
      diskon = hasilSk.diskon;
    }
    return {
      success: true,
      data: {
        kode: info2.kode,
        nilai: info2.nilai,
        diskon: diskon,
        subtotal_berlaku: subtotalBerlaku,
        subtotal_tidak_berlaku: subtotalTidakBerlaku
      }
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function validasiVoucherAngsuran(tok, kode, idAngsuran) {
  try {
    var sesi = cekAuth(tok);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var cekFormat = cekFormatKodeVoucher_(kode);
    if (!cekFormat.valid) {
      return {
        success: false,
        message: cekFormat.message,
        kode_error: cekFormat.kode_error
      };
    }
    var info = pakaiVoucherAngsuran_(ss, kode, sesi.id);
    var sVc = ss.getSheetByName('Voucher');
    var rawVc = sVc.getDataRange().getValues();
    var headerVc = rawVc[0] || [];
    var idxMb = headerVc.indexOf('Min_Belanja');
    var idxKb = headerVc.indexOf('Kategori_Berlaku');
    var rowVc = rawVc[info.rowIdx - 1] || [];
    var rawMinBelanja = (idxMb !== -1) ? rowVc[idxMb] : 0;
    var rawKategoriBerlaku = (idxKb !== -1) ? rowVc[idxKb] : 'SEMUA';
    var minBelanja = parseMinBelanja_(rawMinBelanja, info.kode);
    var kategoriBerlaku = parseKategoriBerlaku_(rawKategoriBerlaku, info.kode);
    var sheets = {
      angsuran: ss.getSheetByName('Angsuran'),
      cicilan: ss.getSheetByName('Cicilan'),
      produk: ss.getSheetByName('Produk')
    };
    var hitung = hitungSubtotalBerlakuAngsuran_(idAngsuran, kategoriBerlaku, sheets);
    var subtotalBerlaku = hitung.subtotalBerlaku;
    var jumlahTagihan = hitung.jumlahTagihan;
    if (hitung.idKategori === null && kategoriBerlaku !== 'SEMUA') {
      return {
        success: false,
        message: 'Kategori produk cicilan tidak dapat ditentukan.',
        kode_error: 'KATEGORI_TIDAK_BERLAKU'
      };
    }
    var diskon;
    if (minBelanja === 0 && kategoriBerlaku === 'SEMUA') {
      var nilaiD = Number(info.nilai);
      if (!isFinite(nilaiD) || nilaiD < 0) nilaiD = 0;
      diskon = Math.min(nilaiD, subtotalBerlaku);
    } else {
      var sheetKategori = ss.getSheetByName('Kategori');
      var namaKategori = resolveNamaKategori_(kategoriBerlaku, sheetKategori);
      var hasilSk = validasiSkVoucher_({
        voucher: { Nilai_Diskon: info.nilai },
        subtotalBerlaku: subtotalBerlaku,
        kategoriBerlaku: kategoriBerlaku,
        minBelanja: minBelanja,
        namaKategori: namaKategori,
        modePreview: true
      });
      if (!hasilSk.sukses) {
        return {
          success: false,
          message: hasilSk.message,
          kode_error: hasilSk.kode_error
        };
      }
      diskon = hasilSk.diskon;
    }
    return {
      success: true,
      data: {
        kode: info.kode,
        nilai: info.nilai,
        diskon: diskon,
        subtotal_berlaku: subtotalBerlaku,
        jumlah_tagihan: jumlahTagihan
      }
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
function getVoucherSaya(tok) {
  try {
    var sesi = cekAuth(tok);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sVc = ss.getSheetByName('Voucher');
    if (!sVc || sVc.getLastRow() <= 1) {
      return { success: true, data: { aktif: [], terpakai: [], kedaluwarsa: [] } };
    }
    var programLookup = {};
    var sPv = null;
    try { sPv = ss.getSheetByName('Program_Voucher'); }
    catch (_eSheetPv) { sPv = null; }
    if (sPv) {
      try {
        if (sPv.getLastRow() >= 2) {
          var rowsPv = sheetToObjects(sPv);
          for (var ip = 0; ip < rowsPv.length; ip++) {
            var idP = String(rowsPv[ip]['ID_Program'] == null ? '' : rowsPv[ip]['ID_Program']).trim();
            var namaP = String(rowsPv[ip]['Nama_Program'] == null ? '' : rowsPv[ip]['Nama_Program']).trim();
            if (idP) programLookup[idP] = namaP;
          }
        }
      } catch (_ePv) {
        programLookup = null;
      }
    }
    var now = new Date().getTime();
    var rowsAll = sheetToObjects(sVc).filter(function (r) { return !!r['Kode_Voucher']; });
    var rows = [];
    rowsAll.forEach(function (r) {
      var idA = String(r['ID_Anggota'] == null ? '' : r['ID_Anggota']).trim();
      var bersama = isVoucherBersama_(r['Kuota_Total']);
      if (bersama) {
        var kpa = Number(r['Kuota_Per_Anggota']);
        if (!isFinite(kpa) || kpa < 1) kpa = 1;
        var sudah = 0;
        try {
          sudah = hitungPemakaianVoucherAnggota_(ss, r['Kode_Voucher'], sesi.id);
        } catch (_eH) { sudah = 0; }
        if (sudah < kpa) rows.push(r);
      } else if (idA === sesi.id) {
        rows.push(r);
      }
    });
    var aktif = [], terpakai = [], kedaluwarsa = [];
    rows.forEach(function (r) {
      var status = String(r['Status'] || '').trim();
      var expDt = parseTanggalVoucher_(r['Tgl_Expired']);
      if (status === 'Aktif' && expDt && expDt.getTime() < now) status = 'Kedaluwarsa';
      var sumberPenerbitan =
        String(r['Sumber_Penerbitan'] == null ? '' : r['Sumber_Penerbitan']).trim();
      var sumberLabel;
      try { sumberLabel = sumberLabel_(r, programLookup); }
      catch (_eL) { sumberLabel = sumberPenerbitan || 'Pemberian Admin'; }
      var bersamaRow = isVoucherBersama_(r['Kuota_Total']);
      var kuotaTotalR = Number(r['Kuota_Total']); if (!isFinite(kuotaTotalR)) kuotaTotalR = 0;
      var pemakaianR = Number(r['Pemakaian']); if (!isFinite(pemakaianR)) pemakaianR = 0;
      var kuotaPerAR = Number(r['Kuota_Per_Anggota']); if (!isFinite(kuotaPerAR) || kuotaPerAR < 1) kuotaPerAR = 1;
      var sudahPakaiR = bersamaRow ? hitungPemakaianVoucherAnggota_(ss, r['Kode_Voucher'], sesi.id) : 0;
      var item = {
        kode: String(r['Kode_Voucher'] || '').toUpperCase(),
        tipe: String(r['Tipe'] || ''),
        nilai: Number(r['Nilai_Diskon']) || 0,
        poinDitukar: Number(r['Poin_Ditukar']) || 0,
        status: status,
        tglDibuat: String(r['Tgl_Dibuat'] || ''),
        tglExpired: String(r['Tgl_Expired'] || ''),
        tglPakai: String(r['Tgl_Pakai'] || ''),
        idTrx: String(r['ID_Transaksi_Pakai'] || ''),
        keterangan: String(r['Keterangan'] || ''),
        syaratKetentuan: String(r['Syarat_Ketentuan'] || ''),
        sumberPenerbitan: sumberPenerbitan,
        sumberLabel: sumberLabel,
        bersama: bersamaRow,
        kuotaTotal: bersamaRow ? kuotaTotalR : 0,
        pemakaian: bersamaRow ? pemakaianR : 0,
        kuotaPerAnggota: bersamaRow ? kuotaPerAR : 0,
        sisaKuotaSaya: bersamaRow ? Math.max(0, kuotaPerAR - sudahPakaiR) : 0
      };
      if (status === 'Aktif') aktif.push(item);
      else if (status === 'Terpakai') terpakai.push(item);
      else kedaluwarsa.push(item);
    });
    aktif.sort(function (a, b) { return String(b.tglDibuat).localeCompare(String(a.tglDibuat)); });
    terpakai.sort(function (a, b) { return String(b.tglPakai || b.tglDibuat).localeCompare(String(a.tglPakai || a.tglDibuat)); });
    kedaluwarsa.sort(function (a, b) { return String(b.tglDibuat).localeCompare(String(a.tglDibuat)); });
    return { success: true, data: { aktif: aktif, terpakai: terpakai, kedaluwarsa: kedaluwarsa } };
  } catch (e) { return { success: false, message: e.message }; }
}
function getVoucherAdmin(tok) {
  try {
    // FIX #1: gunakan cekIzin('kelola_voucher') agar konsisten dengan
    // daftarVoucherAdmin — hanya Super_Admin dan Admin yang bisa akses
    cekIzin(tok, 'kelola_voucher');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sVc = ss.getSheetByName('Voucher');
    if (!sVc || sVc.getLastRow() <= 1) return { success: true, data: [] };
    var now = new Date().getTime();
    var rows = sheetToObjects(sVc).filter(function (r) { return r['Kode_Voucher']; }).map(function (r) {
      var status = String(r['Status'] || '').trim();
      var expDt = parseTanggalVoucher_(r['Tgl_Expired']);
      if (status === 'Aktif' && expDt && expDt.getTime() < now) status = 'Kedaluwarsa';
      return {
        kode: String(r['Kode_Voucher'] || '').toUpperCase(),
        idAnggota: String(r['ID_Anggota'] || ''),
        namaAnggota: String(r['Nama_Anggota'] || ''),
        tipe: String(r['Tipe'] || ''),
        nilai: Number(r['Nilai_Diskon']) || 0,
        poinDitukar: Number(r['Poin_Ditukar']) || 0,
        status: status,
        tglDibuat: String(r['Tgl_Dibuat'] || ''),
        tglExpired: String(r['Tgl_Expired'] || ''),
        tglPakai: String(r['Tgl_Pakai'] || ''),
        idTrx: String(r['ID_Transaksi_Pakai'] || ''),
        minBelanja: r['Min_Belanja'] != null ? Number(r['Min_Belanja']) || 0 : 0,
        kategoriBerlaku: String(r['Kategori_Berlaku'] || 'SEMUA')
      };
    }).reverse();
    return { success: true, data: rows };
  } catch (e) { return { success: false, message: e.message }; }
}
function parseMinBelanja_(raw, kodeVoucher) {
  var n = Number(raw);
  if (Number.isFinite(n) && Number.isInteger(n) && n >= 0) {
    return n;
  }
  try {
    Logger.log(
      '[WARN] parseMinBelanja_: Voucher ' + kodeVoucher
      + ', nilai Min_Belanja tidak valid: ' + raw
    );
  } catch (_eLog) {
  }
  return 0;
}
function parseKategoriBerlaku_(raw, kodeVoucher) {
  var trimmed;
  try {
    trimmed = String(raw == null ? '' : raw).trim();
  } catch (_eStr) {
    trimmed = '';
  }
  if (trimmed === '' || trimmed.toUpperCase() === 'SEMUA') {
    return 'SEMUA';
  }
  var parsed;
  try {
    parsed = JSON.parse(trimmed);
  } catch (_eParse) {
    return _fallbackKategoriBerlaku_(kodeVoucher, raw);
  }
  if (!Array.isArray(parsed)) {
    return _fallbackKategoriBerlaku_(kodeVoucher, raw);
  }
  if (parsed.length < 1 || parsed.length > 50) {
    return _fallbackKategoriBerlaku_(kodeVoucher, raw);
  }
  for (var i = 0; i < parsed.length; i++) {
    if (typeof parsed[i] !== 'string') {
      return _fallbackKategoriBerlaku_(kodeVoucher, raw);
    }
  }
  return parsed;
}
function _fallbackKategoriBerlaku_(kodeVoucher, raw) {
  try {
    Logger.log(
      '[WARN] parseKategoriBerlaku_: Voucher ' + kodeVoucher
      + ', nilai Kategori_Berlaku tidak dapat di-parse: ' + raw
    );
  } catch (_eLog) {
  }
  return 'SEMUA';
}
function _validasiKategoriBerlakuPayload_(raw) {
  if (raw == null) return 'SEMUA';
  if (Array.isArray(raw)) {
    return _serialisasiKategoriBerlakuArray_(raw);
  }
  if (typeof raw === 'string') {
    var t = raw.trim();
    if (t === '') return 'SEMUA';
    if (t.toUpperCase() === 'SEMUA') return 'SEMUA';
    var parsed;
    try {
      parsed = JSON.parse(t);
    } catch (_eParse) {
      throw new Error(
        'Kategori_Berlaku harus "SEMUA" atau JSON array ID_Kategori (1-50 string).'
      );
    }
    if (!Array.isArray(parsed)) {
      throw new Error(
        'Kategori_Berlaku harus "SEMUA" atau JSON array ID_Kategori (1-50 string).'
      );
    }
    return _serialisasiKategoriBerlakuArray_(parsed);
  }
  throw new Error(
    'Kategori_Berlaku harus "SEMUA" atau JSON array ID_Kategori (1-50 string).'
  );
}
function _serialisasiKategoriBerlakuArray_(arr) {
  if (arr.length < 1 || arr.length > 50) {
    throw new Error(
      'Kategori_Berlaku harus berisi 1 sampai 50 ID_Kategori.'
    );
  }
  var seen = {};
  var bersih = [];
  for (var i = 0; i < arr.length; i++) {
    var el = arr[i];
    if (typeof el !== 'string') {
      throw new Error(
        'Kategori_Berlaku harus berisi ID_Kategori bertipe string.'
      );
    }
    var v = el.trim();
    if (v === '') {
      throw new Error(
        'Kategori_Berlaku tidak boleh berisi ID_Kategori kosong.'
      );
    }
    if (Object.prototype.hasOwnProperty.call(seen, v)) {
      throw new Error(
        'Kategori_Berlaku tidak boleh memuat ID_Kategori duplikat: ' + v + '.'
      );
    }
    seen[v] = true;
    bersih.push(v);
  }
  return JSON.stringify(bersih);
}
function _validasiMinBelanjaPayload_(raw) {
  if (raw == null || raw === '') return 0;
  var n = Number(raw);
  if (!isFinite(n) || Math.floor(n) !== n || n < 0 || n > 999999999) {
    throw new Error(
      'Min_Belanja harus bilangan bulat antara 0 sampai 999.999.999.'
    );
  }
  return n;
}
function resolveNamaKategori_(kategoriBerlaku, sheetKategori) {
  if (kategoriBerlaku === 'SEMUA' || !Array.isArray(kategoriBerlaku)) {
    return [];
  }
  if (!sheetKategori) {
    return [];
  }
  var map = {};
  try {
    var rows = sheetToObjects(sheetKategori);
    for (var i = 0; i < rows.length; i++) {
      var id = rows[i]['ID_Kategori'];
      if (id == null || id === '') continue;
      map[String(id)] = String(rows[i]['Nama'] == null ? '' : rows[i]['Nama']);
    }
  } catch (_eRead) {
    return [];
  }
  var hasil = [];
  for (var j = 0; j < kategoriBerlaku.length; j++) {
    var key = String(kategoriBerlaku[j]);
    if (Object.prototype.hasOwnProperty.call(map, key)) {
      hasil.push(map[key]);
    }
  }
  return hasil;
}
function bangunPesanMinBelanja_(kategoriBerlaku, minBelanja, subtotalBerlaku, namaKategori) {
  var rpMin = formatRupiahTitik_(minBelanja);
  var rpSub = formatRupiahTitik_(subtotalBerlaku);
  if (kategoriBerlaku === 'SEMUA') {
    return 'Minimal belanja untuk voucher ini adalah Rp ' + rpMin
      + ', saat ini Rp ' + rpSub + '.';
  }
  var daftar = (Array.isArray(namaKategori) ? namaKategori : []).join(', ');
  return 'Minimal belanja untuk kategori ' + daftar
    + ' adalah Rp ' + rpMin + ', saat ini Rp ' + rpSub + '.';
}
function bangunPesanKategoriTidakBerlaku_(namaKategori) {
  var daftar = (Array.isArray(namaKategori) ? namaKategori : []).join(', ');
  return 'Voucher ini hanya berlaku untuk kategori ' + daftar + '.';
}
function cekFormatKodeVoucher_(kodeVoucher) {
  if (typeof kodeVoucher === 'undefined' || kodeVoucher === null || kodeVoucher === '') {
    return { valid: true, kosong: true };
  }
  if (Array.isArray(kodeVoucher)) {
    return {
      valid: false,
      kode_error: 'VOUCHER_GANDA_TIDAK_DIIZINKAN',
      message: 'Hanya satu voucher yang dapat digunakan dalam satu transaksi.'
    };
  }
  if (typeof kodeVoucher === 'string' && kodeVoucher.indexOf(',') !== -1) {
    return {
      valid: false,
      kode_error: 'VOUCHER_GANDA_TIDAK_DIIZINKAN',
      message: 'Hanya satu voucher yang dapat digunakan dalam satu transaksi.'
    };
  }
  return { valid: true, kosong: false };
}
function validasiSkVoucher_(params) {
  var p = params || {};
  var voucher = p.voucher || {};
  var subtotalBerlaku = Number(p.subtotalBerlaku);
  var minBelanja = Number(p.minBelanja);
  var kategoriBerlaku = p.kategoriBerlaku;
  var namaKategori = Array.isArray(p.namaKategori) ? p.namaKategori : [];
  if (!isFinite(subtotalBerlaku)) subtotalBerlaku = 0;
  if (!isFinite(minBelanja)) minBelanja = 0;
  if (minBelanja > 0 && subtotalBerlaku < minBelanja) {
    var kodeErrMin = (kategoriBerlaku === 'SEMUA')
      ? 'MIN_BELANJA_TIDAK_TERPENUHI'
      : 'MIN_BELANJA_KATEGORI_TIDAK_TERPENUHI';
    return {
      sukses: false,
      message: bangunPesanMinBelanja_(kategoriBerlaku, minBelanja, subtotalBerlaku, namaKategori),
      kode_error: kodeErrMin
    };
  }
  if (kategoriBerlaku !== 'SEMUA' && subtotalBerlaku === 0) {
    return {
      sukses: false,
      message: bangunPesanKategoriTidakBerlaku_(namaKategori),
      kode_error: 'KATEGORI_TIDAK_BERLAKU'
    };
  }
  var nilaiDiskon = Number(voucher.Nilai_Diskon);
  if (!isFinite(nilaiDiskon) || nilaiDiskon < 0) nilaiDiskon = 0;
  var diskon = Math.min(nilaiDiskon, subtotalBerlaku);
  return {
    sukses: true,
    diskon: diskon,
    subtotalBerlaku: subtotalBerlaku
  };
}
function hitungSubtotalBerlaku_(items, kategoriBerlaku, sheetProduk) {
  if (!Array.isArray(items) || items.length === 0) return 0;
  if (kategoriBerlaku === 'SEMUA') {
    var totalSemua = 0;
    for (var i = 0; i < items.length; i++) {
      var sub = Number((items[i] || {}).subtotal);
      if (isFinite(sub) && sub > 0) totalSemua += sub;
    }
    return totalSemua;
  }
  if (!Array.isArray(kategoriBerlaku) || kategoriBerlaku.length === 0) {
    return 0;
  }
  var setKategori = Object.create(null);
  for (var k = 0; k < kategoriBerlaku.length; k++) {
    var idKat = kategoriBerlaku[k];
    if (idKat == null) continue;
    setKategori[String(idKat)] = true;
  }
  var mapProdukKategori = Object.create(null);
  if (sheetProduk) {
    try {
      var raw = sheetProduk.getDataRange().getValues();
      if (raw.length >= 2) {
        var header = raw[0];
        var idxIdProduk = -1;
        var idxIdKategori = -1;
        for (var h = 0; h < header.length; h++) {
          var nama = String(header[h]).trim();
          if (nama === 'ID_Produk') idxIdProduk = h;
          if (nama === 'ID_Kategori') idxIdKategori = h;
        }
        if (idxIdProduk !== -1 && idxIdKategori !== -1) {
          for (var r = 1; r < raw.length; r++) {
            var idProd = String(raw[r][idxIdProduk] == null ? '' : raw[r][idxIdProduk]).trim();
            if (!idProd) continue;
            var idKatRow = String(raw[r][idxIdKategori] == null ? '' : raw[r][idxIdKategori]).trim();
            mapProdukKategori[idProd] = idKatRow;
          }
        }
      }
    } catch (_eRead) {
      mapProdukKategori = Object.create(null);
    }
  }
  var total = 0;
  for (var n = 0; n < items.length; n++) {
    var item = items[n] || {};
    var idProdItem = String(item.id_produk == null ? '' : item.id_produk).trim();
    if (!idProdItem) continue;
    var idKatItem = mapProdukKategori[idProdItem];
    if (!idKatItem) continue;
    if (!setKategori[idKatItem]) continue;
    var subItem = Number(item.subtotal);
    if (isFinite(subItem) && subItem > 0) total += subItem;
  }
  return total;
}
function hitungSubtotalBerlakuAngsuran_(idAngsuran, kategoriBerlaku, sheets) {
  var idAngs = String(idAngsuran == null ? '' : idAngsuran).trim();
  var sheetAngsuran = (sheets && sheets.angsuran) || null;
  var sheetCicilan = (sheets && sheets.cicilan) || null;
  var sheetProduk = (sheets && sheets.produk) || null;
  var idCicilan = '';
  var jumlahTagihan = 0;
  if (sheetAngsuran && idAngs) {
    try {
      var rawA = sheetAngsuran.getDataRange().getValues();
      if (rawA.length >= 2) {
        var headerA = rawA[0];
        var iIdA = -1, iCic = -1, iJT = -1;
        for (var ha = 0; ha < headerA.length; ha++) {
          var namaA = String(headerA[ha]).trim();
          if (namaA === 'ID_Angsuran') iIdA = ha;
          if (namaA === 'ID_Cicilan') iCic = ha;
          if (namaA === 'Jumlah_Tagihan') iJT = ha;
        }
        if (iIdA !== -1) {
          for (var ra = 1; ra < rawA.length; ra++) {
            var idRow = String(rawA[ra][iIdA] == null ? '' : rawA[ra][iIdA]).trim();
            if (idRow !== idAngs) continue;
            if (iCic !== -1) idCicilan = String(rawA[ra][iCic] == null ? '' : rawA[ra][iCic]).trim();
            if (iJT !== -1) {
              var jt = Number(rawA[ra][iJT]);
              jumlahTagihan = (isFinite(jt) && jt > 0) ? jt : 0;
            }
            break;
          }
        }
      }
    } catch (_eA) {
      idCicilan = '';
      jumlahTagihan = 0;
    }
  }
  function buildSetKategori_() {
    var s = Object.create(null);
    if (Array.isArray(kategoriBerlaku)) {
      for (var k = 0; k < kategoriBerlaku.length; k++) {
        var idK = kategoriBerlaku[k];
        if (idK == null) continue;
        s[String(idK)] = true;
      }
    }
    return s;
  }
  function hasilKategoriTidakDiketahui_() {
    if (kategoriBerlaku === 'SEMUA') {
      return { subtotalBerlaku: jumlahTagihan, idKategori: null, jumlahTagihan: jumlahTagihan };
    }
    return { subtotalBerlaku: 0, idKategori: null, jumlahTagihan: jumlahTagihan };
  }
  if (!idCicilan) {
    return hasilKategoriTidakDiketahui_();
  }
  var idProduk = '';
  if (sheetCicilan) {
    try {
      var rawC = sheetCicilan.getDataRange().getValues();
      if (rawC.length >= 2) {
        var headerC = rawC[0];
        var iIdC = -1, iIdProd = -1;
        for (var hc = 0; hc < headerC.length; hc++) {
          var namaC = String(headerC[hc]).trim();
          if (namaC === 'ID_Cicilan') iIdC = hc;
          if (namaC === 'ID_Produk') iIdProd = hc;
        }
        if (iIdC !== -1 && iIdProd !== -1) {
          for (var rc = 1; rc < rawC.length; rc++) {
            var idCRow = String(rawC[rc][iIdC] == null ? '' : rawC[rc][iIdC]).trim();
            if (idCRow !== idCicilan) continue;
            idProduk = String(rawC[rc][iIdProd] == null ? '' : rawC[rc][iIdProd]).trim();
            break;
          }
        }
      }
    } catch (_eC) {
      idProduk = '';
    }
  }
  if (!idProduk) {
    return hasilKategoriTidakDiketahui_();
  }
  var idKategori = '';
  if (sheetProduk) {
    try {
      var rawP = sheetProduk.getDataRange().getValues();
      if (rawP.length >= 2) {
        var headerP = rawP[0];
        var iIdP = -1, iIdKat = -1;
        for (var hp = 0; hp < headerP.length; hp++) {
          var namaP = String(headerP[hp]).trim();
          if (namaP === 'ID_Produk') iIdP = hp;
          if (namaP === 'ID_Kategori') iIdKat = hp;
        }
        if (iIdP !== -1 && iIdKat !== -1) {
          for (var rp = 1; rp < rawP.length; rp++) {
            var idPRow = String(rawP[rp][iIdP] == null ? '' : rawP[rp][iIdP]).trim();
            if (idPRow !== idProduk) continue;
            idKategori = String(rawP[rp][iIdKat] == null ? '' : rawP[rp][iIdKat]).trim();
            break;
          }
        }
      }
    } catch (_eP) {
      idKategori = '';
    }
  }
  if (!idKategori) {
    return hasilKategoriTidakDiketahui_();
  }
  if (kategoriBerlaku === 'SEMUA') {
    return { subtotalBerlaku: jumlahTagihan, idKategori: idKategori, jumlahTagihan: jumlahTagihan };
  }
  var setKat = buildSetKategori_();
  if (setKat[idKategori]) {
    return { subtotalBerlaku: jumlahTagihan, idKategori: idKategori, jumlahTagihan: jumlahTagihan };
  }
  return { subtotalBerlaku: 0, idKategori: idKategori, jumlahTagihan: jumlahTagihan };
}
function pakaiVoucherAngsuran_(ss, kode, idAnggota) {
  kode = String(kode || '').trim().toUpperCase();
  idAnggota = String(idAnggota || '').trim();
  if (!kode) throw new Error('Kode voucher wajib diisi.');
  var sVc = ss.getSheetByName('Voucher');
  if (!sVc) throw new Error('Sheet Voucher belum ada. Jalankan setupFase3().');
  if (sVc.getLastRow() <= 1) throw new Error('Voucher "' + kode + '" tidak ditemukan.');
  var raw = sVc.getDataRange().getValues();
  var H = raw[0];
  var iKd = H.indexOf('Kode_Voucher'),
    iIA = H.indexOf('ID_Anggota'),
    iTp = H.indexOf('Tipe'),
    iNi = H.indexOf('Nilai_Diskon'),
    iSt = H.indexOf('Status'),
    iEx = H.indexOf('Tgl_Expired'),
    iKT = H.indexOf('Kuota_Total'),
    iKpa = H.indexOf('Kuota_Per_Anggota'),
    iPm = H.indexOf('Pemakaian');
  var rowIdx = -1;
  var data = null;
  for (var r = 1; r < raw.length; r++) {
    if (String(raw[r][iKd]).trim().toUpperCase() === kode) {
      rowIdx = r + 1;
      data = raw[r];
      break;
    }
  }
  if (rowIdx === -1) throw new Error('Voucher "' + kode + '" tidak ditemukan.');
  if (String(data[iTp]).trim() !== 'DISKON_ANGSURAN') {
    throw new Error('Voucher ini bukan tipe diskon angsuran.');
  }
  var infoKuota = _validasiKuotaKepemilikanVoucher_(ss, sVc, data, rowIdx, {
    iSt: iSt, iEx: iEx, iKT: iKT, iKpa: iKpa, iPm: iPm, iIA: iIA
  }, kode, idAnggota);
  var kuotaTotal = infoKuota.kuotaTotal;
  var kuotaPerAng = infoKuota.kuotaPerAng;
  var pemakaian = infoKuota.pemakaian;
  var bersama = infoKuota.bersama;
  return {
    kode: String(data[iKd]).trim().toUpperCase(),
    nilai: Number(data[iNi]) || 0,
    rowIdx: rowIdx,
    bersama: bersama,
    kuotaTotal: kuotaTotal,
    pemakaian: pemakaian,
    kuotaPerAng: kuotaPerAng
  };
}
function markVoucherAngsuranTerpakai_(ss, kode, idAngsuran, idAnggota) {
  return _markVoucherTerpakaiCore_(ss, kode, idAngsuran, idAnggota);
}
function rollbackVoucherAngsuran_(ss, kodeVoucher, idAngsuran) {
  var sVc = ss.getSheetByName('Voucher');
  if (!sVc) return { success: false, warning: 'Sheet Voucher tidak ditemukan' };
  var raw = sVc.getDataRange().getValues();
  var H = raw[0];
  var iKd = H.indexOf('Kode_Voucher'),
    iSt = H.indexOf('Status'),
    iIT = H.indexOf('ID_Transaksi_Pakai'),
    iTP = H.indexOf('Tgl_Pakai'),
    iKT = H.indexOf('Kuota_Total'),
    iPm = H.indexOf('Pemakaian');
  var target = String(kodeVoucher || '').trim().toUpperCase();
  if (!target) return { success: false, warning: 'Kode voucher kosong' };
  var foundRow = -1;
  for (var r = 1; r < raw.length; r++) {
    if (String(raw[r][iKd]).trim().toUpperCase() === target) {
      foundRow = r;
      break;
    }
  }
  if (foundRow === -1) {
    return { success: false, warning: 'Voucher tidak ditemukan' };
  }
  var statusVoucher = String(raw[foundRow][iSt]).trim();
  if (statusVoucher !== 'Terpakai') {
    return { success: false, warning: 'Status voucher bukan Terpakai' };
  }
  var rowIdxAbs = foundRow + 1;
  var kuotaTotal = (iKT !== -1) ? Number(raw[foundRow][iKT]) : 0;
  if (!isFinite(kuotaTotal)) kuotaTotal = 0;
  var bersama = isVoucherBersama_(kuotaTotal);
  if (bersama) {
    var pakai = (iPm !== -1) ? Number(raw[foundRow][iPm]) : 0;
    if (!isFinite(pakai)) pakai = 0;
    var pakaiBaru = Math.max(0, pakai - 1);
    if (iPm !== -1) sVc.getRange(rowIdxAbs, iPm + 1).setValue(pakaiBaru);
    if (pakaiBaru < kuotaTotal) {
      sVc.getRange(rowIdxAbs, iSt + 1).setValue('Aktif');
    }
  } else {
    sVc.getRange(rowIdxAbs, iSt + 1).setValue('Aktif');
    if (iIT !== -1) sVc.getRange(rowIdxAbs, iIT + 1).setValue('');
    if (iTP !== -1) sVc.getRange(rowIdxAbs, iTP + 1).setValue('');
  }
  return { success: true };
}