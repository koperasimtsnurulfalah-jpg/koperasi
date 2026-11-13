function validasiFieldProgram_(data, mode) {
    var d = data || {};
    var m = String(mode || '').trim();
    if (m !== 'create' && m !== 'update') {
        throw new Error('validasiFieldProgram_: mode harus "create" atau "update".');
    }
    var isCreate = (m === 'create');
    var ROLE_VALID = ['Siswa', 'Guru', 'Staff', 'Wali', 'Masyarakat_Umum'];
    var MEKANISME_VALID = ['DISTRIBUSI_LANGSUNG', 'KLAIM_MANDIRI', 'EVENT_OTOMATIS'];
    var EVENT_VALID = ['ANGGOTA_BARU_AKTIF', 'ULANG_TAHUN_ANGGOTA'];
    if (isCreate || d.nama_program !== undefined) {
        if (typeof d.nama_program !== 'string') {
            throw new Error('Nama program harus 1–100 karakter.');
        }
        var nm = d.nama_program.trim();
        if (nm.length < 1 || nm.length > 100) {
            throw new Error('Nama program harus 1–100 karakter.');
        }
    }
    if (isCreate || d.mekanisme_distribusi !== undefined) {
        var mek = String(d.mekanisme_distribusi == null ? '' : d.mekanisme_distribusi).trim();
        if (MEKANISME_VALID.indexOf(mek) === -1) {
            throw new Error('Mekanisme distribusi tidak valid.');
        }
    }
    if (isCreate) {
        validasiFieldVoucher_({
            jenis_voucher: d.jenis_voucher,
            nilai_diskon: d.nilai_diskon,
            masa_berlaku_hari: d.masa_berlaku_hari,
            syarat_ketentuan: d.syarat_ketentuan
        });
    } else {
        var hasAnyVoucherField = (d.jenis_voucher !== undefined) ||
            (d.nilai_diskon !== undefined) ||
            (d.masa_berlaku_hari !== undefined) ||
            (d.syarat_ketentuan !== undefined);
        if (hasAnyVoucherField) {
            validasiFieldVoucher_({
                jenis_voucher: (d.jenis_voucher !== undefined) ? d.jenis_voucher : 'DISKON',
                nilai_diskon: (d.nilai_diskon !== undefined) ? d.nilai_diskon : 1,
                masa_berlaku_hari: (d.masa_berlaku_hari !== undefined) ? d.masa_berlaku_hari : 1,
                syarat_ketentuan: (d.syarat_ketentuan !== undefined) ? d.syarat_ketentuan : ''
            });
        }
    }
    if (isCreate || d.kriteria_role !== undefined) {
        var kr = d.kriteria_role;
        var roleErr = 'Kriteria role tidak valid. Nilai yang valid: Siswa, Guru, Staff, Wali, Masyarakat_Umum, atau SEMUA.';
        var valid = false;
        if (typeof kr === 'string') {
            if (kr.trim().toUpperCase() === 'SEMUA') valid = true;
        } else if (Array.isArray(kr)) {
            if (kr.length >= 1) {
                var seen = {};
                var allOk = true;
                for (var i = 0; i < kr.length; i++) {
                    var rv = kr[i];
                    if (typeof rv !== 'string' || ROLE_VALID.indexOf(rv) === -1 || seen[rv]) {
                        allOk = false;
                        break;
                    }
                    seen[rv] = true;
                }
                valid = allOk;
            }
        }
        if (!valid) throw new Error(roleErr);
    }
    if (isCreate || d.kuota_program !== undefined) {
        var kp = d.kuota_program;
        if (typeof kp !== 'number' || !isFinite(kp) ||
            Math.floor(kp) !== kp || kp < 0 || kp > 1000000) {
            throw new Error('Kuota program harus bilangan bulat antara 0 sampai 1.000.000 (di mana 0 berarti tanpa kuota).');
        }
    }
    if (isCreate || d.kuota_per_anggota !== undefined) {
        var kpa = d.kuota_per_anggota;
        if (typeof kpa !== 'number' || !isFinite(kpa) ||
            Math.floor(kpa) !== kpa || kpa < 1 || kpa > 1000) {
            throw new Error('Kuota per anggota harus bilangan bulat antara 1 sampai 1000.');
        }
    }
    var hasTm = (d.tgl_mulai !== undefined);
    var hasTs = (d.tgl_selesai !== undefined);
    var dTm = null, dTs = null;
    if (isCreate || hasTm) {
        try {
            dTm = parseTglIso_(d.tgl_mulai);
        } catch (eTm) {
            throw new Error('Periode program tidak valid: tgl_mulai harus â‰¤ tgl_selesai dan selisih â‰¤ 730 hari.');
        }
    }
    if (isCreate || hasTs) {
        try {
            dTs = parseTglIso_(d.tgl_selesai);
        } catch (eTs) {
            throw new Error('Periode program tidak valid: tgl_mulai harus â‰¤ tgl_selesai dan selisih â‰¤ 730 hari.');
        }
    }
    if (dTm && dTs) {
        var msMulai = dTm.getTime();
        var msSelesai = dTs.getTime();
        if (msMulai > msSelesai) {
            throw new Error('Periode program tidak valid: tgl_mulai harus â‰¤ tgl_selesai dan selisih â‰¤ 730 hari.');
        }
        var maxMs = msMulai + (730 * 86400000);
        if (msSelesai > maxMs) {
            throw new Error('Periode program tidak valid: tgl_mulai harus â‰¤ tgl_selesai dan selisih â‰¤ 730 hari.');
        }
    }
    if (isCreate || d.mekanisme_distribusi !== undefined || d.event_pemicu !== undefined) {
        var mekFinal = (d.mekanisme_distribusi !== undefined)
            ? String(d.mekanisme_distribusi).trim()
            : null;
        var ev = (d.event_pemicu == null) ? '' : String(d.event_pemicu).trim();
        if (mekFinal === 'EVENT_OTOMATIS') {
            if (EVENT_VALID.indexOf(ev) === -1) {
                throw new Error('Event pemicu harus salah satu dari: ANGGOTA_BARU_AKTIF, ULANG_TAHUN_ANGGOTA.');
            }
        } else if (mekFinal !== null) {
            if (ev !== '') {
                throw new Error('Event pemicu hanya berlaku untuk mekanisme EVENT_OTOMATIS.');
            }
        } else {
            if (ev !== '' && EVENT_VALID.indexOf(ev) === -1) {
                throw new Error('Event pemicu harus salah satu dari: ANGGOTA_BARU_AKTIF, ULANG_TAHUN_ANGGOTA.');
            }
        }
    }
}
function dalamPeriodeProgram_(prog, today) {
    if (!prog) return false;
    var t = (today instanceof Date && !isNaN(today.getTime())) ? today : new Date();
    var todayKey = parseTglIso_(formatTglIso_(t)).getTime();
    var mulai = parseTglIso_(prog.Tgl_Mulai).getTime();
    var selesai = parseTglIso_(prog.Tgl_Selesai).getTime();
    return todayKey >= mulai && todayKey <= selesai;
}
function kriteriaPenerimaCocok_(prog, anggota) {
    if (!prog) return false;
    var rawRole = anggota ? (anggota.Role != null ? anggota.Role : anggota.role) : '';
    var role = String(rawRole == null ? '' : rawRole).trim();
    var raw = prog.Kriteria_Role;
    if (raw == null || String(raw).trim() === '') return true;
    var list = null;
    try {
        var parsed = JSON.parse(String(raw));
        if (typeof parsed === 'string') {
            list = [parsed];
        } else if (Object.prototype.toString.call(parsed) === '[object Array]') {
            list = [];
            for (var i = 0; i < parsed.length; i++) list.push(String(parsed[i]));
        } else {
            list = ['SEMUA'];
        }
    } catch (_e) {
        list = ['SEMUA'];
    }
    for (var j = 0; j < list.length; j++) {
        if (String(list[j]).trim().toUpperCase() === 'SEMUA') return true;
    }
    for (var k = 0; k < list.length; k++) {
        if (String(list[k]).trim() === role) return true;
    }
    return false;
}
function sumberLabel_(row, programLookup) {
    var s = '';
    var p = 0;
    if (row != null) {
        s = String(row.Sumber_Penerbitan == null ? '' : row.Sumber_Penerbitan).trim();
        p = Number(row.Poin_Ditukar);
        if (!isFinite(p)) p = 0;
    }
    if (s === '') {
        return p > 0 ? 'Penukaran Poin' : 'Pemberian Admin';
    }
    if (s === 'PENUKARAN_POIN') return 'Penukaran Poin';
    if (s === 'ADMIN_MANUAL') return 'Pemberian Admin';
    if (s.indexOf('PROGRAM:') === 0) {
        var id = s.substring('PROGRAM:'.length);
        if (programLookup === null || programLookup === undefined) return 'Program Promo';
        var nm = programLookup[id];
        return nm ? ('Program: ' + String(nm)) : 'Program Promo';
    }
    return s;
}
function cariAnggotaAktif_(ss, idAnggota) {
    if (!ss) return null;
    var idTrim = String(idAnggota == null ? '' : idAnggota).trim();
    if (idTrim === '') return null;
    var sA = ss.getSheetByName('Anggota');
    if (!sA) return null;
    if (sA.getLastRow() < 2) return null;
    var rows;
    try {
        rows = sheetToObjects(sA);
    } catch (e) {
        Logger.log('cariAnggotaAktif_: gagal membaca sheet Anggota: ' + e.message);
        return null;
    }
    for (var i = 0; i < rows.length; i++) {
        var r = rows[i];
        if (String(r['ID_Anggota'] == null ? '' : r['ID_Anggota']).trim() !== idTrim) continue;
        var status = String(r['Status'] == null ? '' : r['Status']).trim();
        if (status !== 'Aktif') return null;
        return {
            id: idTrim,
            nama: String(r['Nama_Lengkap'] == null ? '' : r['Nama_Lengkap']).trim(),
            role: String(r['Role'] == null ? '' : r['Role']).trim(),
            tglDaftar: String(r['Tgl_Daftar'] == null ? '' : r['Tgl_Daftar']).trim(),
            tglLahir: String(r['Tgl_Lahir'] == null ? '' : r['Tgl_Lahir']).trim(),
            status: status
        };
    }
    return null;
}
function terbitkanVoucherProgram_(ss, prog, anggota) {
    if (!ss) throw new Error('Spreadsheet tidak tersedia.');
    if (!prog) throw new Error('Program voucher tidak tersedia.');
    if (!anggota) throw new Error('Anggota tidak tersedia.');
    var sVc = ss.getSheetByName('Voucher');
    if (!sVc) throw new Error('Sheet Voucher tidak ditemukan. Jalankan setupFase3().');
    var lastCol = sVc.getLastColumn();
    if (lastCol < 1) throw new Error('Sheet Voucher tidak memiliki header.');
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
    var idProgram = String(prog.ID_Program == null ? '' : prog.ID_Program).trim();
    var tipe = String(prog.Jenis_Voucher == null ? '' : prog.Jenis_Voucher).trim();
    var nilai = Number(prog.Nilai_Diskon);
    if (!isFinite(nilai)) nilai = 0;
    var masaHari = Number(prog.Masa_Berlaku_Hari);
    if (!isFinite(masaHari) || masaHari < 0) masaHari = 0;
    var syaratKet = String(prog.Syarat_Ketentuan == null ? '' : prog.Syarat_Ketentuan);
    var ketProgram = String(prog.Keterangan == null ? '' : prog.Keterangan);
    var minBelanjaSnap = parseMinBelanja_(prog.Min_Belanja, 'PROGRAM:' + idProgram);
    var katBerlakuParsed = parseKategoriBerlaku_(prog.Kategori_Berlaku, 'PROGRAM:' + idProgram);
    var katBerlakuSnap = (katBerlakuParsed === 'SEMUA')
        ? 'SEMUA'
        : JSON.stringify(katBerlakuParsed);
    var idAnggota = String(anggota.id == null ? '' : anggota.id).trim();
    var namaAnggota = String(anggota.nama == null ? '' : anggota.nama).trim();
    var now = new Date();
    var expDate = new Date(now.getTime() + masaHari * 86400000);
    var tglDibuat = formatTanggal(now, false, true);
    var tglExp = formatTanggal(expDate, false, true);
    var sumber = 'PROGRAM:' + idProgram;
    var rowMap = {
        'Kode_Voucher': kode,
        'ID_Anggota': idAnggota,
        'Nama_Anggota': namaAnggota,
        'Tipe': tipe,
        'Nilai_Diskon': nilai,
        'Poin_Ditukar': 0,
        'Status': 'Aktif',
        'Tgl_Dibuat': tglDibuat,
        'Tgl_Expired': tglExp,
        'ID_Transaksi_Pakai': '',
        'Tgl_Pakai': '',
        'Keterangan': ketProgram,
        'Syarat_Ketentuan': syaratKet,
        'Sumber_Penerbitan': sumber,
        'Min_Belanja': minBelanjaSnap,
        'Kategori_Berlaku': katBerlakuSnap
    };
    var rowValues = header.map(function (h) {
        return Object.prototype.hasOwnProperty.call(rowMap, h) ? rowMap[h] : '';
    });
    sVc.appendRow(rowValues);
    return {
        kode: kode,
        idAnggota: idAnggota,
        namaAnggota: namaAnggota,
        tipe: tipe,
        nilai: nilai,
        status: 'Aktif',
        tglDibuat: tglDibuat,
        tglExpired: tglExp,
        sumberPenerbitan: sumber
    };
}
function hitungVoucherDariProgram_(ss, idProgram) {
    if (!ss) return 0;
    var idTrim = String(idProgram == null ? '' : idProgram).trim();
    if (idTrim === '') return 0;
    var sVc = ss.getSheetByName('Voucher');
    if (!sVc) return 0;
    if (sVc.getLastRow() < 2) return 0;
    var data;
    try {
        data = sVc.getDataRange().getValues();
    } catch (e) {
        Logger.log('hitungVoucherDariProgram_: gagal membaca sheet Voucher: ' + e.message);
        return 0;
    }
    if (!data || data.length < 2) return 0;
    var header = data[0].map(function (h) { return String(h).trim(); });
    var iSumber = header.indexOf('Sumber_Penerbitan');
    if (iSumber === -1) return 0;
    var target = 'PROGRAM:' + idTrim;
    var count = 0;
    for (var i = 1; i < data.length; i++) {
        var sumber = String(data[i][iSumber] == null ? '' : data[i][iSumber]).trim();
        if (sumber === target) count++;
    }
    return count;
}
function hitungVoucherProgramAnggota_(ss, idProgram, idAnggota) {
    if (!ss) return 0;
    var idProgTrim = String(idProgram == null ? '' : idProgram).trim();
    if (idProgTrim === '') return 0;
    var idAngTrim = String(idAnggota == null ? '' : idAnggota).trim();
    if (idAngTrim === '') return 0;
    var sVc = ss.getSheetByName('Voucher');
    if (!sVc) return 0;
    if (sVc.getLastRow() < 2) return 0;
    var data;
    try {
        data = sVc.getDataRange().getValues();
    } catch (e) {
        Logger.log('hitungVoucherProgramAnggota_: gagal membaca sheet Voucher: ' + e.message);
        return 0;
    }
    if (!data || data.length < 2) return 0;
    var header = data[0].map(function (h) { return String(h).trim(); });
    var iSumber = header.indexOf('Sumber_Penerbitan');
    var iAnggota = header.indexOf('ID_Anggota');
    if (iSumber === -1 || iAnggota === -1) return 0;
    var target = 'PROGRAM:' + idProgTrim;
    var count = 0;
    for (var i = 1; i < data.length; i++) {
        var sumber = String(data[i][iSumber] == null ? '' : data[i][iSumber]).trim();
        if (sumber !== target) continue;
        var idA = String(data[i][iAnggota] == null ? '' : data[i][iAnggota]).trim();
        if (idA === idAngTrim) count++;
    }
    return count;
}
function sinkronkanStatusProgramSelesai_(ss) {
    try {
        if (!ss) {
            try { ss = SpreadsheetApp.getActiveSpreadsheet(); }
            catch (e0) {
                Logger.log('sinkronkanStatusProgramSelesai_: getActiveSpreadsheet gagal: ' + e0.message);
                return;
            }
        }
        if (!ss) return;
        var sPv = ss.getSheetByName('Program_Voucher');
        if (!sPv) return;
        if (sPv.getLastRow() < 2) return;
        var data;
        try {
            data = sPv.getDataRange().getValues();
        } catch (eRead) {
            Logger.log('sinkronkanStatusProgramSelesai_: gagal membaca sheet Program_Voucher: ' + eRead.message);
            return;
        }
        if (!data || data.length < 2) return;
        var header = data[0].map(function (h) { return String(h).trim(); });
        var iStatus = header.indexOf('Status_Program');
        var iTglSel = header.indexOf('Tgl_Selesai');
        var iTglUpdate = header.indexOf('Tgl_Update');
        if (iStatus === -1 || iTglSel === -1 || iTglUpdate === -1) {
            return;
        }
        var todayMs;
        try {
            todayMs = parseTglIso_(formatTglIso_(new Date())).getTime();
        } catch (eToday) {
            Logger.log('sinkronkanStatusProgramSelesai_: gagal hitung today: ' + eToday.message);
            return;
        }
        var nowStr = formatTanggal(new Date(), false, true);
        for (var i = 1; i < data.length; i++) {
            var status = String(data[i][iStatus] == null ? '' : data[i][iStatus]).trim();
            if (status !== 'Aktif') continue;
            var rawTglSel = data[i][iTglSel];
            var tglSelMs;
            try {
                tglSelMs = parseTglIso_(rawTglSel).getTime();
            } catch (eParse) {
                Logger.log('sinkronkanStatusProgramSelesai_: gagal parse Tgl_Selesai pada baris ' + (i + 1) +
                    ' (' + String(rawTglSel) + '): ' + eParse.message);
                continue;
            }
            if (todayMs > tglSelMs) {
                try {
                    sPv.getRange(i + 1, iStatus + 1).setValue('Selesai');
                    sPv.getRange(i + 1, iTglUpdate + 1).setValue(nowStr);
                } catch (eWrite) {
                    Logger.log('sinkronkanStatusProgramSelesai_: gagal update baris ' + (i + 1) +
                        ': ' + eWrite.message);
                }
            }
        }
    } catch (eOuter) {
        Logger.log('sinkronkanStatusProgramSelesai_ error: ' + eOuter.message);
    }
}
function buatProgramVoucher(tok, data) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_voucher');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: buatProgramVoucher | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        data = data || {};
        validasiFieldProgram_(data, 'create');
        var namaProgram = String(data.nama_program).trim();
        var mekanisme = String(data.mekanisme_distribusi).trim();
        var jenisVoucher = String(data.jenis_voucher).trim();
        var nilaiDiskon = Number(data.nilai_diskon);
        var masaBerlakuHari = Number(data.masa_berlaku_hari);
        var syaratKetentuan = (data.syarat_ketentuan == null) ?
            '' : String(data.syarat_ketentuan);
        var kuotaProgram = Number(data.kuota_program);
        var kuotaPerAnggota = Number(data.kuota_per_anggota);
        var tglMulai;
        var tglSelesai;
        try {
            tglMulai = formatTglIso_(parseTglIso_(data.tgl_mulai));
            tglSelesai = formatTglIso_(parseTglIso_(data.tgl_selesai));
        } catch (eTgl) {
            throw new Error('Periode program tidak valid: tgl_mulai harus â‰¤ tgl_selesai dan selisih â‰¤ 730 hari.');
        }
        var eventPemicu = '';
        if (mekanisme === 'EVENT_OTOMATIS') {
            eventPemicu = String(data.event_pemicu == null ? '' : data.event_pemicu).trim();
        }
        var kriteriaRoleJson;
        var kr = data.kriteria_role;
        if (typeof kr === 'string') {
            kriteriaRoleJson = JSON.stringify('SEMUA');
        } else {
            kriteriaRoleJson = JSON.stringify(kr);
        }
        var namaUpper = namaProgram.toUpperCase();
        var prgMinBelanja = 0;
        var prgKatBerlaku = 'SEMUA';
        try {
            prgMinBelanja = _validasiMinBelanjaPayload_(data.min_belanja);
        } catch (eMbPrg) {
            throw new Error(eMbPrg && eMbPrg.message ? eMbPrg.message : String(eMbPrg));
        }
        try {
            prgKatBerlaku = _validasiKategoriBerlakuPayload_(data.kategori_berlaku);
        } catch (eKbPrg) {
            throw new Error(eKbPrg && eKbPrg.message ? eKbPrg.message : String(eKbPrg));
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var hasil = withLock_(function () {
            var sPv = ss.getSheetByName('Program_Voucher');
            if (!sPv) {
                throw new Error('Sheet Program_Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
            }
            var lastCol = sPv.getLastColumn();
            if (lastCol < 1) {
                throw new Error('Sheet Program_Voucher tidak memiliki header.');
            }
            var header = sPv.getRange(1, 1, 1, lastCol).getValues()[0]
                .map(function (h) { return String(h).trim(); });
            var iIdProg = header.indexOf('ID_Program');
            var iNama = header.indexOf('Nama_Program');
            var iStatus = header.indexOf('Status_Program');
            if (iIdProg === -1 || iNama === -1 || iStatus === -1) {
                throw new Error('Header sheet Program_Voucher tidak lengkap.');
            }
            var existingIds = {};
            var lastRow = sPv.getLastRow();
            if (lastRow >= 2) {
                var raw = sPv.getRange(2, 1, lastRow - 1, lastCol).getValues();
                for (var r = 0; r < raw.length; r++) {
                    var idRow = String(raw[r][iIdProg] == null ? '' : raw[r][iIdProg]).trim();
                    var namaRow = String(raw[r][iNama] == null ? '' : raw[r][iNama]).trim().toUpperCase();
                    var statusRow = String(raw[r][iStatus] == null ? '' : raw[r][iStatus]).trim();
                    if (idRow !== '') existingIds[idRow] = true;
                    if (namaRow !== '' && namaRow === namaUpper) {
                        if (statusRow !== 'Selesai' && statusRow !== 'Nonaktif') {
                            throw new Error('Nama program sudah digunakan.');
                        }
                    }
                }
            }
            var idProgram = 'PRG' + String(Date.now()).slice(-8);
            if (existingIds[idProgram]) {
                Utilities.sleep(20);
                idProgram = 'PRG' + String(Date.now()).slice(-8);
                if (existingIds[idProgram]) {
                    throw new Error('Gagal membuat ID program unik. Silakan coba lagi.');
                }
            }
            var nowStr = formatTanggal(new Date(), false, true);
            var rowMap = {
                'ID_Program': idProgram,
                'Nama_Program': namaProgram,
                'Mekanisme_Distribusi': mekanisme,
                'Jenis_Voucher': jenisVoucher,
                'Nilai_Diskon': nilaiDiskon,
                'Masa_Berlaku_Hari': masaBerlakuHari,
                'Syarat_Ketentuan': syaratKetentuan,
                'Kriteria_Role': kriteriaRoleJson,
                'Kuota_Program': kuotaProgram,
                'Kuota_Per_Anggota': kuotaPerAnggota,
                'Voucher_Diterbitkan': 0,
                'Tgl_Mulai': tglMulai,
                'Tgl_Selesai': tglSelesai,
                'Event_Pemicu': eventPemicu,
                'Status_Program': 'Draft',
                'Tgl_Dibuat': nowStr,
                'Tgl_Update': nowStr,
                'Dibuat_Oleh': String(sesi && sesi.nama ? sesi.nama : ''),
                'Min_Belanja': prgMinBelanja,
                'Kategori_Berlaku': prgKatBerlaku
            };
            var rowValues = header.map(function (h) {
                return Object.prototype.hasOwnProperty.call(rowMap, h) ? rowMap[h] : '';
            });
            sPv.appendRow(rowValues);
            return {
                idProgram: idProgram,
                namaProgram: namaProgram,
                statusProgram: 'Draft'
            };
        }, 10000);
        try {
            var detailJson = JSON.stringify({
                ID_Program: hasil.idProgram,
                Nama_Program: hasil.namaProgram,
                Mekanisme_Distribusi: mekanisme,
                Jenis_Voucher: jenisVoucher,
                Nilai_Diskon: nilaiDiskon
            });
            logAktivitas_(sesi, 'PROGRAM_BUAT', 'Voucher', detailJson, 'Sukses');
        } catch (exLog) {
            Logger.log('buatProgramVoucher: logAktivitas_ gagal — ' +
                (exLog && exLog.message ? exLog.message : exLog));
        }
        return { success: true, data: hasil };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            try {
                logAktivitas_(sesi, 'PROGRAM_BUAT', 'Voucher',
                    'Gagal buat program voucher: ' + msg, 'Gagal');
            } catch (_ignored) { }
        }
        return { success: false, message: msg };
    }
}
function daftarProgramVoucher(tok, opts) {
    try {
        try {
            cekIzin(tok, 'kelola_voucher');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: daftarProgramVoucher | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        opts = opts || {};
        var fStatus = String(opts.status_program == null ? '' : opts.status_program).trim();
        var fMekanisme = String(opts.mekanisme_distribusi == null ? '' : opts.mekanisme_distribusi).trim();
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        try {
            sinkronkanStatusProgramSelesai_(ss);
        } catch (_eSync) {
        }
        var sPv;
        try {
            sPv = ss.getSheetByName('Program_Voucher');
        } catch (_eSheet) {
            return { success: false, message: 'Gagal mengambil data program voucher.' };
        }
        if (!sPv) return { success: false, message: 'Gagal mengambil data program voucher.' };
        if (sPv.getLastRow() <= 1) {
            return { success: true, data: [] };
        }
        var rowsPv;
        try {
            rowsPv = sheetToObjects(sPv).filter(function (r) { return r['ID_Program']; });
        } catch (_eRead) {
            return { success: false, message: 'Gagal mengambil data program voucher.' };
        }
        var items = [];
        for (var i = 0; i < rowsPv.length; i++) {
            var r = rowsPv[i];
            var statusProgram = String(r['Status_Program'] == null ? '' : r['Status_Program']).trim();
            var mekanismeDistribusi = String(r['Mekanisme_Distribusi'] == null ? '' : r['Mekanisme_Distribusi']).trim();
            if (fStatus !== '' && statusProgram !== fStatus) continue;
            if (fMekanisme !== '' && mekanismeDistribusi !== fMekanisme) continue;
            var idProgram = String(r['ID_Program'] == null ? '' : r['ID_Program']).trim();
            var voucherDiterbitkanAktual = 0;
            try {
                voucherDiterbitkanAktual = hitungVoucherDariProgram_(ss, idProgram);
            } catch (_eCount) {
                voucherDiterbitkanAktual = 0;
            }
            var kriteriaRole = 'SEMUA';
            var rawKriteria = r['Kriteria_Role'];
            var rawKriteriaStr = (rawKriteria == null) ? '' : String(rawKriteria).trim();
            if (rawKriteriaStr === '') {
                kriteriaRole = 'SEMUA';
            } else {
                try {
                    var parsed = JSON.parse(rawKriteriaStr);
                    if (typeof parsed === 'string') {
                        kriteriaRole = (parsed.trim().toUpperCase() === 'SEMUA') ? 'SEMUA' : parsed;
                    } else if (Object.prototype.toString.call(parsed) === '[object Array]') {
                        var hasSemua = false;
                        var arr = [];
                        for (var k = 0; k < parsed.length; k++) {
                            var rv = String(parsed[k] == null ? '' : parsed[k]).trim();
                            if (rv.toUpperCase() === 'SEMUA') hasSemua = true;
                            else if (rv !== '') arr.push(rv);
                        }
                        kriteriaRole = hasSemua ? 'SEMUA' : arr;
                    } else {
                        kriteriaRole = 'SEMUA';
                    }
                } catch (_eParse) {
                    kriteriaRole = (rawKriteriaStr.toUpperCase() === 'SEMUA') ? 'SEMUA' : 'SEMUA';
                }
            }
            var nilaiDiskon = (function () { var n = Number(r['Nilai_Diskon']); return isFinite(n) ? n : 0; })();
            var masaHari = (function () { var n = Number(r['Masa_Berlaku_Hari']); return isFinite(n) ? n : 0; })();
            var kuotaProg = (function () { var n = Number(r['Kuota_Program']); return isFinite(n) ? n : 0; })();
            var kuotaPer = (function () { var n = Number(r['Kuota_Per_Anggota']); return isFinite(n) ? n : 0; })();
            var vDiterbit = (function () { var n = Number(r['Voucher_Diterbitkan']); return isFinite(n) ? n : 0; })();
            var item = {
                idProgram: idProgram,
                namaProgram: String(r['Nama_Program'] == null ? '' : r['Nama_Program']),
                mekanismeDistribusi: mekanismeDistribusi,
                jenisVoucher: String(r['Jenis_Voucher'] == null ? '' : r['Jenis_Voucher']).trim(),
                nilaiDiskon: nilaiDiskon,
                masaBerlakuHari: masaHari,
                syaratKetentuan: String(r['Syarat_Ketentuan'] == null ? '' : r['Syarat_Ketentuan']),
                kriteriaRole: kriteriaRole,
                kuotaProgram: kuotaProg,
                kuotaPerAnggota: kuotaPer,
                voucherDiterbitkan: vDiterbit,
                voucherDiterbitkanAktual: voucherDiterbitkanAktual,
                tglMulai: (function () {
                    var v = r['Tgl_Mulai'];
                    if (v instanceof Date && !isNaN(v.getTime())) return formatTglIso_(v);
                    var s = String(v == null ? '' : v);
                    var dt = parseTanggalVoucher_(s);
                    if (dt && !isNaN(dt.getTime())) return formatTglIso_(dt);
                    return s;
                })(),
                tglSelesai: (function () {
                    var v = r['Tgl_Selesai'];
                    if (v instanceof Date && !isNaN(v.getTime())) return formatTglIso_(v);
                    var s = String(v == null ? '' : v);
                    var dt = parseTanggalVoucher_(s);
                    if (dt && !isNaN(dt.getTime())) return formatTglIso_(dt);
                    return s;
                })(),
                eventPemicu: String(r['Event_Pemicu'] == null ? '' : r['Event_Pemicu']).trim(),
                statusProgram: statusProgram,
                tglDibuat: String(r['Tgl_Dibuat'] == null ? '' : r['Tgl_Dibuat']),
                tglUpdate: String(r['Tgl_Update'] == null ? '' : r['Tgl_Update']),
                dibuatOleh: String(r['Dibuat_Oleh'] == null ? '' : r['Dibuat_Oleh']),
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
            var na = String(a.namaProgram || '').trim().toUpperCase();
            var nb = String(b.namaProgram || '').trim().toUpperCase();
            if (na < nb) return -1;
            if (na > nb) return 1;
            return 0;
        });
        return { success: true, data: items };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        Logger.log('daftarProgramVoucher: error tak-tertangani — ' + msg);
        return { success: false, message: 'Gagal mengambil data program voucher.' };
    }
}
function daftarProgramKlaim(tok) {
    try {
        var sesi;
        try {
            sesi = cekAuth(tok);
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: daftarProgramKlaim | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var idAnggota = String(sesi && sesi.id != null ? sesi.id : '').trim();
        if (idAnggota === '') {
            return { success: false, message: 'Anggota tidak aktif.' };
        }
        var anggota = cariAnggotaAktif_(ss, idAnggota);
        if (!anggota) {
            return { success: false, message: 'Anggota tidak aktif.' };
        }
        try {
            sinkronkanStatusProgramSelesai_(ss);
        } catch (_eSync) {
        }
        var sPv;
        try {
            sPv = ss.getSheetByName('Program_Voucher');
        } catch (_eSheet) {
            return { success: false, message: 'Gagal mengambil data program voucher.' };
        }
        if (!sPv) return { success: false, message: 'Gagal mengambil data program voucher.' };
        if (sPv.getLastRow() <= 1) {
            return { success: true, data: [] };
        }
        var rowsPv;
        try {
            rowsPv = sheetToObjects(sPv).filter(function (r) { return r['ID_Program']; });
        } catch (_eRead) {
            return { success: false, message: 'Gagal mengambil data program voucher.' };
        }
        var today = new Date();
        var items = [];
        for (var i = 0; i < rowsPv.length; i++) {
            var r = rowsPv[i];
            var statusProgram = String(r['Status_Program'] == null ? '' : r['Status_Program']).trim();
            var mekanismeDistribusi = String(r['Mekanisme_Distribusi'] == null ? '' : r['Mekanisme_Distribusi']).trim();
            if (statusProgram !== 'Aktif') continue;
            if (mekanismeDistribusi !== 'KLAIM_MANDIRI') continue;
            try {
                if (!dalamPeriodeProgram_(r, today)) continue;
            } catch (_ePer) {
                continue;
            }
            if (!kriteriaPenerimaCocok_(r, anggota)) continue;
            var idProgram = String(r['ID_Program'] == null ? '' : r['ID_Program']).trim();
            var kuotaPerAnggota = (function () { var n = Number(r['Kuota_Per_Anggota']); return isFinite(n) ? n : 0; })();
            var sudahSaya = 0;
            try {
                sudahSaya = hitungVoucherProgramAnggota_(ss, idProgram, idAnggota);
            } catch (_eC1) {
                sudahSaya = 0;
            }
            var sisaKuotaSaya = kuotaPerAnggota - sudahSaya;
            if (sisaKuotaSaya <= 0) continue;
            var kuotaProgram = (function () { var n = Number(r['Kuota_Program']); return isFinite(n) ? n : 0; })();
            var sisaKuotaProgram;
            if (kuotaProgram === 0) {
                sisaKuotaProgram = null;
            } else {
                var diterbitkanAktual = 0;
                try {
                    diterbitkanAktual = hitungVoucherDariProgram_(ss, idProgram);
                } catch (_eC2) {
                    diterbitkanAktual = 0;
                }
                sisaKuotaProgram = kuotaProgram - diterbitkanAktual;
                if (sisaKuotaProgram <= 0) continue;
            }
            var nilaiDiskon = (function () { var n = Number(r['Nilai_Diskon']); return isFinite(n) ? n : 0; })();
            var masaHari = (function () { var n = Number(r['Masa_Berlaku_Hari']); return isFinite(n) ? n : 0; })();
            items.push({
                idProgram: idProgram,
                namaProgram: String(r['Nama_Program'] == null ? '' : r['Nama_Program']),
                jenisVoucher: String(r['Jenis_Voucher'] == null ? '' : r['Jenis_Voucher']).trim(),
                nilaiDiskon: nilaiDiskon,
                masaBerlakuHari: masaHari,
                syaratKetentuan: String(r['Syarat_Ketentuan'] == null ? '' : r['Syarat_Ketentuan']),
                tglMulai: String(r['Tgl_Mulai'] == null ? '' : r['Tgl_Mulai']),
                tglSelesai: String(r['Tgl_Selesai'] == null ? '' : r['Tgl_Selesai']),
                kuotaPerAnggota: kuotaPerAnggota,
                kuotaProgram: kuotaProgram,
                sisaKuotaSaya: sisaKuotaSaya,
                sisaKuotaProgram: sisaKuotaProgram,
                _tglDibuat: String(r['Tgl_Dibuat'] == null ? '' : r['Tgl_Dibuat'])
            });
        }
        items.sort(function (a, b) {
            var da = parseTanggalVoucher_(a._tglDibuat);
            var db = parseTanggalVoucher_(b._tglDibuat);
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
                var sa = String(a._tglDibuat || '');
                var sb = String(b._tglDibuat || '');
                if (sb !== sa) return sb < sa ? -1 : 1;
            }
            var na = String(a.namaProgram || '').trim().toUpperCase();
            var nb = String(b.namaProgram || '').trim().toUpperCase();
            if (na < nb) return -1;
            if (na > nb) return 1;
            return 0;
        });
        for (var k = 0; k < items.length; k++) {
            delete items[k]._tglDibuat;
        }
        return { success: true, data: items };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        Logger.log('daftarProgramKlaim: error tak-tertangani — ' + msg);
        return { success: false, message: 'Gagal mengambil data program voucher.' };
    }
}
function updateProgramVoucher(tok, idProgram, patch) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_voucher');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: updateProgramVoucher | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idIn = String(idProgram == null ? '' : idProgram).trim();
        if (idIn === '') {
            throw new Error('ID program wajib diisi.');
        }
        patch = patch || {};
        if (typeof patch !== 'object' || Array.isArray(patch)) {
            throw new Error('Patch tidak valid.');
        }
        var IMMUTABLE_KEYS = [
            'ID_PROGRAM', 'MEKANISME_DISTRIBUSI', 'JENIS_VOUCHER',
            'TGL_DIBUAT', 'DIBUAT_OLEH', 'VOUCHER_DITERBITKAN'
        ];
        for (var keyPatch in patch) {
            if (!Object.prototype.hasOwnProperty.call(patch, keyPatch)) continue;
            var keyUp = String(keyPatch).trim().toUpperCase();
            if (IMMUTABLE_KEYS.indexOf(keyUp) !== -1) {
                throw new Error('Field "' + keyPatch +
                    '" tidak dapat diubah setelah program dibuat.');
            }
        }
        var hasNama = Object.prototype.hasOwnProperty.call(patch, 'nama_program');
        var hasNilai = Object.prototype.hasOwnProperty.call(patch, 'nilai_diskon');
        var hasMasa = Object.prototype.hasOwnProperty.call(patch, 'masa_berlaku_hari');
        var hasSyarat = Object.prototype.hasOwnProperty.call(patch, 'syarat_ketentuan');
        var hasKriteria = Object.prototype.hasOwnProperty.call(patch, 'kriteria_role');
        var hasKuotaP = Object.prototype.hasOwnProperty.call(patch, 'kuota_program');
        var hasKuotaPerA = Object.prototype.hasOwnProperty.call(patch, 'kuota_per_anggota');
        var hasTglMulai = Object.prototype.hasOwnProperty.call(patch, 'tgl_mulai');
        var hasTglSelesai = Object.prototype.hasOwnProperty.call(patch, 'tgl_selesai');
        var hasEvent = Object.prototype.hasOwnProperty.call(patch, 'event_pemicu');
        var hasStatus = Object.prototype.hasOwnProperty.call(patch, 'status_program');
        var hasPrgMinBelanja = Object.prototype.hasOwnProperty.call(patch, 'min_belanja');
        var hasPrgKatBerlaku = Object.prototype.hasOwnProperty.call(patch, 'kategori_berlaku');
        if (!hasNama && !hasNilai && !hasMasa && !hasSyarat && !hasKriteria &&
            !hasKuotaP && !hasKuotaPerA && !hasTglMulai && !hasTglSelesai &&
            !hasEvent && !hasStatus && !hasPrgMinBelanja && !hasPrgKatBerlaku) {
            throw new Error('Tidak ada field yang akan diperbarui.');
        }
        validasiFieldProgram_(patch, 'update');
        var STATUS_VALID = ['Draft', 'Aktif', 'Selesai', 'Nonaktif'];
        var statusPatch = '';
        if (hasStatus) {
            statusPatch = String(patch.status_program == null ? '' : patch.status_program).trim();
            if (STATUS_VALID.indexOf(statusPatch) === -1) {
                throw new Error('Status program tidak valid.');
            }
            if (statusPatch === 'Selesai') {
                throw new Error('Status "Selesai" hanya dapat diset otomatis oleh sistem.');
            }
        }
        var tglMulaiPatchDate = null;
        var tglSelesaiPatchDate = null;
        if (hasTglMulai) {
            try { tglMulaiPatchDate = parseTglIso_(patch.tgl_mulai); }
            catch (_eTm) { }
        }
        if (hasTglSelesai) {
            try { tglSelesaiPatchDate = parseTglIso_(patch.tgl_selesai); }
            catch (_eTs) { }
        }
        var kriteriaRoleJson = null;
        if (hasKriteria) {
            var kr = patch.kriteria_role;
            if (typeof kr === 'string') {
                kriteriaRoleJson = JSON.stringify('SEMUA');
            } else {
                kriteriaRoleJson = JSON.stringify(kr);
            }
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var hasil = withLock_(function () {
            var sPv = ss.getSheetByName('Program_Voucher');
            if (!sPv) {
                throw new Error('Sheet Program_Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
            }
            var lastCol = sPv.getLastColumn();
            if (lastCol < 1 || sPv.getLastRow() < 2) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var raw = sPv.getRange(1, 1, sPv.getLastRow(), lastCol).getValues();
            var H = raw[0].map(function (h) { return String(h).trim(); });
            var iIdProg = H.indexOf('ID_Program');
            var iNama = H.indexOf('Nama_Program');
            var iMek = H.indexOf('Mekanisme_Distribusi');
            var iJenis = H.indexOf('Jenis_Voucher');
            var iNilai = H.indexOf('Nilai_Diskon');
            var iMasa = H.indexOf('Masa_Berlaku_Hari');
            var iSyarat = H.indexOf('Syarat_Ketentuan');
            var iKriteria = H.indexOf('Kriteria_Role');
            var iKuotaP = H.indexOf('Kuota_Program');
            var iKuotaPerA = H.indexOf('Kuota_Per_Anggota');
            var iTglMulai = H.indexOf('Tgl_Mulai');
            var iTglSelesai = H.indexOf('Tgl_Selesai');
            var iEvent = H.indexOf('Event_Pemicu');
            var iStatus = H.indexOf('Status_Program');
            var iTglUpdate = H.indexOf('Tgl_Update');
            if (iIdProg === -1 || iNama === -1 || iStatus === -1 ||
                iTglUpdate === -1 || iMek === -1) {
                throw new Error('Header sheet Program_Voucher tidak lengkap.');
            }
            var idUpper = idIn.toUpperCase();
            var rowIdxAbs = -1;
            var rowData = null;
            for (var r = 1; r < raw.length; r++) {
                var idRow = String(raw[r][iIdProg] == null ? '' : raw[r][iIdProg]).trim();
                if (idRow.toUpperCase() === idUpper) {
                    rowIdxAbs = r + 1;
                    rowData = raw[r];
                    break;
                }
            }
            if (rowIdxAbs === -1) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var namaBefore = String(rowData[iNama] == null ? '' : rowData[iNama]);
            var mekanismeNow = String(rowData[iMek] == null ? '' : rowData[iMek]).trim();
            var nilaiBefore = (iNilai !== -1) ? rowData[iNilai] : '';
            var masaBefore = (iMasa !== -1) ? rowData[iMasa] : '';
            var syaratBefore = (iSyarat !== -1)
                ? String(rowData[iSyarat] == null ? '' : rowData[iSyarat]) : '';
            var kriteriaBeforeRaw = (iKriteria !== -1)
                ? String(rowData[iKriteria] == null ? '' : rowData[iKriteria]) : '';
            var kuotaPBefore = (iKuotaP !== -1) ? rowData[iKuotaP] : '';
            var kuotaPerABefore = (iKuotaPerA !== -1) ? rowData[iKuotaPerA] : '';
            var tglMulaiBefore = (iTglMulai !== -1)
                ? rowData[iTglMulai] : '';
            var tglSelesaiBefore = (iTglSelesai !== -1)
                ? rowData[iTglSelesai] : '';
            if (tglMulaiBefore instanceof Date && !isNaN(tglMulaiBefore.getTime())) {
                tglMulaiBefore = formatTglIso_(tglMulaiBefore);
            } else {
                tglMulaiBefore = String(tglMulaiBefore == null ? '' : tglMulaiBefore);
            }
            if (tglSelesaiBefore instanceof Date && !isNaN(tglSelesaiBefore.getTime())) {
                tglSelesaiBefore = formatTglIso_(tglSelesaiBefore);
            } else {
                tglSelesaiBefore = String(tglSelesaiBefore == null ? '' : tglSelesaiBefore);
            }
            var eventBefore = (iEvent !== -1)
                ? String(rowData[iEvent] == null ? '' : rowData[iEvent]).trim() : '';
            var statusBefore = String(rowData[iStatus] == null ? '' : rowData[iStatus]).trim();
            if (hasNama) {
                var namaPatchTrim = String(patch.nama_program).trim();
                var namaPatchUp = namaPatchTrim.toUpperCase();
                var namaBeforeUp = namaBefore.trim().toUpperCase();
                if (namaPatchUp !== namaBeforeUp) {
                    for (var r2 = 1; r2 < raw.length; r2++) {
                        if ((r2 + 1) === rowIdxAbs) continue;
                        var idOther = String(raw[r2][iIdProg] == null ? '' : raw[r2][iIdProg]).trim();
                        if (idOther === '') continue;
                        var namaOther = String(raw[r2][iNama] == null ? '' : raw[r2][iNama]).trim().toUpperCase();
                        var statusOther = String(raw[r2][iStatus] == null ? '' : raw[r2][iStatus]).trim();
                        if (namaOther !== '' && namaOther === namaPatchUp) {
                            if (statusOther !== 'Selesai' && statusOther !== 'Nonaktif') {
                                throw new Error('Nama program sudah digunakan.');
                            }
                        }
                    }
                }
            }
            if (hasEvent) {
                var EVENT_VALID = ['ANGGOTA_BARU_AKTIF', 'ULANG_TAHUN_ANGGOTA'];
                var evPatch = String(patch.event_pemicu == null ? '' : patch.event_pemicu).trim();
                if (mekanismeNow === 'EVENT_OTOMATIS') {
                    if (EVENT_VALID.indexOf(evPatch) === -1) {
                        throw new Error('Event pemicu harus salah satu dari: ANGGOTA_BARU_AKTIF, ULANG_TAHUN_ANGGOTA.');
                    }
                } else {
                    if (evPatch !== '') {
                        throw new Error('Event pemicu hanya berlaku untuk mekanisme EVENT_OTOMATIS.');
                    }
                }
            }
            if (hasKuotaP) {
                var kpPatch = Number(patch.kuota_program);
                var diterbitkan = 0;
                try {
                    diterbitkan = hitungVoucherDariProgram_(ss, idIn);
                } catch (_eHit) {
                    diterbitkan = 0;
                }
                if (kpPatch !== 0 && kpPatch < diterbitkan) {
                    throw new Error('Kuota baru tidak boleh lebih kecil dari voucher yang sudah diterbitkan.');
                }
            }
            if (hasStatus) {
                if (statusPatch === 'Draft' && statusBefore !== 'Draft') {
                    throw new Error('Transisi status ke "Draft" tidak diizinkan.');
                }
                if (statusBefore === 'Selesai' && statusPatch !== 'Selesai') {
                    throw new Error('Program berstatus "Selesai" tidak dapat diubah statusnya.');
                }
                if (statusPatch === 'Aktif' && statusBefore !== 'Aktif') {
                    var dtMulai = null;
                    var dtSelesai = null;
                    try {
                        dtMulai = (tglMulaiPatchDate !== null)
                            ? tglMulaiPatchDate
                            : parseTglIso_(tglMulaiBefore);
                    } catch (_eM) {
                        throw new Error('Tanggal program tidak sesuai untuk diaktifkan.');
                    }
                    try {
                        dtSelesai = (tglSelesaiPatchDate !== null)
                            ? tglSelesaiPatchDate
                            : parseTglIso_(tglSelesaiBefore);
                    } catch (_eS) {
                        throw new Error('Tanggal program tidak sesuai untuk diaktifkan.');
                    }
                    var todayMs;
                    try {
                        todayMs = parseTglIso_(formatTglIso_(new Date())).getTime();
                    } catch (_eT) {
                        todayMs = (new Date()).getTime();
                    }
                    var msMulai = dtMulai.getTime();
                    var msSelesai = dtSelesai.getTime();
                    if (!(msMulai <= todayMs && todayMs <= msSelesai)) {
                        throw new Error('Tanggal program tidak sesuai untuk diaktifkan.');
                    }
                }
            }
            var fieldDiubah = [];
            var nowStr = formatTanggal(new Date(), false, true);
            if (hasNama) {
                var namaAfter = String(patch.nama_program).trim();
                if (namaAfter !== namaBefore) {
                    if (iNama === -1) throw new Error('Kolom Nama_Program tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iNama + 1).setValue(namaAfter);
                    fieldDiubah.push({ nama: 'Nama_Program', sebelum: namaBefore, sesudah: namaAfter });
                }
            }
            if (hasNilai) {
                var nilaiAfter = Number(patch.nilai_diskon);
                var nilaiBeforeNum = (function () { var n = Number(nilaiBefore); return isFinite(n) ? n : nilaiBefore; })();
                if (nilaiAfter !== nilaiBeforeNum) {
                    if (iNilai === -1) throw new Error('Kolom Nilai_Diskon tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iNilai + 1).setValue(nilaiAfter);
                    fieldDiubah.push({ nama: 'Nilai_Diskon', sebelum: nilaiBeforeNum, sesudah: nilaiAfter });
                }
            }
            if (hasMasa) {
                var masaAfter = Number(patch.masa_berlaku_hari);
                var masaBeforeNum = (function () { var n = Number(masaBefore); return isFinite(n) ? n : masaBefore; })();
                if (masaAfter !== masaBeforeNum) {
                    if (iMasa === -1) throw new Error('Kolom Masa_Berlaku_Hari tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iMasa + 1).setValue(masaAfter);
                    fieldDiubah.push({ nama: 'Masa_Berlaku_Hari', sebelum: masaBeforeNum, sesudah: masaAfter });
                }
            }
            if (hasSyarat) {
                var syaratAfter = (patch.syarat_ketentuan == null) ? '' : String(patch.syarat_ketentuan);
                if (syaratAfter !== syaratBefore) {
                    if (iSyarat === -1) throw new Error('Kolom Syarat_Ketentuan tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iSyarat + 1).setValue(syaratAfter);
                    fieldDiubah.push({ nama: 'Syarat_Ketentuan', sebelum: syaratBefore, sesudah: syaratAfter });
                }
            }
            if (hasKriteria) {
                if (kriteriaBeforeRaw !== kriteriaRoleJson) {
                    if (iKriteria === -1) throw new Error('Kolom Kriteria_Role tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iKriteria + 1).setValue(kriteriaRoleJson);
                    fieldDiubah.push({ nama: 'Kriteria_Role', sebelum: kriteriaBeforeRaw, sesudah: kriteriaRoleJson });
                }
            }
            if (hasKuotaP) {
                var kpAfter = Number(patch.kuota_program);
                var kpBeforeNum = (function () { var n = Number(kuotaPBefore); return isFinite(n) ? n : kuotaPBefore; })();
                if (kpAfter !== kpBeforeNum) {
                    if (iKuotaP === -1) throw new Error('Kolom Kuota_Program tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iKuotaP + 1).setValue(kpAfter);
                    fieldDiubah.push({ nama: 'Kuota_Program', sebelum: kpBeforeNum, sesudah: kpAfter });
                }
            }
            if (hasKuotaPerA) {
                var kpaAfter = Number(patch.kuota_per_anggota);
                var kpaBeforeNum = (function () { var n = Number(kuotaPerABefore); return isFinite(n) ? n : kuotaPerABefore; })();
                if (kpaAfter !== kpaBeforeNum) {
                    if (iKuotaPerA === -1) throw new Error('Kolom Kuota_Per_Anggota tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iKuotaPerA + 1).setValue(kpaAfter);
                    fieldDiubah.push({ nama: 'Kuota_Per_Anggota', sebelum: kpaBeforeNum, sesudah: kpaAfter });
                }
            }
            if (hasTglMulai) {
                var tmAfter = formatTglIso_(tglMulaiPatchDate);
                if (tmAfter !== tglMulaiBefore) {
                    if (iTglMulai === -1) throw new Error('Kolom Tgl_Mulai tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iTglMulai + 1).setValue(tmAfter);
                    fieldDiubah.push({ nama: 'Tgl_Mulai', sebelum: tglMulaiBefore, sesudah: tmAfter });
                }
            }
            if (hasTglSelesai) {
                var tsAfter = formatTglIso_(tglSelesaiPatchDate);
                if (tsAfter !== tglSelesaiBefore) {
                    if (iTglSelesai === -1) throw new Error('Kolom Tgl_Selesai tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iTglSelesai + 1).setValue(tsAfter);
                    fieldDiubah.push({ nama: 'Tgl_Selesai', sebelum: tglSelesaiBefore, sesudah: tsAfter });
                }
            }
            if (hasEvent) {
                var evAfter = String(patch.event_pemicu == null ? '' : patch.event_pemicu).trim();
                if (evAfter !== eventBefore) {
                    if (iEvent === -1) throw new Error('Kolom Event_Pemicu tidak ditemukan.');
                    sPv.getRange(rowIdxAbs, iEvent + 1).setValue(evAfter);
                    fieldDiubah.push({ nama: 'Event_Pemicu', sebelum: eventBefore, sesudah: evAfter });
                }
            }
            if (hasStatus) {
                if (statusPatch !== statusBefore) {
                    sPv.getRange(rowIdxAbs, iStatus + 1).setValue(statusPatch);
                    fieldDiubah.push({ nama: 'Status_Program', sebelum: statusBefore, sesudah: statusPatch });
                }
            }
            if (hasPrgMinBelanja) {
                var iMbPrg = H.indexOf('Min_Belanja');
                if (iMbPrg !== -1) {
                    var mbPrgAfter = _validasiMinBelanjaPayload_(patch.min_belanja);
                    var mbPrgBefore = (rowData[iMbPrg] != null) ? Number(rowData[iMbPrg]) || 0 : 0;
                    if (mbPrgAfter !== mbPrgBefore) {
                        sPv.getRange(rowIdxAbs, iMbPrg + 1).setValue(mbPrgAfter);
                        fieldDiubah.push({ nama: 'Min_Belanja', sebelum: mbPrgBefore, sesudah: mbPrgAfter });
                    }
                }
            }
            if (hasPrgKatBerlaku) {
                var iKbPrg = H.indexOf('Kategori_Berlaku');
                if (iKbPrg !== -1) {
                    var kbPrgAfter = _validasiKategoriBerlakuPayload_(patch.kategori_berlaku);
                    var kbPrgBefore = String(rowData[iKbPrg] == null ? 'SEMUA' : rowData[iKbPrg]);
                    if (kbPrgAfter !== kbPrgBefore) {
                        sPv.getRange(rowIdxAbs, iKbPrg + 1).setValue(kbPrgAfter);
                        fieldDiubah.push({ nama: 'Kategori_Berlaku', sebelum: kbPrgBefore, sesudah: kbPrgAfter });
                    }
                }
            }
            if (fieldDiubah.length > 0) {
                sPv.getRange(rowIdxAbs, iTglUpdate + 1).setValue(nowStr);
            }
            return {
                idProgram: idIn,
                fieldDiubah: fieldDiubah
            };
        }, 10000);
        try {
            var detailJson = JSON.stringify({
                ID_Program: hasil.idProgram,
                fieldDiubah: hasil.fieldDiubah
            });
            logAktivitas_(sesi, 'PROGRAM_EDIT', 'Voucher', detailJson, 'Sukses');
        } catch (exLog) {
            Logger.log('updateProgramVoucher: logAktivitas_ gagal — ' +
                (exLog && exLog.message ? exLog.message : exLog));
        }
        return {
            success: true,
            data: {
                idProgram: hasil.idProgram,
                fieldDiubah: hasil.fieldDiubah
            }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            try {
                logAktivitas_(sesi, 'PROGRAM_EDIT', 'Voucher',
                    'Gagal update program voucher: ' + msg, 'Gagal');
            } catch (_ignored) { }
        }
        return { success: false, message: msg };
    }
}
function aktifkanProgramVoucher(tok, idProgram) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_voucher');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: aktifkanProgramVoucher | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idIn = String(idProgram == null ? '' : idProgram).trim();
        if (idIn === '') {
            throw new Error('ID program wajib diisi.');
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var hasil = withLock_(function () {
            var sPv = ss.getSheetByName('Program_Voucher');
            if (!sPv) {
                throw new Error('Sheet Program_Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
            }
            var lastCol = sPv.getLastColumn();
            if (lastCol < 1 || sPv.getLastRow() < 2) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var raw = sPv.getRange(1, 1, sPv.getLastRow(), lastCol).getValues();
            var H = raw[0].map(function (h) { return String(h).trim(); });
            var iIdProg = H.indexOf('ID_Program');
            var iStatus = H.indexOf('Status_Program');
            var iTglMulai = H.indexOf('Tgl_Mulai');
            var iTglSelesai = H.indexOf('Tgl_Selesai');
            var iTglUpdate = H.indexOf('Tgl_Update');
            if (iIdProg === -1 || iStatus === -1 ||
                iTglMulai === -1 || iTglSelesai === -1 || iTglUpdate === -1) {
                throw new Error('Header sheet Program_Voucher tidak lengkap.');
            }
            var idUpper = idIn.toUpperCase();
            var rowIdxAbs = -1;
            var rowData = null;
            for (var r = 1; r < raw.length; r++) {
                var idRow = String(raw[r][iIdProg] == null ? '' : raw[r][iIdProg]).trim();
                if (idRow.toUpperCase() === idUpper) {
                    rowIdxAbs = r + 1;
                    rowData = raw[r];
                    break;
                }
            }
            if (rowIdxAbs === -1) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var statusBefore = String(rowData[iStatus] == null ? '' : rowData[iStatus]).trim();
            var tglMulaiRaw = rowData[iTglMulai];
            var tglSelesaiRaw = rowData[iTglSelesai];
            var tglMulaiStr = (tglMulaiRaw instanceof Date && !isNaN(tglMulaiRaw.getTime()))
                ? formatTglIso_(tglMulaiRaw)
                : String(tglMulaiRaw == null ? '' : tglMulaiRaw).trim();
            var tglSelesaiStr = (tglSelesaiRaw instanceof Date && !isNaN(tglSelesaiRaw.getTime()))
                ? formatTglIso_(tglSelesaiRaw)
                : String(tglSelesaiRaw == null ? '' : tglSelesaiRaw).trim();
            if (statusBefore !== 'Draft' && statusBefore !== 'Nonaktif') {
                throw new Error('Program tidak dapat diaktifkan dari status ' + statusBefore + '.');
            }
            var dtMulai, dtSelesai;
            try {
                dtMulai = parseTglIso_(tglMulaiStr);
                dtSelesai = parseTglIso_(tglSelesaiStr);
            } catch (_eParse) {
                throw new Error('Tanggal program tidak sesuai untuk diaktifkan.');
            }
            var todayMs;
            try {
                todayMs = parseTglIso_(formatTglIso_(new Date())).getTime();
            } catch (_eToday) {
                todayMs = (new Date()).getTime();
            }
            var msMulai = dtMulai.getTime();
            var msSelesai = dtSelesai.getTime();
            if (!(msMulai <= todayMs && todayMs <= msSelesai)) {
                throw new Error('Tanggal program tidak sesuai untuk diaktifkan.');
            }
            var nowStr = formatTanggal(new Date(), false, true);
            sPv.getRange(rowIdxAbs, iStatus + 1).setValue('Aktif');
            sPv.getRange(rowIdxAbs, iTglUpdate + 1).setValue(nowStr);
            return {
                idProgram: idIn,
                statusSebelum: statusBefore
            };
        }, 10000);
        try {
            var detailJson = JSON.stringify({
                ID_Program: hasil.idProgram,
                status_sebelum: hasil.statusSebelum
            });
            logAktivitas_(sesi, 'PROGRAM_AKTIFKAN', 'Voucher', detailJson, 'Sukses');
        } catch (exLog) {
            Logger.log('aktifkanProgramVoucher: logAktivitas_ gagal — ' +
                (exLog && exLog.message ? exLog.message : exLog));
        }
        return {
            success: true,
            data: {
                idProgram: hasil.idProgram,
                statusProgram: 'Aktif'
            }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            try {
                logAktivitas_(sesi, 'PROGRAM_AKTIFKAN', 'Voucher',
                    'Gagal aktifkan program voucher: ' + msg, 'Gagal');
            } catch (_ignored) { }
        }
        return { success: false, message: msg };
    }
}
function nonaktifkanProgramVoucher(tok, idProgram) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_voucher');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: nonaktifkanProgramVoucher | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idIn = String(idProgram == null ? '' : idProgram).trim();
        if (idIn === '') {
            throw new Error('ID program wajib diisi.');
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var hasil = withLock_(function () {
            var sPv = ss.getSheetByName('Program_Voucher');
            if (!sPv) {
                throw new Error('Sheet Program_Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
            }
            var lastCol = sPv.getLastColumn();
            if (lastCol < 1 || sPv.getLastRow() < 2) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var raw = sPv.getRange(1, 1, sPv.getLastRow(), lastCol).getValues();
            var H = raw[0].map(function (h) { return String(h).trim(); });
            var iIdProg = H.indexOf('ID_Program');
            var iStatus = H.indexOf('Status_Program');
            var iTglUpdate = H.indexOf('Tgl_Update');
            if (iIdProg === -1 || iStatus === -1 || iTglUpdate === -1) {
                throw new Error('Header sheet Program_Voucher tidak lengkap.');
            }
            var idUpper = idIn.toUpperCase();
            var rowIdxAbs = -1;
            var rowData = null;
            for (var r = 1; r < raw.length; r++) {
                var idRow = String(raw[r][iIdProg] == null ? '' : raw[r][iIdProg]).trim();
                if (idRow.toUpperCase() === idUpper) {
                    rowIdxAbs = r + 1;
                    rowData = raw[r];
                    break;
                }
            }
            if (rowIdxAbs === -1) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var statusBefore = String(rowData[iStatus] == null ? '' : rowData[iStatus]).trim();
            if (statusBefore !== 'Aktif') {
                throw new Error('Program hanya dapat dinonaktifkan dari status Aktif.');
            }
            var nowStr = formatTanggal(new Date(), false, true);
            sPv.getRange(rowIdxAbs, iStatus + 1).setValue('Nonaktif');
            sPv.getRange(rowIdxAbs, iTglUpdate + 1).setValue(nowStr);
            return {
                idProgram: idIn
            };
        }, 10000);
        try {
            var detailJson = JSON.stringify({
                ID_Program: hasil.idProgram,
                status_sebelum: 'Aktif'
            });
            logAktivitas_(sesi, 'PROGRAM_NONAKTIFKAN', 'Voucher', detailJson, 'Sukses');
        } catch (exLog) {
            Logger.log('nonaktifkanProgramVoucher: logAktivitas_ gagal — ' +
                (exLog && exLog.message ? exLog.message : exLog));
        }
        return {
            success: true,
            data: {
                idProgram: hasil.idProgram,
                statusProgram: 'Nonaktif'
            }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            try {
                logAktivitas_(sesi, 'PROGRAM_NONAKTIFKAN', 'Voucher',
                    'Gagal nonaktifkan program voucher: ' + msg, 'Gagal');
            } catch (_ignored) { }
        }
        return { success: false, message: msg };
    }
}
function hapusProgramVoucher(tok, idProgram) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_voucher');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: hapusProgramVoucher | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idIn = String(idProgram == null ? '' : idProgram).trim();
        if (idIn === '') {
            throw new Error('ID program wajib diisi.');
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var hasil = withLock_(function () {
            var sPv = ss.getSheetByName('Program_Voucher');
            if (!sPv) {
                throw new Error('Sheet Program_Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
            }
            var lastCol = sPv.getLastColumn();
            if (lastCol < 1 || sPv.getLastRow() < 2) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var raw = sPv.getRange(1, 1, sPv.getLastRow(), lastCol).getValues();
            var H = raw[0].map(function (h) { return String(h).trim(); });
            var iIdProg = H.indexOf('ID_Program');
            var iNama = H.indexOf('Nama_Program');
            var iStatus = H.indexOf('Status_Program');
            var iVcDiterbit = H.indexOf('Voucher_Diterbitkan');
            if (iIdProg === -1 || iNama === -1 || iStatus === -1 || iVcDiterbit === -1) {
                throw new Error('Header sheet Program_Voucher tidak lengkap.');
            }
            var idUpper = idIn.toUpperCase();
            var rowIdxAbs = -1;
            var rowData = null;
            for (var r = 1; r < raw.length; r++) {
                var idRow = String(raw[r][iIdProg] == null ? '' : raw[r][iIdProg]).trim();
                if (idRow.toUpperCase() === idUpper) {
                    rowIdxAbs = r + 1;
                    rowData = raw[r];
                    break;
                }
            }
            if (rowIdxAbs === -1) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var namaBefore = String(rowData[iNama] == null ? '' : rowData[iNama]).trim();
            var statusBefore = String(rowData[iStatus] == null ? '' : rowData[iStatus]).trim();
            var diterbitkanCounter = 0;
            var rawCounter = rowData[iVcDiterbit];
            if (rawCounter != null && rawCounter !== '') {
                var nC = Number(rawCounter);
                diterbitkanCounter = isFinite(nC) ? nC : 0;
            }
            var diterbitkanAktual = 0;
            try {
                diterbitkanAktual = hitungVoucherDariProgram_(ss, idIn);
            } catch (_eHit) {
                diterbitkanAktual = 0;
            }
            if (diterbitkanCounter > 0 || diterbitkanAktual > 0) {
                throw new Error('Program tidak dapat dihapus karena sudah pernah menerbitkan voucher. Gunakan operasi nonaktifkan.');
            }
            sPv.deleteRow(rowIdxAbs);
            return {
                idProgram: idIn,
                namaProgram: namaBefore,
                statusSebelum: statusBefore
            };
        }, 10000);
        try {
            var detailJson = JSON.stringify({
                ID_Program: hasil.idProgram,
                Status_sebelum: hasil.statusSebelum,
                Nama_Program: hasil.namaProgram
            });
            logAktivitas_(sesi, 'PROGRAM_HAPUS', 'Voucher', detailJson, 'Sukses');
        } catch (exLog) {
            Logger.log('hapusProgramVoucher: logAktivitas_ gagal — ' +
                (exLog && exLog.message ? exLog.message : exLog));
        }
        return {
            success: true,
            data: {
                idProgram: hasil.idProgram
            }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            try {
                logAktivitas_(sesi, 'PROGRAM_HAPUS', 'Voucher',
                    'Gagal hapus program voucher: ' + msg, 'Gagal');
            } catch (_ignored) { }
        }
        return { success: false, message: msg };
    }
}
function distribusikanProgramVoucher(tok, idProgram) {
    var sesi = null;
    try {
        try {
            sesi = cekIzin(tok, 'kelola_voucher');
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: distribusikanProgramVoucher | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idIn = String(idProgram == null ? '' : idProgram).trim();
        if (idIn === '') {
            throw new Error('ID program wajib diisi.');
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        try {
            sinkronkanStatusProgramSelesai_(ss);
        } catch (_eSync) {
        }
        var hasil = withLock_(function () {
            var sPv = ss.getSheetByName('Program_Voucher');
            if (!sPv) {
                throw new Error('Sheet Program_Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
            }
            var lastColPv = sPv.getLastColumn();
            if (lastColPv < 1 || sPv.getLastRow() < 2) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var rawPv = sPv.getRange(1, 1, sPv.getLastRow(), lastColPv).getValues();
            var Hpv = rawPv[0].map(function (h) { return String(h).trim(); });
            var iIdProg = Hpv.indexOf('ID_Program');
            var iStatusPrg = Hpv.indexOf('Status_Program');
            var iMekanisme = Hpv.indexOf('Mekanisme_Distribusi');
            var iVcDiterbit = Hpv.indexOf('Voucher_Diterbitkan');
            var iTglUpdate = Hpv.indexOf('Tgl_Update');
            if (iIdProg === -1 || iStatusPrg === -1 || iMekanisme === -1 ||
                iVcDiterbit === -1 || iTglUpdate === -1) {
                throw new Error('Header sheet Program_Voucher tidak lengkap.');
            }
            var idUpper = idIn.toUpperCase();
            var rowIdxAbs = -1;
            var rowProg = null;
            for (var r = 1; r < rawPv.length; r++) {
                var idRow = String(rawPv[r][iIdProg] == null ? '' : rawPv[r][iIdProg]).trim();
                if (idRow.toUpperCase() === idUpper) {
                    rowIdxAbs = r + 1;
                    rowProg = rawPv[r];
                    break;
                }
            }
            if (rowIdxAbs === -1) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var statusProgram = String(rowProg[iStatusPrg] == null ? '' : rowProg[iStatusPrg]).trim();
            var mekanisme = String(rowProg[iMekanisme] == null ? '' : rowProg[iMekanisme]).trim();
            if (statusProgram !== 'Aktif') {
                throw new Error('Program tidak dalam status Aktif.');
            }
            if (mekanisme !== 'DISTRIBUSI_LANGSUNG') {
                throw new Error('Distribusi langsung hanya berlaku untuk mekanisme ' +
                    'DISTRIBUSI_LANGSUNG. Mekanisme saat ini: ' + mekanisme + '.');
            }
            var prog = {};
            for (var hh = 0; hh < Hpv.length; hh++) {
                prog[Hpv[hh]] = rowProg[hh];
            }
            var counterAwal = (function () {
                var n = Number(rowProg[iVcDiterbit]);
                return isFinite(n) ? n : 0;
            })();
            var kuotaProgram = (function () {
                var n = Number(prog['Kuota_Program']);
                return isFinite(n) ? n : 0;
            })();
            var kuotaPerAnggota = (function () {
                var n = Number(prog['Kuota_Per_Anggota']);
                return isFinite(n) ? n : 0;
            })();
            var sA = ss.getSheetByName('Anggota');
            if (!sA) {
                throw new Error('Sheet Anggota tidak ditemukan. Jalankan setupSpreadsheet().');
            }
            var rowsAnggota = [];
            try {
                if (sA.getLastRow() >= 2) {
                    rowsAnggota = sheetToObjects(sA);
                }
            } catch (eRead) {
                throw new Error('Gagal membaca sheet Anggota: ' + eRead.message);
            }
            var kandidat = [];
            for (var i = 0; i < rowsAnggota.length; i++) {
                var ang = rowsAnggota[i];
                var statusAng = String(ang['Status'] == null ? '' : ang['Status']).trim();
                if (statusAng !== 'Aktif') continue;
                try {
                    if (!kriteriaPenerimaCocok_(prog, ang)) continue;
                } catch (_eKr) {
                    continue;
                }
                kandidat.push({
                    id: String(ang['ID_Anggota'] == null ? '' : ang['ID_Anggota']).trim(),
                    nama: String(ang['Nama_Lengkap'] == null ? '' : ang['Nama_Lengkap']).trim(),
                    tglDaftar: String(ang['Tgl_Daftar'] == null ? '' : ang['Tgl_Daftar']).trim()
                });
            }
            kandidat.sort(function (a, b) {
                var da = parseTanggalVoucher_(a.tglDaftar);
                var db = parseTanggalVoucher_(b.tglDaftar);
                var ta = da ? da.getTime() : NaN;
                var tb = db ? db.getTime() : NaN;
                var aValid = !isNaN(ta);
                var bValid = !isNaN(tb);
                if (aValid && bValid) {
                    if (ta !== tb) return ta - tb;
                } else if (aValid && !bValid) {
                    return -1;
                } else if (!aValid && bValid) {
                    return 1;
                }
                if (a.id < b.id) return -1;
                if (a.id > b.id) return 1;
                return 0;
            });
            var diterbitkanAktual = 0;
            try {
                diterbitkanAktual = hitungVoucherDariProgram_(ss, idIn);
            } catch (_eHit) {
                diterbitkanAktual = 0;
            }
            var sisaKuotaProgram = (kuotaProgram === 0)
                ? Infinity
                : Math.max(0, kuotaProgram - diterbitkanAktual);
            var berhasil = [];
            var dilewati = [];
            var gagal = [];
            for (var k = 0; k < kandidat.length; k++) {
                var ka = kandidat[k];
                var sudahPunya = 0;
                try {
                    sudahPunya = hitungVoucherProgramAnggota_(ss, idIn, ka.id);
                } catch (_eA) {
                    sudahPunya = 0;
                }
                if (kuotaPerAnggota > 0 && sudahPunya >= kuotaPerAnggota) {
                    dilewati.push({ idAnggota: ka.id, alasan: 'kuota per anggota tercapai' });
                    continue;
                }
                if (sisaKuotaProgram <= 0) {
                    dilewati.push({ idAnggota: ka.id, alasan: 'kuota program habis' });
                    continue;
                }
                try {
                    var vc = terbitkanVoucherProgram_(ss, prog, { id: ka.id, nama: ka.nama });
                    berhasil.push({ idAnggota: ka.id, kode: vc.kode });
                    if (sisaKuotaProgram !== Infinity) sisaKuotaProgram -= 1;
                    try {
                        tambahNotifikasiInternal_(ss, ka.id, '🎁 Voucher Diterima',
                            'Anda menerima voucher "' + (vc.kode) + '" dari program "' +
                            String(prog['Nama_Program'] == null ? '' : prog['Nama_Program']).trim() +
                            '".', 'INFO');
                    } catch (_eN) {
                    }
                } catch (eTerbit) {
                    gagal.push({
                        idAnggota: ka.id,
                        error: (eTerbit && eTerbit.message) ? eTerbit.message : String(eTerbit)
                    });
                }
            }
            var counterDriftError = null;
            if (berhasil.length > 0) {
                try {
                    var counterBaru = counterAwal + berhasil.length;
                    sPv.getRange(rowIdxAbs, iVcDiterbit + 1).setValue(counterBaru);
                    sPv.getRange(rowIdxAbs, iTglUpdate + 1)
                        .setValue(formatTanggal(new Date(), false, true));
                } catch (eCounter) {
                    counterDriftError = (eCounter && eCounter.message) ? eCounter.message : String(eCounter);
                    Logger.log('distribusikanProgramVoucher: gagal update Voucher_Diterbitkan — ' + counterDriftError);
                }
            }
            return {
                idProgram: idIn,
                namaProgram: String(prog['Nama_Program'] == null ? '' : prog['Nama_Program']).trim(),
                totalTarget: kandidat.length,
                berhasil: berhasil,
                dilewati: dilewati,
                gagal: gagal,
                counterDriftError: counterDriftError
            };
        }, 60000);
        if (hasil.counterDriftError) {
            try {
                var driftJson = JSON.stringify({
                    ID_Program: hasil.idProgram,
                    deltaSeharusnya: hasil.berhasil.length,
                    error: hasil.counterDriftError
                });
                logAktivitas_(sesi, 'PROGRAM_DISTRIBUSI_COUNTER_DRIFT', 'Voucher',
                    driftJson, 'Gagal');
            } catch (_exDrift) {
            }
        }
        try {
            var detailJson = JSON.stringify({
                ID_Program: hasil.idProgram,
                Nama_Program: hasil.namaProgram,
                target: hasil.totalTarget,
                berhasil: hasil.berhasil.length,
                dilewati: hasil.dilewati.length,
                gagal: hasil.gagal.length
            });
            logAktivitas_(sesi, 'PROGRAM_DISTRIBUSI', 'Voucher', detailJson, 'Sukses');
        } catch (exLog) {
            Logger.log('distribusikanProgramVoucher: logAktivitas_ gagal — ' +
                (exLog && exLog.message ? exLog.message : exLog));
        }
        return {
            success: true,
            data: {
                idProgram: hasil.idProgram,
                namaProgram: hasil.namaProgram,
                totalTarget: hasil.totalTarget,
                jumlahBerhasil: hasil.berhasil.length,
                jumlahDilewati: hasil.dilewati.length,
                jumlahGagal: hasil.gagal.length,
                berhasil: hasil.berhasil,
                dilewati: hasil.dilewati,
                gagal: hasil.gagal
            }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            try {
                logAktivitas_(sesi, 'PROGRAM_DISTRIBUSI', 'Voucher',
                    'Gagal distribusi program voucher: ' + msg, 'Gagal');
            } catch (_ignored) { }
        }
        return { success: false, message: msg };
    }
}
function klaimProgramVoucher(tok, idProgram) {
    var sesi = null;
    try {
        try {
            sesi = cekAuth(tok);
        } catch (eAuth) {
            var sesiPartial = ambilSesi(tok);
            logAktivitas_(sesiPartial, 'OTORISASI_DITOLAK', 'Voucher',
                'Operasi: klaimProgramVoucher | alasan: ' +
                (eAuth && eAuth.message ? eAuth.message : eAuth), 'Gagal');
            return { success: false, message: eAuth.message };
        }
        var idIn = String(idProgram == null ? '' : idProgram).trim();
        if (idIn === '') {
            throw new Error('ID program wajib diisi.');
        }
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var idAnggota = String(sesi && sesi.id != null ? sesi.id : '').trim();
        if (idAnggota === '') {
            throw new Error('Anggota tidak aktif.');
        }
        var anggota = cariAnggotaAktif_(ss, idAnggota);
        if (!anggota) {
            throw new Error('Anggota tidak aktif.');
        }
        try {
            sinkronkanStatusProgramSelesai_(ss);
        } catch (_eSync) {
        }
        var hasil = withLock_(function () {
            var sPv = ss.getSheetByName('Program_Voucher');
            if (!sPv) {
                throw new Error('Sheet Program_Voucher tidak ditemukan. Jalankan setupSpreadsheet().');
            }
            var lastColPv = sPv.getLastColumn();
            if (lastColPv < 1 || sPv.getLastRow() < 2) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var rawPv = sPv.getRange(1, 1, sPv.getLastRow(), lastColPv).getValues();
            var Hpv = rawPv[0].map(function (h) { return String(h).trim(); });
            var iIdProg = Hpv.indexOf('ID_Program');
            var iStatusPrg = Hpv.indexOf('Status_Program');
            var iMekanisme = Hpv.indexOf('Mekanisme_Distribusi');
            var iVcDiterbit = Hpv.indexOf('Voucher_Diterbitkan');
            var iTglUpdate = Hpv.indexOf('Tgl_Update');
            if (iIdProg === -1 || iStatusPrg === -1 || iMekanisme === -1 ||
                iVcDiterbit === -1 || iTglUpdate === -1) {
                throw new Error('Header sheet Program_Voucher tidak lengkap.');
            }
            var idUpper = idIn.toUpperCase();
            var rowIdxAbs = -1;
            var rowProg = null;
            for (var r = 1; r < rawPv.length; r++) {
                var idRow = String(rawPv[r][iIdProg] == null ? '' : rawPv[r][iIdProg]).trim();
                if (idRow.toUpperCase() === idUpper) {
                    rowIdxAbs = r + 1;
                    rowProg = rawPv[r];
                    break;
                }
            }
            if (rowIdxAbs === -1) {
                throw new Error('Program voucher "' + idIn + '" tidak ditemukan.');
            }
            var prog = {};
            for (var hh = 0; hh < Hpv.length; hh++) {
                prog[Hpv[hh]] = rowProg[hh];
            }
            var statusProgram = String(prog['Status_Program'] == null ? '' : prog['Status_Program']).trim();
            var mekanisme = String(prog['Mekanisme_Distribusi'] == null ? '' : prog['Mekanisme_Distribusi']).trim();
            var namaProgram = String(prog['Nama_Program'] == null ? '' : prog['Nama_Program']).trim();
            var tglMulai = String(prog['Tgl_Mulai'] == null ? '' : prog['Tgl_Mulai']).trim();
            var tglSelesai = String(prog['Tgl_Selesai'] == null ? '' : prog['Tgl_Selesai']).trim();
            if (statusProgram !== 'Aktif' || mekanisme !== 'KLAIM_MANDIRI') {
                throw new Error('Program tidak tersedia untuk klaim.');
            }
            var dalamPeriode = false;
            try {
                dalamPeriode = dalamPeriodeProgram_(prog, new Date());
            } catch (_ePer) {
                dalamPeriode = false;
            }
            if (!dalamPeriode) {
                throw new Error('Program tidak dalam periode aktif (berlaku ' +
                    tglMulai + ' – ' + tglSelesai + ').');
            }
            var anggotaUntukKriteria = {
                Role: anggota.role,
                role: anggota.role
            };
            if (!kriteriaPenerimaCocok_(prog, anggotaUntukKriteria)) {
                throw new Error('Anda tidak memenuhi kriteria penerima program ini.');
            }
            var kuotaPerAnggota = (function () {
                var n = Number(prog['Kuota_Per_Anggota']);
                return isFinite(n) ? n : 0;
            })();
            var sudahPunya = 0;
            try {
                sudahPunya = hitungVoucherProgramAnggota_(ss, idIn, idAnggota);
            } catch (_eA) {
                sudahPunya = 0;
            }
            if (kuotaPerAnggota > 0 && sudahPunya >= kuotaPerAnggota) {
                throw new Error('Anda sudah mencapai batas klaim untuk program ini.');
            }
            var kuotaProgram = (function () {
                var n = Number(prog['Kuota_Program']);
                return isFinite(n) ? n : 0;
            })();
            var counterAwal = (function () {
                var n = Number(rowProg[iVcDiterbit]);
                return isFinite(n) ? n : 0;
            })();
            if (kuotaProgram > 0 && counterAwal >= kuotaProgram) {
                throw new Error('Kuota program sudah habis.');
            }
            var vc = terbitkanVoucherProgram_(ss, prog,
                { id: idAnggota, nama: anggota.nama });
            var counterBaru = counterAwal + 1;
            sPv.getRange(rowIdxAbs, iVcDiterbit + 1).setValue(counterBaru);
            sPv.getRange(rowIdxAbs, iTglUpdate + 1)
                .setValue(formatTanggal(new Date(), false, true));
            return {
                idProgram: idIn,
                namaProgram: namaProgram,
                kode: vc.kode,
                tipe: vc.tipe,
                nilai: vc.nilai,
                tglExpired: vc.tglExpired
            };
        }, 10000);
        try {
            var detailJson = JSON.stringify({
                ID_Program: hasil.idProgram,
                ID_Anggota: idAnggota,
                Kode_Voucher: hasil.kode
            });
            logAktivitas_(sesi, 'PROGRAM_KLAIM', 'Voucher', detailJson, 'Sukses');
        } catch (exLog) {
            Logger.log('klaimProgramVoucher: logAktivitas_ gagal — ' +
                (exLog && exLog.message ? exLog.message : exLog));
        }
        try {
            var pesanNotif = 'Anda berhasil mengklaim voucher "' + hasil.kode +
                '" dari program "' + hasil.namaProgram + '". Berlaku hingga ' +
                hasil.tglExpired + '.';
            tambahNotifikasiInternal_(ss, idAnggota,
                '🎁 Voucher Berhasil Diklaim', pesanNotif, 'INFO');
        } catch (_eN) {
        }
        return {
            success: true,
            data: {
                idProgram: hasil.idProgram,
                namaProgram: hasil.namaProgram,
                kode: hasil.kode,
                tipe: hasil.tipe,
                nilai: hasil.nilai,
                tglExpired: hasil.tglExpired
            }
        };
    } catch (e) {
        var msg = (e && e.message) ? e.message : String(e);
        if (sesi) {
            try {
                logAktivitas_(sesi, 'PROGRAM_KLAIM', 'Voucher',
                    'Gagal klaim program voucher "' +
                    String(idProgram == null ? '' : idProgram).trim() +
                    '": ' + msg, 'Gagal');
            } catch (_ignored) { }
        }
        return { success: false, message: msg };
    }
}
function idempotenEventBelumDiterbitkan_(ss, idProgram, idAnggota, eventType, tanggalEvent_ddMMyyyy) {
    if (!ss) return false;
    var idProgTrim = String(idProgram == null ? '' : idProgram).trim();
    if (idProgTrim === '') return false;
    var idAngTrim = String(idAnggota == null ? '' : idAnggota).trim();
    if (idAngTrim === '') return false;
    var tglPrefix = String(tanggalEvent_ddMMyyyy == null ? '' : tanggalEvent_ddMMyyyy).trim();
    if (tglPrefix === '') return false;
    var sVc = ss.getSheetByName('Voucher');
    if (!sVc) return true;
    if (sVc.getLastRow() < 2) return true;
    var data;
    try {
        data = sVc.getDataRange().getValues();
    } catch (e) {
        Logger.log('idempotenEventBelumDiterbitkan_: gagal membaca sheet Voucher: ' +
            (e && e.message ? e.message : e));
        return false;
    }
    if (!data || data.length < 2) return true;
    var header = data[0].map(function (h) { return String(h).trim(); });
    var iSumber = header.indexOf('Sumber_Penerbitan');
    var iAnggota = header.indexOf('ID_Anggota');
    var iTglDbt = header.indexOf('Tgl_Dibuat');
    if (iSumber === -1 || iAnggota === -1 || iTglDbt === -1) return true;
    var target = 'PROGRAM:' + idProgTrim;
    for (var r = 1; r < data.length; r++) {
        var sumber = String(data[r][iSumber] == null ? '' : data[r][iSumber]).trim();
        if (sumber !== target) continue;
        var idA = String(data[r][iAnggota] == null ? '' : data[r][iAnggota]).trim();
        if (idA !== idAngTrim) continue;
        var tgl = String(data[r][iTglDbt] == null ? '' : data[r][iTglDbt]).trim();
        if (tgl.indexOf(tglPrefix) === 0) return false;
    }
    return true;
}
function terbitkanVoucherEventAnggotaBaru_(ss, idAnggota, sesiAdmin) {
    try {
        if (!ss) return;
        var idAngTrim = String(idAnggota == null ? '' : idAnggota).trim();
        if (idAngTrim === '') return;
        var anggota = null;
        try {
            anggota = cariAnggotaAktif_(ss, idAngTrim);
        } catch (_eAng) {
            anggota = null;
        }
        if (!anggota) return;
        try { sinkronkanStatusProgramSelesai_(ss); } catch (_eSync) { }
        var sPv = ss.getSheetByName('Program_Voucher');
        if (!sPv) return;
        if (sPv.getLastRow() < 2) return;
        var rawPv;
        try {
            rawPv = sPv.getDataRange().getValues();
        } catch (eRead) {
            Logger.log('terbitkanVoucherEventAnggotaBaru_: gagal membaca Program_Voucher: ' +
                (eRead && eRead.message ? eRead.message : eRead));
            return;
        }
        if (!rawPv || rawPv.length < 2) return;
        var Hpv = rawPv[0].map(function (h) { return String(h).trim(); });
        var iIdProg = Hpv.indexOf('ID_Program');
        var iStatusPrg = Hpv.indexOf('Status_Program');
        var iMekanisme = Hpv.indexOf('Mekanisme_Distribusi');
        var iEventPem = Hpv.indexOf('Event_Pemicu');
        var iVcDiterbit = Hpv.indexOf('Voucher_Diterbitkan');
        var iTglUpdate = Hpv.indexOf('Tgl_Update');
        if (iIdProg === -1 || iStatusPrg === -1 || iMekanisme === -1 ||
            iEventPem === -1 || iVcDiterbit === -1 || iTglUpdate === -1) {
            return;
        }
        var now = new Date();
        var today_ddMMyyyy = '';
        try { today_ddMMyyyy = formatTglIso_(now); } catch (_eTgl) { today_ddMMyyyy = ''; }
        if (today_ddMMyyyy === '') return;
        for (var r = 1; r < rawPv.length; r++) {
            var rowProg = rawPv[r];
            var idProgram = String(rowProg[iIdProg] == null ? '' : rowProg[iIdProg]).trim();
            if (idProgram === '') continue;
            var statusProg = String(rowProg[iStatusPrg] == null ? '' : rowProg[iStatusPrg]).trim();
            if (statusProg !== 'Aktif') continue;
            var mekanisme = String(rowProg[iMekanisme] == null ? '' : rowProg[iMekanisme]).trim();
            if (mekanisme !== 'EVENT_OTOMATIS') continue;
            var eventPemicu = String(rowProg[iEventPem] == null ? '' : rowProg[iEventPem]).trim();
            if (eventPemicu !== 'ANGGOTA_BARU_AKTIF') continue;
            var prog = {};
            for (var hh = 0; hh < Hpv.length; hh++) {
                prog[Hpv[hh]] = rowProg[hh];
            }
            var dalamPeriode = false;
            try {
                dalamPeriode = dalamPeriodeProgram_(prog, now);
            } catch (_ePer) {
                dalamPeriode = false;
            }
            if (!dalamPeriode) continue;
            var anggotaUntukKriteria = {
                Role: anggota.role,
                role: anggota.role
            };
            var cocok = false;
            try {
                cocok = kriteriaPenerimaCocok_(prog, anggotaUntukKriteria);
            } catch (_eKri) {
                cocok = false;
            }
            if (!cocok) continue;
            var bolehTerbit = false;
            try {
                bolehTerbit = idempotenEventBelumDiterbitkan_(
                    ss, idProgram, idAngTrim, 'ANGGOTA_BARU_AKTIF', today_ddMMyyyy);
            } catch (_eIdem) {
                bolehTerbit = false;
            }
            if (!bolehTerbit) continue;
            var kuotaProgram = (function () {
                var n = Number(prog['Kuota_Program']);
                return isFinite(n) && n >= 0 ? n : 0;
            })();
            if (kuotaProgram > 0) {
                var sudahTerbitProg = 0;
                try {
                    sudahTerbitProg = hitungVoucherDariProgram_(ss, idProgram);
                } catch (_eHit) {
                    sudahTerbitProg = 0;
                }
                if (sudahTerbitProg >= kuotaProgram) continue;
            }
            var kuotaPerAng = (function () {
                var n = Number(prog['Kuota_Per_Anggota']);
                return isFinite(n) && n > 0 ? n : 1;
            })();
            var sudahPunyaAng = 0;
            try {
                sudahPunyaAng = hitungVoucherProgramAnggota_(ss, idProgram, idAngTrim);
            } catch (_eHitA) {
                sudahPunyaAng = 0;
            }
            if (sudahPunyaAng >= kuotaPerAng) continue;
            try {
                var hasilTerbit = withLock_(function () {
                    var sPvIn = ss.getSheetByName('Program_Voucher');
                    if (!sPvIn) {
                        throw new Error('Sheet Program_Voucher tidak ditemukan.');
                    }
                    var lastColIn = sPvIn.getLastColumn();
                    if (lastColIn < 1 || sPvIn.getLastRow() < 2) {
                        throw new Error('Program voucher "' + idProgram + '" tidak ditemukan.');
                    }
                    var rawIn = sPvIn.getRange(1, 1, sPvIn.getLastRow(), lastColIn).getValues();
                    var HpvIn = rawIn[0].map(function (h) { return String(h).trim(); });
                    var jIdProg = HpvIn.indexOf('ID_Program');
                    var jStatusPrg = HpvIn.indexOf('Status_Program');
                    var jMekanisme = HpvIn.indexOf('Mekanisme_Distribusi');
                    var jEventPem = HpvIn.indexOf('Event_Pemicu');
                    var jVcDiterbit = HpvIn.indexOf('Voucher_Diterbitkan');
                    var jTglUpdate = HpvIn.indexOf('Tgl_Update');
                    if (jIdProg === -1 || jStatusPrg === -1 || jMekanisme === -1 ||
                        jEventPem === -1 || jVcDiterbit === -1 || jTglUpdate === -1) {
                        throw new Error('Header sheet Program_Voucher tidak lengkap.');
                    }
                    var idUpper = idProgram.toUpperCase();
                    var rowIdxAbs = -1;
                    var rowProgIn = null;
                    for (var rr = 1; rr < rawIn.length; rr++) {
                        var idRow = String(rawIn[rr][jIdProg] == null ? '' : rawIn[rr][jIdProg]).trim();
                        if (idRow.toUpperCase() === idUpper) {
                            rowIdxAbs = rr + 1;
                            rowProgIn = rawIn[rr];
                            break;
                        }
                    }
                    if (rowIdxAbs === -1) {
                        throw new Error('Program voucher "' + idProgram + '" tidak ditemukan.');
                    }
                    var statusProgIn = String(rowProgIn[jStatusPrg] == null ? '' : rowProgIn[jStatusPrg]).trim();
                    if (statusProgIn !== 'Aktif') {
                        throw new Error('Program voucher tidak aktif.');
                    }
                    var mekanismeIn = String(rowProgIn[jMekanisme] == null ? '' : rowProgIn[jMekanisme]).trim();
                    if (mekanismeIn !== 'EVENT_OTOMATIS') {
                        throw new Error('Program voucher bukan EVENT_OTOMATIS.');
                    }
                    var eventPemIn = String(rowProgIn[jEventPem] == null ? '' : rowProgIn[jEventPem]).trim();
                    if (eventPemIn !== 'ANGGOTA_BARU_AKTIF') {
                        throw new Error('Event pemicu program berubah.');
                    }
                    var progIn = {};
                    for (var ii = 0; ii < HpvIn.length; ii++) {
                        progIn[HpvIn[ii]] = rowProgIn[ii];
                    }
                    var bolehTerbitIn = idempotenEventBelumDiterbitkan_(
                        ss, idProgram, idAngTrim, 'ANGGOTA_BARU_AKTIF', today_ddMMyyyy);
                    if (!bolehTerbitIn) {
                        return null;
                    }
                    var kuotaProgIn = (function () {
                        var n = Number(progIn['Kuota_Program']);
                        return isFinite(n) && n >= 0 ? n : 0;
                    })();
                    var counterAwalIn = (function () {
                        var n = Number(rowProgIn[jVcDiterbit]);
                        return isFinite(n) && n >= 0 ? n : 0;
                    })();
                    if (kuotaProgIn > 0 && counterAwalIn >= kuotaProgIn) {
                        return null;
                    }
                    var kuotaPerAngIn = (function () {
                        var n = Number(progIn['Kuota_Per_Anggota']);
                        return isFinite(n) && n > 0 ? n : 1;
                    })();
                    var sudahPunyaAngIn = hitungVoucherProgramAnggota_(ss, idProgram, idAngTrim);
                    if (sudahPunyaAngIn >= kuotaPerAngIn) {
                        return null;
                    }
                    var vc = terbitkanVoucherProgram_(ss, progIn,
                        { id: idAngTrim, nama: anggota.nama });
                    var counterBaru = counterAwalIn + 1;
                    sPvIn.getRange(rowIdxAbs, jVcDiterbit + 1).setValue(counterBaru);
                    sPvIn.getRange(rowIdxAbs, jTglUpdate + 1)
                        .setValue(formatTanggal(new Date(), false, true));
                    return {
                        kode: vc.kode,
                        tipe: vc.tipe,
                        nilai: vc.nilai,
                        tglExpired: vc.tglExpired,
                        namaProgram: String(progIn['Nama_Program'] == null ? '' : progIn['Nama_Program']).trim()
                    };
                }, 10000);
                if (hasilTerbit && hasilTerbit.kode) {
                    try {
                        var pesanNotif = 'Selamat! Anda menerima voucher "' + hasilTerbit.kode +
                            '" dari program "' + hasilTerbit.namaProgram + '". Berlaku hingga ' +
                            hasilTerbit.tglExpired + '.';
                        tambahNotifikasiInternal_(ss, idAngTrim,
                            '🎁 Voucher Anggota Baru', pesanNotif, 'INFO');
                    } catch (_eN) {
                    }
                }
            } catch (eTerbit) {
                try {
                    var detailGagal = JSON.stringify({
                        ID_Program: idProgram,
                        ID_Anggota: idAngTrim,
                        event: 'ANGGOTA_BARU_AKTIF',
                        error: (eTerbit && eTerbit.message) ? eTerbit.message : String(eTerbit)
                    });
                    logAktivitas_(sesiAdmin || null, 'EVENT_AUTO_GAGAL', 'Voucher',
                        detailGagal, 'Gagal');
                } catch (_eLog) {
                    Logger.log('terbitkanVoucherEventAnggotaBaru_: logAktivitas_ gagal — ' +
                        (_eLog && _eLog.message ? _eLog.message : _eLog));
                }
            }
        }
    } catch (eOuter) {
        try {
            Logger.log('terbitkanVoucherEventAnggotaBaru_: error luar (ditelan) — ' +
                (eOuter && eOuter.message ? eOuter.message : eOuter));
        } catch (_eIgnored) { }
    }
}
function cekUlangTahunVoucher() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        if (!ss) return;
        try { sinkronkanStatusProgramSelesai_(ss); } catch (_eSync) { }
        var now = new Date();
        var today_ddmm = Utilities.formatDate(now, ZONA_WIB, 'dd/MM');
        var today_ddMMyyyy = '';
        try { today_ddMMyyyy = formatTglIso_(now); } catch (_eTgl) { today_ddMMyyyy = ''; }
        if (today_ddMMyyyy === '') return;
        var sPv = ss.getSheetByName('Program_Voucher');
        if (!sPv) return;
        if (sPv.getLastRow() < 2) return;
        var rawPv;
        try {
            rawPv = sPv.getDataRange().getValues();
        } catch (eRead) {
            Logger.log('cekUlangTahunVoucher: gagal membaca Program_Voucher: ' +
                (eRead && eRead.message ? eRead.message : eRead));
            return;
        }
        if (!rawPv || rawPv.length < 2) return;
        var Hpv = rawPv[0].map(function (h) { return String(h).trim(); });
        var iIdProg = Hpv.indexOf('ID_Program');
        var iStatusPrg = Hpv.indexOf('Status_Program');
        var iMekanisme = Hpv.indexOf('Mekanisme_Distribusi');
        var iEventPem = Hpv.indexOf('Event_Pemicu');
        var iVcDiterbit = Hpv.indexOf('Voucher_Diterbitkan');
        var iTglUpdate = Hpv.indexOf('Tgl_Update');
        if (iIdProg === -1 || iStatusPrg === -1 || iMekanisme === -1 ||
            iEventPem === -1 || iVcDiterbit === -1 || iTglUpdate === -1) {
            return;
        }
        var kandidatProgram = [];
        for (var r = 1; r < rawPv.length; r++) {
            var rowProg = rawPv[r];
            var idProgram = String(rowProg[iIdProg] == null ? '' : rowProg[iIdProg]).trim();
            if (idProgram === '') continue;
            var statusProg = String(rowProg[iStatusPrg] == null ? '' : rowProg[iStatusPrg]).trim();
            if (statusProg !== 'Aktif') continue;
            var mekanisme = String(rowProg[iMekanisme] == null ? '' : rowProg[iMekanisme]).trim();
            if (mekanisme !== 'EVENT_OTOMATIS') continue;
            var eventPemicu = String(rowProg[iEventPem] == null ? '' : rowProg[iEventPem]).trim();
            if (eventPemicu !== 'ULANG_TAHUN_ANGGOTA') continue;
            var prog = {};
            for (var hh = 0; hh < Hpv.length; hh++) {
                prog[Hpv[hh]] = rowProg[hh];
            }
            var dalamPeriode = false;
            try {
                dalamPeriode = dalamPeriodeProgram_(prog, now);
            } catch (_ePer) {
                dalamPeriode = false;
            }
            if (!dalamPeriode) continue;
            kandidatProgram.push({ idProgram: idProgram, prog: prog });
        }
        if (kandidatProgram.length === 0) {
            Logger.log('cekUlangTahunVoucher selesai: tidak ada program ulang tahun aktif (' +
                today_ddmm + ').');
            return;
        }
        var sA = ss.getSheetByName('Anggota');
        if (!sA) return;
        if (sA.getLastRow() < 2) return;
        var anggotaUltah = [];
        try {
            var rowsAng = sheetToObjects(sA);
            for (var ia = 0; ia < rowsAng.length; ia++) {
                var aRow = rowsAng[ia];
                var idA = String(aRow['ID_Anggota'] == null ? '' : aRow['ID_Anggota']).trim();
                if (idA === '') continue;
                var statusA = String(aRow['Status'] == null ? '' : aRow['Status']).trim();
                if (statusA !== 'Aktif') continue;
                var tglLahir = String(aRow['Tgl_Lahir'] == null ? '' : aRow['Tgl_Lahir']).trim();
                if (tglLahir === '') continue;
                var partsLahir = tglLahir.split('/');
                if (partsLahir.length < 2) continue;
                var ddmmLahir = String(partsLahir[0]).padStart(2, '0') + '/' +
                    String(partsLahir[1]).padStart(2, '0');
                if (ddmmLahir !== today_ddmm) continue;
                anggotaUltah.push({
                    id: idA,
                    nama: String(aRow['Nama_Lengkap'] == null ? '' : aRow['Nama_Lengkap']).trim(),
                    role: String(aRow['Role'] == null ? '' : aRow['Role']).trim()
                });
            }
        } catch (eAng) {
            Logger.log('cekUlangTahunVoucher: gagal membaca Anggota: ' +
                (eAng && eAng.message ? eAng.message : eAng));
            return;
        }
        if (anggotaUltah.length === 0) {
            Logger.log('cekUlangTahunVoucher selesai: tidak ada anggota ulang tahun (' +
                today_ddmm + ').');
            return;
        }
        for (var p = 0; p < kandidatProgram.length; p++) {
            var idProgramP = kandidatProgram[p].idProgram;
            var progP = kandidatProgram[p].prog;
            for (var a = 0; a < anggotaUltah.length; a++) {
                var ang = anggotaUltah[a];
                var anggotaUntukKriteria = { Role: ang.role, role: ang.role };
                var cocok = false;
                try {
                    cocok = kriteriaPenerimaCocok_(progP, anggotaUntukKriteria);
                } catch (_eKri) {
                    cocok = false;
                }
                if (!cocok) continue;
                var bolehTerbit = false;
                try {
                    bolehTerbit = idempotenEventBelumDiterbitkan_(
                        ss, idProgramP, ang.id, 'ULANG_TAHUN_ANGGOTA', today_ddMMyyyy);
                } catch (_eIdem) {
                    bolehTerbit = false;
                }
                if (!bolehTerbit) continue;
                var kuotaProgram = (function () {
                    var n = Number(progP['Kuota_Program']);
                    return isFinite(n) && n >= 0 ? n : 0;
                })();
                if (kuotaProgram > 0) {
                    var sudahTerbitProg = 0;
                    try {
                        sudahTerbitProg = hitungVoucherDariProgram_(ss, idProgramP);
                    } catch (_eHit) {
                        sudahTerbitProg = 0;
                    }
                    if (sudahTerbitProg >= kuotaProgram) continue;
                }
                var kuotaPerAng = (function () {
                    var n = Number(progP['Kuota_Per_Anggota']);
                    return isFinite(n) && n > 0 ? n : 1;
                })();
                var sudahPunyaAng = 0;
                try {
                    sudahPunyaAng = hitungVoucherProgramAnggota_(ss, idProgramP, ang.id);
                } catch (_eHitA) {
                    sudahPunyaAng = 0;
                }
                if (sudahPunyaAng >= kuotaPerAng) continue;
                try {
                    var idProgramFix = idProgramP;
                    var angFix = ang;
                    var hasilTerbit = withLock_(function () {
                        var sPvIn = ss.getSheetByName('Program_Voucher');
                        if (!sPvIn) {
                            throw new Error('Sheet Program_Voucher tidak ditemukan.');
                        }
                        var lastColIn = sPvIn.getLastColumn();
                        if (lastColIn < 1 || sPvIn.getLastRow() < 2) {
                            throw new Error('Program voucher "' + idProgramFix + '" tidak ditemukan.');
                        }
                        var rawIn = sPvIn.getRange(1, 1, sPvIn.getLastRow(), lastColIn).getValues();
                        var HpvIn = rawIn[0].map(function (h) { return String(h).trim(); });
                        var jIdProg = HpvIn.indexOf('ID_Program');
                        var jStatusPrg = HpvIn.indexOf('Status_Program');
                        var jMekanisme = HpvIn.indexOf('Mekanisme_Distribusi');
                        var jEventPem = HpvIn.indexOf('Event_Pemicu');
                        var jVcDiterbit = HpvIn.indexOf('Voucher_Diterbitkan');
                        var jTglUpdate = HpvIn.indexOf('Tgl_Update');
                        if (jIdProg === -1 || jStatusPrg === -1 || jMekanisme === -1 ||
                            jEventPem === -1 || jVcDiterbit === -1 || jTglUpdate === -1) {
                            throw new Error('Header sheet Program_Voucher tidak lengkap.');
                        }
                        var idUpper = idProgramFix.toUpperCase();
                        var rowIdxAbs = -1;
                        var rowProgIn = null;
                        for (var rr = 1; rr < rawIn.length; rr++) {
                            var idRow = String(rawIn[rr][jIdProg] == null ? '' : rawIn[rr][jIdProg]).trim();
                            if (idRow.toUpperCase() === idUpper) {
                                rowIdxAbs = rr + 1;
                                rowProgIn = rawIn[rr];
                                break;
                            }
                        }
                        if (rowIdxAbs === -1) {
                            throw new Error('Program voucher "' + idProgramFix + '" tidak ditemukan.');
                        }
                        var statusProgIn = String(rowProgIn[jStatusPrg] == null ? '' : rowProgIn[jStatusPrg]).trim();
                        if (statusProgIn !== 'Aktif') {
                            throw new Error('Program voucher tidak aktif.');
                        }
                        var mekanismeIn = String(rowProgIn[jMekanisme] == null ? '' : rowProgIn[jMekanisme]).trim();
                        if (mekanismeIn !== 'EVENT_OTOMATIS') {
                            throw new Error('Program voucher bukan EVENT_OTOMATIS.');
                        }
                        var eventPemIn = String(rowProgIn[jEventPem] == null ? '' : rowProgIn[jEventPem]).trim();
                        if (eventPemIn !== 'ULANG_TAHUN_ANGGOTA') {
                            throw new Error('Event pemicu program berubah.');
                        }
                        var progIn = {};
                        for (var ii = 0; ii < HpvIn.length; ii++) {
                            progIn[HpvIn[ii]] = rowProgIn[ii];
                        }
                        var bolehTerbitIn = idempotenEventBelumDiterbitkan_(
                            ss, idProgramFix, angFix.id, 'ULANG_TAHUN_ANGGOTA', today_ddMMyyyy);
                        if (!bolehTerbitIn) {
                            return null;
                        }
                        var kuotaProgIn = (function () {
                            var n = Number(progIn['Kuota_Program']);
                            return isFinite(n) && n >= 0 ? n : 0;
                        })();
                        var counterAwalIn = (function () {
                            var n = Number(rowProgIn[jVcDiterbit]);
                            return isFinite(n) && n >= 0 ? n : 0;
                        })();
                        if (kuotaProgIn > 0 && counterAwalIn >= kuotaProgIn) {
                            return null;
                        }
                        var kuotaPerAngIn = (function () {
                            var n = Number(progIn['Kuota_Per_Anggota']);
                            return isFinite(n) && n > 0 ? n : 1;
                        })();
                        var sudahPunyaAngIn = hitungVoucherProgramAnggota_(ss, idProgramFix, angFix.id);
                        if (sudahPunyaAngIn >= kuotaPerAngIn) {
                            return null;
                        }
                        var vc = terbitkanVoucherProgram_(ss, progIn,
                            { id: angFix.id, nama: angFix.nama });
                        var counterBaru = counterAwalIn + 1;
                        sPvIn.getRange(rowIdxAbs, jVcDiterbit + 1).setValue(counterBaru);
                        sPvIn.getRange(rowIdxAbs, jTglUpdate + 1)
                            .setValue(formatTanggal(new Date(), false, true));
                        return {
                            kode: vc.kode,
                            tipe: vc.tipe,
                            nilai: vc.nilai,
                            tglExpired: vc.tglExpired,
                            namaProgram: String(progIn['Nama_Program'] == null ? '' : progIn['Nama_Program']).trim()
                        };
                    }, 10000);
                    if (hasilTerbit && hasilTerbit.kode) {
                        try {
                            var pesanNotif = '🎂 Selamat ulang tahun! Anda menerima voucher "' +
                                hasilTerbit.kode + '" dari program "' + hasilTerbit.namaProgram +
                                '". Berlaku hingga ' + hasilTerbit.tglExpired + '.';
                            tambahNotifikasiInternal_(ss, ang.id,
                                '🎂 Voucher Ulang Tahun', pesanNotif, 'INFO');
                        } catch (_eN) {
                        }
                    }
                } catch (eTerbit) {
                    try {
                        var detailGagal = JSON.stringify({
                            ID_Program: idProgramP,
                            ID_Anggota: ang.id,
                            event: 'ULANG_TAHUN_ANGGOTA',
                            error: (eTerbit && eTerbit.message) ? eTerbit.message : String(eTerbit)
                        });
                        logAktivitas_(null, 'EVENT_AUTO_GAGAL', 'Voucher',
                            detailGagal, 'Gagal');
                    } catch (_eLog) {
                        Logger.log('cekUlangTahunVoucher: logAktivitas_ gagal — ' +
                            (_eLog && _eLog.message ? _eLog.message : _eLog));
                    }
                }
            }
        }
        Logger.log('cekUlangTahunVoucher selesai: ' + today_ddmm +
            ' (program=' + kandidatProgram.length + ', anggota=' + anggotaUltah.length + ')');
    } catch (eOuter) {
        try {
            Logger.log('cekUlangTahunVoucher: error luar (ditelan) — ' +
                (eOuter && eOuter.message ? eOuter.message : eOuter));
        } catch (_eIgnored) { }
    }
}