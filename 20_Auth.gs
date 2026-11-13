function hashPassword(password) {
 try {
 var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password), Utilities.Charset.UTF_8);
 return bytes.map(function(b){ return ('0' + (b & 0xFF).toString(16)).slice(-2); }).join('');
 } catch(e) { return String(password); }
}
function hashPasswordBaru_(password) {
 var salt = Utilities.getUuid().substring(0, 16);
 var props = PropertiesService.getScriptProperties();
 var secretKey = props.getProperty('SECRET_KEY') || '';
 // Jika SECRET_KEY belum di-set, generate dan simpan otomatis agar permanen
 if (!secretKey) {
   secretKey = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
   try { props.setProperty('SECRET_KEY', secretKey); } catch (e) { /* skip jika gagal simpan */ }
 }
 var data = salt + String(password) + secretKey;
 var signature = Utilities.computeHmacSha256Signature(data, secretKey);
 var hex = signature.map(function(b) {
   return ('0' + (b & 0xFF).toString(16)).slice(-2);
 }).join('');
 return salt + ':' + hex;
}
function verifyPasswordHash_(password, storedHash) {
 password = String(password || '');
 storedHash = String(storedHash || '');
 var computedHash;
 if (storedHash.indexOf(':') !== -1) {
   var parts = storedHash.split(':');
   var salt = parts[0];
   var expectedHash = parts[1];
   var props = PropertiesService.getScriptProperties();
   var secretKey = props.getProperty('SECRET_KEY') || '';
   // Jika SECRET_KEY hilang, HMAC tidak bisa diverifikasi — return false dengan aman
   if (!secretKey) return false;
   var data = salt + password + secretKey;
   var signature = Utilities.computeHmacSha256Signature(data, secretKey);
   computedHash = signature.map(function(b) {
     return ('0' + (b & 0xFF).toString(16)).slice(-2);
   }).join('');
   return timingSafeEqual_(computedHash, expectedHash);
 } else {
   var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8);
   computedHash = bytes.map(function(b) {
     return ('0' + (b & 0xFF).toString(16)).slice(-2);
   }).join('');
   return timingSafeEqual_(computedHash, storedHash);
 }
}
function simpanSesi(tok,d) { CacheService.getScriptCache().put('sess_'+tok, JSON.stringify(d), SESI_DETIK); }
function hapusSesi(tok) { CacheService.getScriptCache().remove('sess_'+tok); }
function ambilSesi(tok) {
 if (!tok) return null;
 var s = CacheService.getScriptCache().get('sess_'+tok);
 return s ? JSON.parse(s) : null;
}
function cekAuth(tok, roles) {
 var sesi = ambilSesi(tok);
 if (!sesi) throw new Error('Sesi berakhir. Silakan login kembali.');
 if (roles && roles.length) {
 var allowedRoles = roles;
 if (roles.indexOf('Admin') !== -1) {
 allowedRoles = roles.concat(ADMIN_ROLES).filter(function(v,i,a){ return a.indexOf(v)===i; });
 }
 if (allowedRoles.indexOf(sesi.role) === -1) throw new Error('Akses ditolak untuk role: ' + sesi.role);
 }
 simpanSesi(tok, sesi);
 return sesi;
}
function cekIzin(tok, aksi) {
 var sesi = ambilSesi(tok);
 if (!sesi) throw new Error('Sesi berakhir. Silakan login kembali.');
 var izinRole = PERMISSION_MATRIX[aksi] || [];
 if (izinRole.indexOf(sesi.role) === -1) {
 throw new Error('Role "' + sesi.role + '" tidak memiliki izin untuk: ' + aksi + '.');
 }
 simpanSesi(tok, sesi);
 return sesi;
}
function isAdminRole_(role) {
 return ADMIN_ROLES.indexOf(role) !== -1;
}
function login(email, password) {
 try {
 email = String(email||'').trim().toLowerCase();
 password = String(password||'').trim();
 if (!email || !password) throw new Error('Email dan password wajib diisi.');
 var cacheKey = 'login_fail_' + email.replace(/[^a-z0-9]/g, '_').substring(0, 50);
 var cache = CacheService.getScriptCache();
 var failCount = parseInt(cache.get(cacheKey) || '0');
 if (failCount >= MAX_LOGIN_FAIL) {
 throw new Error('Akun dikunci sementara karena terlalu banyak percobaan login gagal. Coba lagi dalam 15 menit atau gunakan fitur "Lupa Password".');
 }
 var ss = SpreadsheetApp.getActiveSpreadsheet();
 var sA = ss.getSheetByName('Anggota');
 if (!sA) throw new Error('Sheet "Anggota" tidak ditemukan. Jalankan setupSpreadsheet().');
 var raw = sA.getDataRange().getValues();
 var H = raw[0].map(function(h){ return String(h).trim(); });
 var iE=H.indexOf('Email'), iH=H.indexOf('Password_Hash'), iS=H.indexOf('Status');
 var iI=H.indexOf('ID_Anggota'), iN=H.indexOf('Nama_Lengkap'), iR=H.indexOf('Role'), iK=H.indexOf('Kelas_Jabatan');
 var iFoto=H.indexOf('Foto_Profil');
 var row = raw.slice(1).find(function(r){ return String(r[iE]).trim().toLowerCase()===email && verifyPasswordHash_(password, String(r[iH]).trim()); });
 if (!row) {
 var newCount = failCount + 1;
 cache.put(cacheKey, String(newCount), LOGIN_LOCK_TTL);
 if (newCount >= MAX_LOGIN_FAIL) {
 try { kirimEmailAkunTerkunci_(email); } catch(ex) {}
 }
 logAktivitas_({id:'',nama:email,role:''}, 'LOGIN_GAGAL', 'Auth',
 'Percobaan gagal ke-' + newCount + ' untuk: ' + email, 'Gagal');
 var sisa = MAX_LOGIN_FAIL - newCount;
 throw new Error('Email atau password salah.' + (sisa <= 2 ? ' (' + sisa + ' percobaan tersisa)' : ''));
 }
 cache.remove(cacheKey);
 var st = String(row[iS]).trim();
 if (st === 'Pending') throw new Error('Akun masih menunggu persetujuan Admin.');
 if (st === 'Nonaktif') throw new Error('Akun dinonaktifkan. Hubungi Admin.');
 if (st === 'Dihapus') throw new Error('Akun ini telah dihapus.');
 var tok = buatToken();
 var sesi = { id:String(row[iI]), email:email, nama:String(row[iN]), role:String(row[iR]), kelas:String(row[iK]||''), foto:(iFoto !== -1 ? String(row[iFoto]||'') : '') };
 simpanSesi(tok, sesi);
 logAktivitas_(sesi, 'LOGIN', 'Auth', 'Login berhasil', 'Sukses');
 return { success:true, token:tok, user:sesi };
 } catch(e) { return { success:false, message:e.message }; }
}
function logout(tok) {
 try {
 if (tok) {
 var sesi = ambilSesi(tok);
 if (sesi) logAktivitas_(sesi, 'LOGOUT', 'Auth', 'Logout', 'Sukses');
 hapusSesi(tok);
 }
 return { success:true };
 } catch(e) { return { success:false, message:e.message }; }
}
function validateSession(tok) {
 try {
 var sesi = ambilSesi(tok);
 if (!sesi) return { success:false, message:'Sesi tidak valid.' };
 simpanSesi(tok, sesi);
 return { success:true, user:sesi };
 } catch(e) { return { success:false, message:e.message }; }
}
function lupaPassword(email) {
 try {
 email = String(email||'').trim().toLowerCase();
 if (!email) throw new Error('Email wajib diisi.');
 var sA = getSheet_('Anggota');
 var raw = sA.getDataRange().getValues();
 var H = raw[0].map(function(h){ return String(h).trim(); });
 var iE = H.indexOf('Email');
 var iSt = H.indexOf('Status');
 var iRT = H.indexOf('Reset_Token');
 var iRE = H.indexOf('Reset_Expiry');
 var iN = H.indexOf('Nama_Lengkap');
 var rowIdx = -1; var rowData = null;
 raw.slice(1).forEach(function(r, i) {
 if (String(r[iE]).trim().toLowerCase() === email) { rowIdx = i+2; rowData = r; }
 });
 if (rowIdx === -1) return { success:true, message:'Jika email terdaftar, link reset akan dikirim.' };
 if (String(rowData[iSt]).trim() === 'Dihapus') return { success:true, message:'Jika email terdaftar, link reset akan dikirim.' };
 var resetToken = Utilities.getUuid().replace(/-/g,'').substring(0,32);
 var resetExpiry = new Date(Date.now() + 3600000);
 var expiryStr = formatTanggal(resetExpiry, false, true);
 sA.getRange(rowIdx, iRT+1).setValue(resetToken);
 if (iRE >= 0) sA.getRange(rowIdx, iRE+1).setValue(expiryStr);
 var appUrl = ScriptApp.getService().getUrl();
 var resetUrl = appUrl + '?reset_token=' + resetToken;
 var nama = String(rowData[iN] || 'Anggota');
 kirimEmailResetPassword_(email, nama, resetUrl);
 logAktivitas_({id:'',nama:email,role:''}, 'REQUEST_RESET_PASSWORD', 'Auth', 'Request reset password: ' + email, 'Sukses');
 return { success:true, message:'Link reset password telah dikirim ke email Anda (berlaku 1 jam). Periksa folder spam jika tidak muncul di inbox.' };
 } catch(e) { return { success:false, message:e.message }; }
}
function resetPassword(resetToken, passwordBaru) {
 try {
 resetToken = String(resetToken||'').trim();
 passwordBaru = String(passwordBaru||'').trim();
 if (!resetToken) throw new Error('Token tidak valid.');
 if (!passwordBaru) throw new Error('Password baru wajib diisi.');
 if (passwordBaru.length < 6) throw new Error('Password minimal 6 karakter.');
 var sA = getSheet_('Anggota');
 var raw = sA.getDataRange().getValues();
 var H = raw[0].map(function(h){ return String(h).trim(); });
 var iRT = H.indexOf('Reset_Token');
 var iRE = H.indexOf('Reset_Expiry');
 var iHP = H.indexOf('Password_Hash');
 var iTU = H.indexOf('Tgl_Update');
 var iN = H.indexOf('Nama_Lengkap');
 var iE = H.indexOf('Email');
 var rowIdx = -1; var rowData = null;
 raw.slice(1).forEach(function(r, i) {
 if (String(r[iRT]).trim() === resetToken) { rowIdx = i+2; rowData = r; }
 });
 if (rowIdx === -1) throw new Error('Link reset tidak valid atau sudah digunakan. Silakan minta link baru.');
 // Bug #5 fix: sebelumnya expiryStr di-assign tapi tidak pernah dicek.
 // Sekarang parse dan validasi waktu expiry dengan benar.
 if (iRE >= 0 && rowData[iRE]) {
   var expiryStr = String(rowData[iRE]).trim();
   // Format: "DD Bulan YYYY | HH:mm:ss WIB" — ambil bagian tanggal+waktu
   // Gunakan parseTanggalWIB_ jika tersedia, atau fallback ke Date.parse
   var expDate = null;
   try {
     // Coba ekstrak komponen dari format lokal: "DD Bulan YYYY | HH:mm:ss WIB"
     var BULAN_MAP = { 'Januari':0,'Februari':1,'Maret':2,'April':3,'Mei':4,'Juni':5,
       'Juli':6,'Agustus':7,'September':8,'Oktober':9,'November':10,'Desember':11 };
     var m = expiryStr.match(/(\d{1,2})\s+(\w+)\s+(\d{4})\s*\|\s*(\d{2}):(\d{2}):(\d{2})/);
     if (m) {
       var bulanIdx = BULAN_MAP[m[2]];
       if (bulanIdx !== undefined) {
         expDate = new Date(parseInt(m[3]), bulanIdx, parseInt(m[1]),
                            parseInt(m[4]), parseInt(m[5]), parseInt(m[6]));
       }
     }
   } catch (parseErr) { /* biarkan expDate null → tidak cek expiry */ }
   if (expDate && !isNaN(expDate.getTime()) && expDate < new Date()) {
     // Token sudah kedaluwarsa — hapus token agar tidak bisa dipakai lagi
     sA.getRange(rowIdx, iRT+1).setValue('');
     if (iRE >= 0) sA.getRange(rowIdx, iRE+1).setValue('');
     throw new Error('Link reset password sudah kedaluwarsa (berlaku 1 jam). Silakan minta link baru.');
   }
 }
 // Validasi tambahan password
 var namaUser = String(rowData[iN] || '');
 var pwErrors = validasiPasswordLanjutan_(passwordBaru, namaUser);
 if (pwErrors.length > 0) throw new Error(pwErrors[0]);
 sA.getRange(rowIdx, iHP+1).setValue(hashPassword(passwordBaru));
 sA.getRange(rowIdx, iRT+1).setValue('');
 if (iRE >= 0) sA.getRange(rowIdx, iRE+1).setValue('');
 sA.getRange(rowIdx, iTU+1).setValue(formatTanggal());
 var nama = String(rowData[iN]||'Anggota');
 var email = String(rowData[iE]||'');
 logAktivitas_({id:'',nama:email,role:''}, 'RESET_PASSWORD', 'Auth', 'Reset password berhasil: ' + email, 'Sukses');
 return { success:true, message:'Password berhasil diubah. Silakan login dengan password baru Anda.' };
 } catch(e) { return { success:false, message:e.message }; }
}

function gantiPassword(tok, pwLama, pwBaru) {
 try {
 var sesi = cekAuth(tok);
 if (!pwLama || !pwBaru) throw new Error('Password lama dan baru wajib diisi.');
 if (pwBaru.length < 6) throw new Error('Password baru minimal 6 karakter.');
 var sA = getSheet_('Anggota');
 var raw = sA.getDataRange().getValues();
 var H = raw[0];
 var iId = H.indexOf('ID_Anggota'), iH2 = H.indexOf('Password_Hash');
 var rowIdx = -1; var rowData = null;
 raw.slice(1).forEach(function(r,i){ if(String(r[iId]).trim()===sesi.id){ rowIdx=i+2; rowData=r; } });
 if (rowIdx===-1) throw new Error('Akun tidak ditemukan.');
 // Bug #6 fix: gunakan verifyPasswordHash_() yang mendukung kedua format hash
 // (SHA-256 lama tanpa salt dan HMAC baru dengan salt).
 // Sebelumnya hanya hashPassword() sehingga akun dengan hash baru selalu gagal.
 if (!verifyPasswordHash_(pwLama, String(rowData[iH2]).trim())) throw new Error('Password lama tidak sesuai.');
 // Simpan dengan format hash baru (HMAC + salt) untuk keamanan lebih baik
 sA.getRange(rowIdx, iH2+1).setValue(hashPasswordBaru_(pwBaru));
 sA.getRange(rowIdx, H.indexOf('Tgl_Update')+1).setValue(formatTanggal());
 return { success:true, message:'Password berhasil diubah.' };
 } catch(e) { return { success:false, message:e.message }; }
}

function validasiPasswordBaru_(password) {
  var pwd = String(password || '');
  var errors = [];
  var hasLowercase = /[a-z]/.test(pwd);
  if (!hasLowercase) {
    errors.push('Password harus mengandung minimal satu huruf kecil (a-z)');
  }
  var hasUppercase = /[A-Z]/.test(pwd);
  if (!hasUppercase) {
    errors.push('Password harus mengandung minimal satu huruf besar (A-Z)');
  }
  var hasDigit = /[0-9]/.test(pwd);
  if (!hasDigit) {
    errors.push('Password harus mengandung minimal satu angka (0-9)');
  }
  var hasSpecial = /[^a-zA-Z0-9]/.test(pwd);
  if (!hasSpecial) {
    errors.push('Password harus mengandung minimal satu karakter khusus');
  }
  var noTripleChars = !/(.)\1\1/.test(pwd);
  if (!noTripleChars) {
    errors.push('Password tidak boleh mengandung tiga karakter identik bersebelahan');
  }
  var validLength = pwd.length >= 8 && pwd.length <= 128;
  if (!validLength) {
    errors.push('Password harus memiliki panjang 8-128 karakter');
  }
  var rulesPassed = [hasLowercase, hasUppercase, hasDigit, hasSpecial, noTripleChars, validLength]
    .filter(function(r) { return r === true; }).length;
  var strength;
  if (rulesPassed <= 2) {
    strength = 'Lemah';
  } else if (rulesPassed <= 4) {
    strength = 'Sedang';
  } else {
    strength = 'Kuat';
  }
  return {
    valid: rulesPassed === 6,
    errors: errors,
    strength: strength
  };
}
function validasiFormatEmail_(email) {
  if (!email || typeof email !== 'string') return false;
  var trimmed = email.trim();
  if (!trimmed) return false;
  var atCount = 0;
  var atIndex = -1;
  for (var i = 0; i < trimmed.length; i++) {
    if (trimmed[i] === '@') {
      atCount++;
      atIndex = i;
    }
  }
  if (atCount !== 1) return false;
  if (atIndex === 0) return false;
  var afterAt = trimmed.substring(atIndex + 1);
  if (!afterAt || afterAt.indexOf('.') === -1) return false;
  return true;
}
function lupaPasswordOTP(email) {
  try {
    email = String(email || '').trim().toLowerCase();
    if (!validasiFormatEmail_(email)) {
      return { success: false, message: 'Format email tidak valid. Pastikan email mengandung karakter "@" dan "." yang benar.' };
    }
    var cache = CacheService.getScriptCache();
    var emailHash = email.replace(/[^a-z0-9]/g, '_').substring(0, 50);
    var rateKey = 'otp_rate_' + emailHash;
    var otpKey = 'otp_' + emailHash;
    var rateCount = parseInt(cache.get(rateKey) || '0');
    if (rateCount >= 3) {
      return { success: false, message: 'Terlalu banyak permintaan. Silakan coba lagi dalam 15 menit.' };
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sA = ss.getSheetByName('Anggota');
    if (!sA) {
      logAktivitas_({ id: '', nama: email, role: '' }, 'REQUEST_OTP', 'Auth', 'Sheet Anggota tidak ditemukan', 'Gagal');
      return { success: false, message: 'Terjadi kesalahan sistem. Silakan coba lagi nanti.' };
    }
    var raw = sA.getDataRange().getValues();
    var H = raw[0].map(function(h) { return String(h).trim(); });
    var iE = H.indexOf('Email');
    var iS = H.indexOf('Status_Keanggotaan') !== -1 ? H.indexOf('Status_Keanggotaan') : H.indexOf('Status');
    var iN = H.indexOf('Nama_Lengkap');
    var anggota = null;
    raw.slice(1).forEach(function(r) {
      if (String(r[iE]).trim().toLowerCase() === email && String(r[iS]).trim() === 'Aktif') {
        anggota = { nama: String(r[iN] || 'Anggota') };
      }
    });
    var pesanGenerik = 'Jika email terdaftar, kode OTP akan dikirim ke email Anda.';
    if (!anggota) {
      logAktivitas_({ id: '', nama: email, role: '' }, 'REQUEST_OTP', 'Auth', 'Email tidak terdaftar/tidak aktif: ' + email, 'Sukses');
      return { success: true, message: pesanGenerik };
    }
    var kodeOTP = generateOTP_();
    var otpData = JSON.stringify({
      kode: kodeOTP,
      attempts: 0,
      email: email
    });
    cache.put(otpKey, otpData, 300);
    try {
      kirimEmailOTP_(email, anggota.nama, kodeOTP);
    } catch (emailError) {
      logAktivitas_({ id: '', nama: email, role: '' }, 'KIRIM_OTP_GAGAL', 'Auth',
        'Gagal kirim OTP ke: ' + email + '. Error: ' + emailError.message, 'Gagal');
      cache.remove(otpKey);
      return { success: false, message: 'Gagal mengirim email. Silakan coba lagi.' };
    }
    var newRateCount = rateCount + 1;
    cache.put(rateKey, String(newRateCount), 900);
    logAktivitas_({ id: '', nama: email, role: '' }, 'REQUEST_OTP', 'Auth',
      'OTP berhasil dikirim ke: ' + email, 'Sukses');
    return { success: true, message: pesanGenerik };
  } catch (e) {
    try {
      logAktivitas_({ id: '', nama: String(email || ''), role: '' }, 'REQUEST_OTP', 'Auth',
        'Error sistem: ' + e.message, 'Gagal');
    } catch (logErr) {  }
    return { success: false, message: 'Terjadi kesalahan sistem. Silakan coba lagi nanti.' };
  }
}
function verifikasiOTP(email, kode) {
  try {
    email = String(email || '').trim().toLowerCase();
    kode = String(kode || '').trim();
    if (!/^\d{6}$/.test(kode)) {
      return { success: false, message: 'Kode OTP harus 6 digit angka' };
    }
    var cache = CacheService.getScriptCache();
    var emailHash = email.replace(/[^a-z0-9]/g, '_').substring(0, 50);
    var otpKey = 'otp_' + emailHash;
    var otpRaw = cache.get(otpKey);
    if (!otpRaw) {
      return { success: false, message: 'Sesi OTP tidak ditemukan. Silakan minta kode OTP baru.' };
    }
    var otpData;
    try {
      otpData = JSON.parse(otpRaw);
    } catch (parseErr) {
      cache.remove(otpKey);
      return { success: false, message: 'Sesi OTP tidak ditemukan. Silakan minta kode OTP baru.' };
    }
    var kodeOTP = String(otpData.kode || '');
    var attempts = parseInt(otpData.attempts || '0');
    if (timingSafeEqual_(kode, kodeOTP)) {
      cache.remove(otpKey);
      var verifiedToken = Utilities.getUuid().replace(/-/g, '');
      var verifiedKey = 'otp_verified_' + emailHash;
      cache.put(verifiedKey, verifiedToken, 600);
      return {
        success: true,
        message: 'Kode OTP berhasil diverifikasi.',
        verifiedToken: verifiedToken
      };
    }
    attempts = attempts + 1;
    logAktivitas_(
      { id: '', nama: email, role: '' },
      'VERIFIKASI_OTP_GAGAL',
      'Auth',
      'Percobaan verifikasi OTP gagal ke-' + attempts + ' dari 5 untuk: ' + email,
      'Gagal'
    );
    if (attempts >= 5) {
      cache.remove(otpKey);
      try {
        var emailAdmin = getEmailAdmin_();
        if (emailAdmin) {
          var waktu = formatTanggal(new Date(), false, true);
          var subject = 'Peringatan Keamanan - 5x Percobaan OTP Gagal - ' + NAMA_KOPERASI;
          var body = 'Peringatan Keamanan:\n\n' +
            'Terdeteksi 5 percobaan verifikasi OTP gagal berturut-turut.\n\n' +
            'Email yang dicurigai: ' + email + '\n' +
            'Waktu kejadian: ' + waktu + '\n\n' +
            'Sesi OTP untuk email tersebut telah dibatalkan secara otomatis.\n\n' +
            'Admin ' + NAMA_KOPERASI;
          GmailApp.sendEmail(emailAdmin, subject, body);
        }
      } catch (notifErr) {
        logAktivitas_(
          { id: '', nama: email, role: '' },
          'NOTIF_ADMIN_GAGAL',
          'Auth',
          'Gagal kirim notifikasi admin untuk 5x OTP gagal: ' + email + '. Error: ' + notifErr.message,
          'Gagal'
        );
      }
      return {
        success: false,
        message: 'Percobaan verifikasi habis. Silakan minta kode OTP baru.',
        sisaPercobaan: 0
      };
    }
    otpData.attempts = attempts;
    cache.put(otpKey, JSON.stringify(otpData), 300);
    var sisaPercobaan = 5 - attempts;
    return {
      success: false,
      message: 'Kode OTP tidak valid. Sisa percobaan: ' + sisaPercobaan,
      sisaPercobaan: sisaPercobaan
    };
  } catch (e) {
    try {
      logAktivitas_(
        { id: '', nama: String(email || ''), role: '' },
        'VERIFIKASI_OTP_ERROR',
        'Auth',
        'Error sistem saat verifikasi OTP: ' + e.message,
        'Gagal'
      );
    } catch (logErr) {  }
    return { success: false, message: 'Terjadi kesalahan sistem. Silakan coba lagi nanti.' };
  }
}
function resetPasswordOTP(email, passwordBaru, konfirmasi, verifiedToken) {
  try {
    email = String(email || '').trim().toLowerCase();
    passwordBaru = String(passwordBaru || '');
    konfirmasi = String(konfirmasi || '');
    verifiedToken = String(verifiedToken || '').trim();
    var cache = CacheService.getScriptCache();
    var emailHash = email.replace(/[^a-z0-9]/g, '_').substring(0, 50);
    var verifiedKey = 'otp_verified_' + emailHash;
    var storedToken = cache.get(verifiedKey);
    if (!storedToken || storedToken !== verifiedToken) {
      return { success: false, message: 'Sesi reset password tidak valid atau telah kedaluwarsa. Silakan ulangi proses dari awal.' };
    }
    if (passwordBaru !== konfirmasi) {
      return { success: false, message: 'Konfirmasi password tidak cocok' };
    }
    var validasi = validasiPasswordBaru_(passwordBaru);
    if (!validasi.valid) {
      return { success: false, message: 'Password tidak memenuhi persyaratan keamanan', errors: validasi.errors };
    }
    var hashedPassword = hashPasswordBaru_(passwordBaru);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sA = ss.getSheetByName('Anggota');
    if (!sA) {
      return { success: false, message: 'Terjadi kesalahan sistem. Silakan coba lagi nanti.' };
    }
    var raw = sA.getDataRange().getValues();
    var H = raw[0].map(function(h) { return String(h).trim(); });
    var iE = H.indexOf('Email');
    var iHP = H.indexOf('Password_Hash');
    var iRT = H.indexOf('Reset_Token');
    var iRE = H.indexOf('Reset_Expiry');
    var iTU = H.indexOf('Tgl_Update');
    var iN = H.indexOf('Nama_Lengkap');
    var iS = H.indexOf('Status_Keanggotaan') !== -1 ? H.indexOf('Status_Keanggotaan') : H.indexOf('Status');
    var rowIdx = -1;
    var namaAnggota = 'Anggota';
    raw.slice(1).forEach(function(r, i) {
      if (String(r[iE]).trim().toLowerCase() === email && String(r[iS]).trim() === 'Aktif') {
        rowIdx = i + 2; 
        namaAnggota = String(r[iN] || 'Anggota');
      }
    });
    if (rowIdx === -1) {
      return { success: false, message: 'Akun tidak ditemukan atau tidak aktif.' };
    }
    // Validasi tambahan password (keyboard sequences dan nama pengguna)
    var pwErrors = validasiPasswordLanjutan_(passwordBaru, namaAnggota);
    if (pwErrors.length > 0) {
      return { success: false, message: pwErrors[0] };
    }
    try {
      sA.getRange(rowIdx, iHP + 1).setValue(hashedPassword);
      if (iRT >= 0) sA.getRange(rowIdx, iRT + 1).setValue('');
      if (iRE >= 0) sA.getRange(rowIdx, iRE + 1).setValue('');
      sA.getRange(rowIdx, iTU + 1).setValue(formatTanggal(new Date(), false, true));
    } catch (saveErr) {
      return { success: false, message: 'Gagal menyimpan. Silakan coba lagi.' };
    }
    try {
      kirimEmailKonfirmasiReset_(email, namaAnggota);
    } catch (emailErr) {
      logAktivitas_(
        { id: '', nama: email, role: '' },
        'KIRIM_EMAIL_KONFIRMASI_GAGAL',
        'Auth',
        'Gagal mengirim email konfirmasi reset ke: ' + email + '. Error: ' + emailErr.message,
        'Gagal'
      );
    }
    logAktivitas_(
      { id: '', nama: email, role: '' },
      'RESET_PASSWORD_OTP',
      'Auth',
      'Reset password OTP berhasil: ' + email,
      'Sukses'
    );
    cache.remove(verifiedKey);
    return { success: true, message: 'Password berhasil diubah. Silakan login dengan password baru Anda.' };
  } catch (e) {
    try {
      logAktivitas_(
        { id: '', nama: String(email || ''), role: '' },
        'RESET_PASSWORD_OTP_ERROR',
        'Auth',
        'Error sistem saat reset password OTP: ' + e.message,
        'Gagal'
      );
    } catch (logErr) {  }
    return { success: false, message: 'Terjadi kesalahan sistem. Silakan coba lagi nanti.' };
  }
}

// ---------------------------------------------------------------------------
// Verifikasi email pendaftaran (OTP) — pendaftar wajib memverifikasi email
// sebelum dapat membuat akun via daftarAnggota.
// ---------------------------------------------------------------------------
function kirimOtpPendaftaran(email) {
  try {
    email = String(email || '').trim().toLowerCase();
    if (!validasiFormatEmail_(email)) {
      return { success: false, message: 'Format email tidak valid. Pastikan email mengandung karakter "@" dan "." yang benar.' };
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sA = ss.getSheetByName('Anggota');
    if (sA) {
      var raw = sA.getDataRange().getValues();
      var H = raw[0].map(function (h) { return String(h).trim(); });
      var iE = H.indexOf('Email');
      var iSt = H.indexOf('Status');
      var sudah = raw.slice(1).some(function (r) {
        return iE !== -1 && String(r[iE]).trim().toLowerCase() === email &&
          (iSt === -1 || String(r[iSt]).trim() !== 'Dihapus');
      });
      if (sudah) {
        return { success: false, message: 'Email sudah terdaftar. Silakan login atau gunakan email lain.' };
      }
    }
    var cache = CacheService.getScriptCache();
    var emailHash = email.replace(/[^a-z0-9]/g, '_').substring(0, 50);
    var rateKey = 'reg_otp_rate_' + emailHash;
    var otpKey = 'reg_otp_' + emailHash;
    var rateCount = parseInt(cache.get(rateKey) || '0');
    if (rateCount >= 3) {
      return { success: false, message: 'Terlalu banyak permintaan kode. Silakan coba lagi dalam 15 menit.' };
    }
    var kodeOTP = generateOTP_();
    cache.put(otpKey, JSON.stringify({ kode: kodeOTP, attempts: 0, email: email }), 300);
    try {
      kirimEmailOtpPendaftaran_(email, kodeOTP);
    } catch (emailErr) {
      cache.remove(otpKey);
      logAktivitas_({ id: '', nama: email, role: '' }, 'KIRIM_OTP_DAFTAR_GAGAL', 'Auth',
        'Gagal kirim OTP pendaftaran ke: ' + email + '. Error: ' + emailErr.message, 'Gagal');
      return { success: false, message: 'Gagal mengirim email. Silakan coba lagi.' };
    }
    cache.put(rateKey, String(rateCount + 1), 900);
    logAktivitas_({ id: '', nama: email, role: '' }, 'REQUEST_OTP_DAFTAR', 'Auth',
      'OTP pendaftaran dikirim ke: ' + email, 'Sukses');
    return { success: true, message: 'Kode verifikasi telah dikirim ke email Anda.' };
  } catch (e) {
    try {
      logAktivitas_({ id: '', nama: String(email || ''), role: '' }, 'REQUEST_OTP_DAFTAR', 'Auth',
        'Error sistem: ' + e.message, 'Gagal');
    } catch (logErr) { }
    return { success: false, message: 'Terjadi kesalahan sistem. Silakan coba lagi nanti.' };
  }
}
function verifikasiOtpPendaftaran(email, kode) {
  try {
    email = String(email || '').trim().toLowerCase();
    kode = String(kode || '').trim();
    if (!/^\d{6}$/.test(kode)) {
      return { success: false, message: 'Kode OTP harus 6 digit angka.' };
    }
    var cache = CacheService.getScriptCache();
    var emailHash = email.replace(/[^a-z0-9]/g, '_').substring(0, 50);
    var otpKey = 'reg_otp_' + emailHash;
    var otpRaw = cache.get(otpKey);
    if (!otpRaw) {
      return { success: false, message: 'Sesi kode verifikasi tidak ditemukan atau kedaluwarsa. Silakan minta kode baru.' };
    }
    var otpData;
    try {
      otpData = JSON.parse(otpRaw);
    } catch (parseErr) {
      cache.remove(otpKey);
      return { success: false, message: 'Sesi kode verifikasi tidak ditemukan. Silakan minta kode baru.' };
    }
    var kodeOTP = String(otpData.kode || '');
    var attempts = parseInt(otpData.attempts || '0');
    if (timingSafeEqual_(kode, kodeOTP)) {
      cache.remove(otpKey);
      var verifiedToken = Utilities.getUuid().replace(/-/g, '');
      cache.put('reg_verified_' + emailHash, verifiedToken, 1800);
      logAktivitas_({ id: '', nama: email, role: '' }, 'VERIFIKASI_OTP_DAFTAR', 'Auth',
        'Email terverifikasi untuk pendaftaran: ' + email, 'Sukses');
      return { success: true, message: 'Email berhasil diverifikasi.', verifiedToken: verifiedToken };
    }
    attempts = attempts + 1;
    if (attempts >= 5) {
      cache.remove(otpKey);
      return { success: false, message: 'Percobaan verifikasi habis. Silakan minta kode OTP baru.', sisaPercobaan: 0 };
    }
    otpData.attempts = attempts;
    cache.put(otpKey, JSON.stringify(otpData), 300);
    var sisa = 5 - attempts;
    return { success: false, message: 'Kode OTP tidak valid. Sisa percobaan: ' + sisa, sisaPercobaan: sisa };
  } catch (e) {
    return { success: false, message: 'Terjadi kesalahan sistem. Silakan coba lagi nanti.' };
  }
}
