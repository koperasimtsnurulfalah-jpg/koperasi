function safeVal(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return formatTanggal(v);
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  return String(v);
}
function formatTanggal(d, tampilkanHari, tampilkanWaktu) {
  if (!d) d = new Date();
  tampilkanHari = tampilkanHari || false; tampilkanWaktu = tampilkanWaktu || false;
  var opsi = { timeZone: ZONA_WIB, day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false };
  var parts = new Intl.DateTimeFormat('id-ID', opsi).formatToParts(d);
  var get = function (t) { var p = parts.find(function (x) { return x.type === t; }); return p ? p.value : '0'; };
  var dd = get('day').padStart(2, '0'), bulan = parseInt(get('month')) - 1, yyyy = get('year');
  var hh = get('hour').padStart(2, '0'), mm = get('minute').padStart(2, '0'), ss2 = get('second').padStart(2, '0');
  var namaHari = NAMA_HARI[new Date(d.toLocaleString('en-US', { timeZone: ZONA_WIB })).getDay()];
  var hasil = '';
  if (tampilkanHari) hasil += namaHari + ', ';
  hasil += dd + ' ' + NAMA_BULAN[bulan] + ' ' + yyyy;
  if (tampilkanWaktu) hasil += ' | ' + hh + ':' + mm + ':' + ss2 + ' WIB';
  return hasil;
}
function formatRupiahTitik_(angka) {
  var n = Math.floor(Math.abs(Number(angka) || 0));
  var s = String(n);
  var hasil = '';
  var len = s.length;
  for (var i = 0; i < len; i++) {
    if (i > 0 && (len - i) % 3 === 0) hasil += '.';
    hasil += s.charAt(i);
  }
  return hasil;
}
function formatRpGs_(n) { return 'Rp ' + (Number(n) || 0).toLocaleString('id-ID'); }
function ringkasanRupiah_(n) {
  var num = Number(n);
  if (!isFinite(num)) num = 0;
  var intVal = Math.floor(num);
  var negative = intVal < 0;
  var abs = Math.abs(intVal);
  var digits = String(abs);
  var withSep = '';
  while (digits.length > 3) {
    withSep = '.' + digits.slice(-3) + withSep;
    digits = digits.slice(0, -3);
  }
  withSep = digits + withSep;
  return 'Rp ' + (negative ? '-' : '') + withSep;
}
function parseTglIso_(s) {
  if (s == null) {
    throw new Error('Tanggal wajib diisi (format: dd/MM/yyyy).');
  }
  var str = String(s).trim();
  if (str === '') {
    throw new Error('Tanggal wajib diisi (format: dd/MM/yyyy).');
  }
  var m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(str);
  if (!m) {
    throw new Error('Format tanggal tidak valid (harus dd/MM/yyyy): "' + str + '".');
  }
  var dd = parseInt(m[1], 10);
  var mm = parseInt(m[2], 10);
  var yy = parseInt(m[3], 10);
  if (isNaN(dd) || isNaN(mm) || isNaN(yy) ||
    dd < 1 || dd > 31 || mm < 1 || mm > 12 || yy < 1900 || yy > 9999) {
    throw new Error('Tanggal tidak valid: "' + str + '".');
  }
  var d = new Date(yy, mm - 1, dd, 0, 0, 0, 0);
  if (d.getFullYear() !== yy || d.getMonth() !== (mm - 1) || d.getDate() !== dd) {
    throw new Error('Tanggal tidak valid: "' + str + '".');
  }
  return d;
}
function formatTglIso_(d) {
  if (!(d instanceof Date) || isNaN(d.getTime())) {
    throw new Error('formatTglIso_: argumen harus Date yang valid.');
  }
  return Utilities.formatDate(d, ZONA_WIB, 'dd/MM/yyyy');
}
function parseTanggalVoucher_(s) {
  if (!s) return null;
  var str = String(s).trim();
  var bulanMap = {
    'januari': 1, 'februari': 2, 'maret': 3, 'april': 4, 'mei': 5, 'juni': 6,
    'juli': 7, 'agustus': 8, 'september': 9, 'oktober': 10, 'november': 11, 'desember': 12
  };
  var mFmt = str.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/);
  if (mFmt) {
    var ddF = parseInt(mFmt[1], 10);
    var mmF = bulanMap[mFmt[2].toLowerCase()];
    var yyF = parseInt(mFmt[3], 10);
    if (mmF && !isNaN(ddF) && !isNaN(yyF)) {
      var hhF = 23, mnF = 59;
      var tFmt = str.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?/);
      if (tFmt) { hhF = parseInt(tFmt[1], 10); mnF = parseInt(tFmt[2], 10); }
      return new Date(yyF, mmF - 1, ddF, hhF, mnF, 0);
    }
  }
  var sp = str.split(' ');
  var d = sp[0].split('/');
  if (d.length < 3) return null;
  var dd = parseInt(d[0], 10), mm = parseInt(d[1], 10) - 1, yy = parseInt(d[2], 10);
  var hh = 23, mn = 59;
  if (sp[1]) {
    var t = sp[1].split(':');
    if (t.length >= 2) { hh = parseInt(t[0], 10); mn = parseInt(t[1], 10); }
  }
  if (isNaN(dd) || isNaN(mm) || isNaN(yy)) return null;
  return new Date(yy, mm, dd, hh, mn, 0);
}
function timingSafeEqual_(a, b) {
  a = String(a || '');
  b = String(b || '');
  var len = Math.max(a.length, b.length);
  var result = 0;
  result |= (a.length ^ b.length);
  for (var i = 0; i < len; i++) {
    var charA = i < a.length ? a.charCodeAt(i) : 0;
    var charB = i < b.length ? b.charCodeAt(i) : 0;
    result |= (charA ^ charB);
  }
  return result === 0;
}
function withLock_(fn, timeoutMs) {
  var ms = (typeof timeoutMs === 'number' && timeoutMs > 0) ? timeoutMs : 10000;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(ms)) {
    throw new Error('Sistem sedang sibuk. Coba lagi sebentar.');
  }
  try {
    return fn();
  } finally {
    try { lock.releaseLock(); } catch (_e) { }
  }
}
function generateOTP_() {
  var uuid = Utilities.getUuid().replace(/-/g, '');
  var hexSegment = uuid.substring(0, 8);
  var numericValue = parseInt(hexSegment, 16);
  var otp = 100000 + (numericValue % 900000);
  return String(otp);
}
function buatToken() { return Utilities.getUuid().replace(/-/g, ''); }