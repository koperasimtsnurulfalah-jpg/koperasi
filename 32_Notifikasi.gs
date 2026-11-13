/**
 * 32_Notifikasi.gs
 * Komponen Notifikasi WhatsApp & Email.
 * Berisi semua pengirim email (kirimEmail*_) serta fungsi WhatsApp
 * (kirimNotifWA, testKoneksiWA, getLogWA) dan internal _kirimWAInternal.
 * Dipindahkan apa adanya dari Code.gs (behavior-preserving refactor).
 */
function kirimEmailOTP_(email, nama, kode) {
  var subject = 'Kode OTP Reset Password - ' + NAMA_KOPERASI;
  var plainBody = 'Assalamualaikum ' + nama + ',\n\n' +
    'Anda telah meminta reset password untuk akun Anda.\n\n' +
    'Kode OTP Anda: ' + kode + '\n\n' +
    'Kode ini berlaku selama 5 menit. Jangan bagikan kode ini kepada siapapun.\n\n' +
    'Jika Anda tidak meminta reset password, abaikan email ini.\n\n' +
    'Wassalamualaikum,\nAdmin ' + NAMA_KOPERASI;
  var htmlBody =
    '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #e5e7eb;border-radius:12px;overflow:hidden">' +
    '<div style="background:#047857;padding:24px 32px;">' +
    '<h1 style="color:white;margin:0;font-size:20px">Reset Password - Kode OTP</h1>' +
    '</div>' +
    '<div style="padding:32px;">' +
    '<p style="color:#6b7280">Assalamualaikum <strong>' + nama + '</strong>,</p>' +
    '<p style="color:#374151">Anda telah meminta reset password untuk akun Anda. Gunakan kode OTP berikut:</p>' +
    '<div style="text-align:center;margin:24px 0;">' +
    '<div style="display:inline-block;background:#f0fdf4;border:2px solid #047857;border-radius:12px;padding:16px 32px;">' +
    '<span style="font-size:32px;font-weight:bold;letter-spacing:8px;color:#047857">' + kode + '</span>' +
    '</div>' +
    '</div>' +
    '<p style="color:#374151;text-align:center;font-weight:bold">Kode ini berlaku selama 5 menit.</p>' +
    '<p style="color:#6b7280;font-size:13px;margin-top:24px">[PENTING] Jangan bagikan kode ini kepada siapapun termasuk pihak yang mengaku sebagai admin.</p>' +
    '<p style="color:#9ca3af;font-size:12px">Jika Anda tidak meminta reset password, abaikan email ini. Akun Anda tetap aman.</p>' +
    '</div>' +
    '</div>';
  try {
    GmailApp.sendEmail(email, subject, plainBody, { htmlBody: htmlBody });
  } catch (e) {
    logAktivitas_(
      { id: '', nama: email, role: '' },
      'KIRIM_OTP_GAGAL',
      'Auth',
      'Gagal mengirim email OTP ke: ' + email + '. Error: ' + e.message,
      'Gagal'
    );
    throw e;
  }
}
function kirimEmailKonfirmasiReset_(email, nama) {
  var subject = 'Password Berhasil Diubah - ' + NAMA_KOPERASI;
  var waktu = formatTanggal(new Date(), false, true);
  var emailAdmin = getEmailAdmin_() || 'admin@nurulfalah.sch.id';
  var plainBody = 'Assalamualaikum ' + nama + ',\n\n' +
    'Password akun Anda di ' + NAMA_KOPERASI + ' telah berhasil diubah pada ' + waktu + '.\n\n' +
    'Jika Anda yang melakukan perubahan ini, tidak ada tindakan lebih lanjut yang diperlukan.\n\n' +
    'PERINGATAN KEAMANAN:\n' +
    'Jika Anda TIDAK merasa melakukan perubahan ini, segera hubungi admin di ' + emailAdmin + ' untuk mengamankan akun Anda.\n\n' +
    'Wassalamualaikum,\nAdmin ' + NAMA_KOPERASI;
  var htmlBody =
    '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #e5e7eb;border-radius:12px;overflow:hidden">' +
    '<div style="background:#047857;padding:24px 32px;">' +
    '<h1 style="color:white;margin:0;font-size:20px">Password Berhasil Diubah</h1>' +
    '</div>' +
    '<div style="padding:32px;">' +
    '<p style="color:#6b7280">Assalamualaikum <strong>' + nama + '</strong>,</p>' +
    '<p style="color:#374151">Password akun Anda di <strong>' + NAMA_KOPERASI + '</strong> telah berhasil diubah pada:</p>' +
    '<p style="text-align:center;font-size:16px;font-weight:bold;color:#047857;margin:16px 0">' + waktu + '</p>' +
    '<p style="color:#374151">Jika Anda yang melakukan perubahan ini, tidak ada tindakan lebih lanjut yang diperlukan. Silakan login dengan password baru Anda.</p>' +
    '<div style="background:#fef2f2;border:1px solid #fecaca;border-radius:8px;padding:16px;margin:24px 0;">' +
    '<p style="color:#991b1b;margin:0 0 8px 0;font-weight:bold">[PERINGATAN KEAMANAN]</p>' +
    '<p style="color:#991b1b;margin:0;font-size:14px">Jika Anda <strong>TIDAK</strong> merasa melakukan perubahan ini, segera hubungi admin di <a href="mailto:' + emailAdmin + '" style="color:#991b1b">' + emailAdmin + '</a> untuk mengamankan akun Anda.</p>' +
    '</div>' +
    '<p style="color:#9ca3af;font-size:12px;margin-top:24px">Email ini dikirim secara otomatis oleh sistem ' + NAMA_KOPERASI + '. Mohon tidak membalas email ini.</p>' +
    '</div>' +
    '</div>';
  try {
    GmailApp.sendEmail(email, subject, plainBody, { htmlBody: htmlBody });
  } catch (e) {
    logAktivitas_(
      { id: '', nama: email, role: '' },
      'KIRIM_KONFIRMASI_RESET_GAGAL',
      'Auth',
      'Gagal mengirim email konfirmasi reset ke: ' + email + '. Error: ' + e.message,
      'Gagal'
    );
  }
}
function kirimEmailSelamatDatang_(email, nama) {
  var appUrl = ScriptApp.getService().getUrl();
  GmailApp.sendEmail(email,
    '[' + NAMA_KOPERASI + '] Selamat Datang, ' + nama + '!',
    'Assalamualaikum ' + nama + ',\n\n' +
    'Selamat bergabung dengan ' + NAMA_KOPERASI + '!\n\n' +
    'Akun Anda telah berhasil diaktifkan. Kini Anda dapat menikmati layanan:\n' +
    '- Berbelanja produk kebutuhan madrasah\n' +
    '- Mengajukan cicilan tanpa bunga\n' +
    '- Memantau riwayat transaksi kapan saja\n\n' +
    'Silakan login di:\n' + appUrl + '\n\n' +
    'Jika ada pertanyaan, hubungi admin koperasi.\n\n' +
    'Wassalamualaikum,\nAdmin ' + NAMA_KOPERASI,
    {
      htmlBody:
        '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #e5e7eb;border-radius:12px;overflow:hidden">' +
        '<div style="background:#047857;padding:24px 32px;"><h1 style="color:white;margin:0;font-size:20px">Koperasi Madrasah Nurul Falah</h1></div>' +
        '<div style="padding:32px;">' +
        '<h2 style="color:#1f2937;font-size:18px">Selamat Datang, ' + nama + '!</h2>' +
        '<p style="color:#6b7280">Akun Anda telah <strong style="color:#047857">berhasil diaktifkan</strong>. Kini Anda bisa:</p>' +
        '<ul style="color:#374151;line-height:2">' +
        '<li>Berbelanja produk kebutuhan madrasah</li>' +
        '<li>Mengajukan cicilan tanpa bunga (0%)</li>' +
        '<li>Memantau riwayat transaksi kapan saja</li></ul>' +
        '<p style="color:#374151;margin-top:20px">Silakan login melalui aplikasi untuk mulai menggunakan layanan kami.</p>' +
        '<p style="color:#9ca3af;font-size:12px;margin-top:24px">Jika ada pertanyaan, hubungi admin koperasi.</p>' +
        '</div></div>'
    }
  );
}
function kirimEmailKonfirmasiTrx_(email, nama, idTrx, tgl, total, detailProduk) {
  GmailApp.sendEmail(email,
    '[' + NAMA_KOPERASI + '] Konfirmasi Transaksi ' + idTrx,
    'Assalamualaikum ' + nama + ',\n\n' +
    'Transaksi Anda telah berhasil diproses.\n\n' +
    'ID Transaksi : ' + idTrx + '\n' +
    'Tanggal : ' + tgl + '\n' +
    'Total : Rp ' + Number(total).toLocaleString('id-ID') + '\n\n' +
    'Produk yang dibeli:\n' + detailProduk + '\n\n' +
    'Terima kasih telah berbelanja di ' + NAMA_KOPERASI + '.\n\n' +
    'Wassalamualaikum,\nAdmin Koperasi',
    {
      htmlBody:
        '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #e5e7eb;border-radius:12px;overflow:hidden">' +
        '<div style="background:#047857;padding:24px 32px;"><h1 style="color:white;margin:0;font-size:20px">Konfirmasi Transaksi</h1></div>' +
        '<div style="padding:32px;">' +
        '<p style="color:#6b7280">Assalamualaikum <strong>' + nama + '</strong>,</p>' +
        '<p style="color:#374151">Transaksi Anda telah berhasil diproses.</p>' +
        '<div style="background:#f9fafb;border-radius:8px;padding:16px;margin:16px 0">' +
        '<p style="margin:4px 0;color:#6b7280;font-size:13px">ID Transaksi: <strong style="color:#1f2937">' + idTrx + '</strong></p>' +
        '<p style="margin:4px 0;color:#6b7280;font-size:13px">Tanggal: <strong style="color:#1f2937">' + tgl + '</strong></p>' +
        '<p style="margin:4px 0;color:#6b7280;font-size:13px">Total: <strong style="color:#047857;font-size:16px">Rp ' + Number(total).toLocaleString('id-ID') + '</strong></p>' +
        '</div>' +
        '<p style="color:#374151;font-size:13px">Detail produk:<br/><pre style="background:#f3f4f6;padding:12px;border-radius:6px;font-size:12px">' + detailProduk + '</pre></p>' +
        '<p style="color:#9ca3af;font-size:12px">Terima kasih telah berbelanja di ' + NAMA_KOPERASI + '.</p>' +
        '</div></div>'
    }
  );
}
function kirimEmailCicilanDisetujui_(email, nama, idCicilan, namaProduk, hargaPerBulan, tenor, jadwalAngsuran) {
  GmailApp.sendEmail(email,
    '[' + NAMA_KOPERASI + '] Cicilan ' + idCicilan + ' Disetujui',
    'Assalamualaikum ' + nama + ',\n\n' +
    'Pengajuan cicilan Anda telah DISETUJUI!\n\n' +
    'ID Cicilan : ' + idCicilan + '\n' +
    'Produk : ' + namaProduk + '\n' +
    'Per Bulan : Rp ' + Number(hargaPerBulan).toLocaleString('id-ID') + '\n' +
    'Tenor : ' + tenor + ' bulan\n' +
    'Total : Rp ' + (Number(hargaPerBulan) * tenor).toLocaleString('id-ID') + '\n\n' +
    'Jadwal Angsuran:\n' + jadwalAngsuran + '\n\n' +
    'Silakan lakukan pembayaran setiap bulan sesuai jadwal di atas.\n\n' +
    'Wassalamualaikum,\nAdmin Koperasi'
  );
}
function kirimEmailCicilanDitolak_(email, nama, idCicilan, namaProduk, alasan) {
  GmailApp.sendEmail(email,
    '[' + NAMA_KOPERASI + '] Cicilan ' + idCicilan + ' Ditolak',
    'Assalamualaikum ' + nama + ',\n\n' +
    'Mohon maaf, pengajuan cicilan Anda tidak dapat kami setujui.\n\n' +
    'ID Cicilan : ' + idCicilan + '\n' +
    'Produk : ' + namaProduk + '\n' +
    'Alasan : ' + (alasan || 'Tidak memenuhi persyaratan.') + '\n\n' +
    'Jika ada pertanyaan, silakan hubungi admin koperasi.\n\n' +
    'Wassalamualaikum,\nAdmin Koperasi'
  );
}
function kirimEmailReminderAngsuran_(email, nama, namaProduk, jumlah, tglJatuhTempo, idAngsuran) {
  GmailApp.sendEmail(email,
    '[' + NAMA_KOPERASI + '] Reminder Angsuran - ' + tglJatuhTempo,
    'Assalamualaikum ' + nama + ',\n\n' +
    'Kami mengingatkan bahwa angsuran cicilan Anda akan segera jatuh tempo:\n\n' +
    'ID Angsuran : ' + idAngsuran + '\n' +
    'Produk : ' + namaProduk + '\n' +
    'Jumlah : Rp ' + Number(jumlah).toLocaleString('id-ID') + '\n' +
    'Jatuh Tempo : ' + tglJatuhTempo + '\n\n' +
    'Mohon segera lakukan pembayaran sebelum jatuh tempo.\n\n' +
    'Wassalamualaikum,\nAdmin Koperasi'
  );
}
function kirimEmailPendaftaranBaru_(emailAdmin, namaAnggota, emailAnggota, role, status) {
  GmailApp.sendEmail(emailAdmin,
    '[' + NAMA_KOPERASI + '] Pendaftaran Anggota Baru - ' + namaAnggota,
    'Assalamualaikum Admin,\n\n' +
    'Ada pendaftaran anggota baru yang perlu ditinjau:\n\n' +
    'Nama : ' + namaAnggota + '\n' +
    'Email : ' + emailAnggota + '\n' +
    'Role : ' + role + '\n' +
    'Status : ' + status + '\n\n' +
    (status === 'Pending' ? 'Mohon segera lakukan verifikasi dan aktivasi akun anggota baru ini.\n\n' : 'Akun telah langsung aktif (Masyarakat Umum).\n\n') +
    'Wassalamualaikum,\nSistem Koperasi NF'
  );
}
function kirimEmailAlertStokKritis_(emailAdmin, kritisList) {
  var listText = kritisList.map(function (p) { return '- ' + p.nama + ': ' + p.stok + ' pcs'; }).join('\n');
  GmailApp.sendEmail(emailAdmin,
    '[' + NAMA_KOPERASI + '] Alert Stok Kritis - ' + kritisList.length + ' Produk',
    'Assalamualaikum Admin,\n\n' +
    'Berikut produk yang stoknya sudah kritis:\n\n' +
    listText + '\n\n' +
    'Mohon segera lakukan restock.\n\n' +
    'Wassalamualaikum,\nSistem Koperasi NF'
  );
}
function kirimEmailResetPassword_(email, nama, resetUrl) {
  GmailApp.sendEmail(email,
    '[' + NAMA_KOPERASI + '] Reset Password Akun Anda',
    'Assalamualaikum ' + nama + ',\n\n' +
    'Kami menerima permintaan reset password untuk akun Anda.\n\n' +
    'Klik link berikut untuk membuat password baru (berlaku 1 jam):\n' +
    resetUrl + '\n\n' +
    'Jika Anda tidak meminta reset password, abaikan email ini.\n\n' +
    'Wassalamualaikum,\nAdmin ' + NAMA_KOPERASI,
    {
      htmlBody:
        '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #e5e7eb;border-radius:12px;overflow:hidden">' +
        '<div style="background:#047857;padding:24px 32px;"><h1 style="color:white;margin:0;font-size:20px">Reset Password</h1></div>' +
        '<div style="padding:32px;">' +
        '<p style="color:#6b7280">Assalamualaikum <strong>' + nama + '</strong>,</p>' +
        '<p style="color:#374151">Kami menerima permintaan reset password untuk akun Anda.<br/>Klik tombol di bawah untuk membuat password baru:</p>' +
        '<div style="text-align:center;margin:24px 0">' +
        '<a href="' + resetUrl + '" style="background:#047857;color:white;padding:12px 28px;border-radius:8px;text-decoration:none;font-weight:bold;display:inline-block">Reset Password Sekarang</a>' +
        '</div>' +
        '<p style="color:#9ca3af;font-size:12px">Link ini berlaku selama <strong>1 jam</strong>. Jika Anda tidak meminta reset password, abaikan email ini.</p>' +
        '</div></div>'
    }
  );
}
function kirimEmailAkunTerkunci_(email) {
  var emailAdmin = getEmailAdmin_();
  if (!emailAdmin) return;
  GmailApp.sendEmail(emailAdmin,
    '[' + NAMA_KOPERASI + '] Percobaan Login Mencurigakan',
    'Assalamualaikum Admin,\n\n' +
    'Akun dengan email "' + email + '" telah dikunci sementara karena ' + MAX_LOGIN_FAIL + 'x percobaan login gagal berturut-turut.\n\n' +
    'Waktu kejadian: ' + formatTanggal(new Date(), true, true) + '\n\n' +
    'Jika ini bukan aktivitas normal, harap segera periksa.\n\n' +
    'Wassalamualaikum,\nSistem Keamanan Koperasi NF'
  );
}
function kirimNotifWA(tok, noHp, pesan, idReferensi) {
  try {
    var sesi = cekIzin(tok, 'kirim_wa');
    var apiToken = getKonfigurasi_('wa_api_token');
    if (!apiToken) throw new Error('Token API WhatsApp belum diatur di Pengaturan (wa_api_token).');
    var result = _kirimWAInternal(noHp, pesan, idReferensi || '', sesi.nama);
    return result;
  } catch (e) { return { success: false, message: e.message }; }
}
function _kirimWAInternal(noHp, pesan, idReferensi, oleh) {
  try {
    var apiToken = getKonfigurasi_('wa_api_token');
    var provider = getKonfigurasi_('wa_api_provider') || 'fonnte';
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sWA = ss.getSheetByName('Notif_WA');
    if (!apiToken) throw new Error('wa_api_token belum diatur.');
    noHp = String(noHp || '').trim().replace(/[\s\-]/g, '');
    if (noHp.startsWith('0')) noHp = '62' + noHp.slice(1);
    if (!noHp.startsWith('62')) noHp = '62' + noHp;
    var endpoint = 'https://api.fonnte.com/send';
    if (provider === 'wablas') endpoint = 'https://console.wablas.com/api/send-message';
    var payload = { target: noHp, message: pesan };
    var options = {
      method: 'post', contentType: 'application/json',
      headers: { Authorization: apiToken },
      payload: JSON.stringify(payload), muteHttpExceptions: true
    };
    var resp = UrlFetchApp.fetch(endpoint, options);
    var resCode = resp.getResponseCode();
    var resText = resp.getContentText();
    var status = resCode === 200 ? 'Terkirim' : 'Gagal';
    if (sWA) {
      var newId = 'WA' + String(Date.now()).slice(-8);
      sWA.appendRow([newId, noHp, pesan.substring(0, 100), status,
        formatTanggal(new Date(), false, true), idReferensi || '', resText.substring(0, 200)]);
    }
    if (resCode !== 200) throw new Error('API WA error ' + resCode + ': ' + resText.substring(0, 100));
    return { success: true, message: 'Pesan WA terkirim ke ' + noHp };
  } catch (e) {
    Logger.log('_kirimWAInternal error: ' + e.message);
    return { success: false, message: e.message };
  }
}
function testKoneksiWA(tok) {
  try {
    var sesi = cekIzin(tok, 'kirim_wa');
    var waAdmin = getKonfigurasi_('wa_admin');
    if (!waAdmin) throw new Error('Nomor WA admin (wa_admin) belum diatur di Pengaturan.');
    var pesan = '[TEST] Notifikasi WhatsApp ' + NAMA_KOPERASI + ' berhasil terhubung. Dikirim: ' + formatTanggal();
    return _kirimWAInternal(waAdmin, pesan, 'TEST', sesi.nama);
  } catch (e) { return { success: false, message: e.message }; }
}
function getLogWA(tok, limit) {
  try {
    cekIzin(tok, 'kirim_wa');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sWA = ss.getSheetByName('Notif_WA');
    if (!sWA || sWA.getLastRow() <= 1) return { success: true, data: [] };
    var rows = sheetToObjects(sWA).filter(function (r) { return r['ID_Notif']; })
      .reverse().slice(0, limit || 30);
    return { success: true, data: rows };
  } catch (e) { return { success: false, message: e.message }; }
}

function kirimEmailOtpPendaftaran_(email, kode) {
  var subject = 'Kode Verifikasi Pendaftaran - ' + NAMA_KOPERASI;
  var plainBody = 'Assalamualaikum,\n\n' +
    'Anda sedang mendaftar sebagai anggota di ' + NAMA_KOPERASI + '.\n\n' +
    'Kode Verifikasi Email Anda: ' + kode + '\n\n' +
    'Masukkan kode ini pada formulir pendaftaran untuk memverifikasi email Anda. ' +
    'Kode berlaku selama 5 menit. Jangan bagikan kode ini kepada siapapun.\n\n' +
    'Jika Anda tidak melakukan pendaftaran, abaikan email ini.\n\n' +
    'Wassalamualaikum,\nAdmin ' + NAMA_KOPERASI;
  var htmlBody =
    '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;border:1px solid #e5e7eb;border-radius:12px;overflow:hidden">' +
      '<div style="background:#047857;padding:24px 32px;">' +
        '<h1 style="color:white;margin:0;font-size:20px">Verifikasi Email Pendaftaran</h1>' +
      '</div>' +
      '<div style="padding:32px;">' +
        '<p style="color:#6b7280">Assalamualaikum,</p>' +
        '<p style="color:#374151">Anda sedang mendaftar sebagai anggota di <strong>' + NAMA_KOPERASI + '</strong>. Gunakan kode verifikasi berikut untuk melanjutkan pendaftaran:</p>' +
        '<div style="text-align:center;margin:24px 0;">' +
          '<div style="display:inline-block;background:#f0fdf4;border:2px solid #047857;border-radius:12px;padding:16px 32px;">' +
            '<span style="font-size:32px;font-weight:bold;letter-spacing:8px;color:#047857">' + kode + '</span>' +
          '</div>' +
        '</div>' +
        '<p style="color:#374151;text-align:center;font-weight:bold">Kode ini berlaku selama 5 menit.</p>' +
        '<p style="color:#6b7280;font-size:13px;margin-top:24px">[PENTING] Jangan bagikan kode ini kepada siapapun termasuk pihak yang mengaku sebagai admin.</p>' +
        '<p style="color:#9ca3af;font-size:12px">Jika Anda tidak melakukan pendaftaran, abaikan email ini.</p>' +
      '</div>' +
    '</div>';
  GmailApp.sendEmail(email, subject, plainBody, { htmlBody: htmlBody });
}
