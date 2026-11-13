const NAMA_KOPERASI = 'Koperasi Madrasah Nurul Falah';
const ZONA_WIB = 'Asia/Jakarta';
var ADMIN_ROLES = ['Super_Admin', 'Admin', 'Bendahara', 'Operator'];
var PERMISSION_MATRIX = {
 'kelola_anggota': ['Super_Admin', 'Admin'],
 'hapus_anggota': ['Super_Admin'],
 'kelola_produk': ['Super_Admin', 'Admin'],
 'approve_cicilan': ['Super_Admin', 'Admin', 'Bendahara'],
 'proses_transaksi': ['Super_Admin', 'Admin', 'Bendahara', 'Operator'],
 'kelola_simpanan': ['Super_Admin', 'Admin', 'Bendahara'],
 'lihat_laporan': ['Super_Admin', 'Admin', 'Bendahara'],
 'lihat_stok': ['Super_Admin', 'Admin', 'Bendahara', 'Operator'],
 'kelola_poin': ['Super_Admin', 'Admin'],
 'kelola_voucher': ['Super_Admin', 'Admin'],
 'kelola_pengumuman': ['Super_Admin', 'Admin'],
 'kelola_pengaturan': ['Super_Admin', 'Admin'],
 'kelola_role': ['Super_Admin'],
 'backup_data': ['Super_Admin', 'Admin'],
 'lihat_analitik': ['Super_Admin', 'Admin', 'Bendahara'],
 'kirim_wa': ['Super_Admin', 'Admin', 'Bendahara'],
 'export_data': ['Super_Admin', 'Admin', 'Bendahara'],
};
const NAMA_BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const NAMA_HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const SESI_DETIK = 14400;
const STOK_KRITIS = 5;
const MAX_BACKUP = 8;
const MAX_LOGIN_FAIL = 5;
const LOGIN_LOCK_TTL = 900;
function logAktivitas_(sesi, aksi, modul, detail, status) {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sLA = ss.getSheetByName('Log_Aktivitas');
        if (!sLA) return;
        sLA.appendRow([
            formatTanggal(new Date(), false, true),
            String(sesi ? sesi.id || '' : ''),
            String(sesi ? sesi.nama || '' : ''),
            String(sesi ? sesi.role || '' : ''),
            String(aksi || ''),
            String(modul || ''),
            String(detail || ''),
            String(status || 'Sukses')
        ]);
    } catch (e) { Logger.log('logAktivitas_ error: ' + e.message); }
}
var LEVEL_LOYALITAS = [
    { level: 0, namaLevel: 'Basic', batasBawah: 0, batasAtas: 250, pengganda: 1.0 },
    { level: 1, namaLevel: 'Perunggu', batasBawah: 250, batasAtas: 550, pengganda: 1.1 },
    { level: 2, namaLevel: 'Perak', batasBawah: 550, batasAtas: 900, pengganda: 1.2 },
    { level: 3, namaLevel: 'Emas', batasBawah: 900, batasAtas: 1300, pengganda: 1.3 },
    { level: 4, namaLevel: 'Platinum', batasBawah: 1300, batasAtas: 1750, pengganda: 1.4 },
    { level: 5, namaLevel: 'Diamond', batasBawah: 1750, batasAtas: null, pengganda: 1.5 }
];
var _origGetLaporan = getLaporanDataFase2;
