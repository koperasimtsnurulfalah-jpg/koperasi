function sheetToObjects(sheet) {
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];
    var headers = data[0].map(function (h) { return String(h).trim(); });
    return data.slice(1)
        .filter(function (r) { return r.some(function (c) { return c !== '' && c !== null && c !== undefined; }); })
        .map(function (r) { var o = {}; headers.forEach(function (h, i) { o[h] = safeVal(r[i]); }); return o; });
}
function simpanSebagaiTeks(sheet, baris, kolom, nilai) {
    var cell = sheet.getRange(baris, kolom);
    cell.setNumberFormat('@STRING@');
    cell.setValue(String(nilai));
}
function getEmailAdmin_() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPg = ss.getSheetByName('Pengaturan');
        if (!sPg) return '';
        var rows = sheetToObjects(sPg);
        var row = rows.find(function (r) { return r['Key'] === 'email_admin'; });
        return row ? String(row['Value'] || '') : '';
    } catch (e) { return ''; }
}
function getKonfigurasi_(key) {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sPg = ss.getSheetByName('Pengaturan');
        if (!sPg) return '';
        var rows = sheetToObjects(sPg);
        var row = rows.find(function (r) { return r['Key'] === key; });
        return row ? String(row['Value'] || '') : '';
    } catch (e) { return ''; }
}

function getSheet_(name) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(name);
    if (!sheet) throw new Error('Sheet "' + name + '" tidak ditemukan.');
    return sheet;
}

function headerIndex_(sheet) {
    var raw = sheet.getDataRange().getValues();
    if (raw.length === 0) return {};
    var headers = raw[0].map(function (h) { return String(h).trim(); });
    var idx = {};
    for (var i = 0; i < headers.length; i++) {
        if (!Object.prototype.hasOwnProperty.call(idx, headers[i])) idx[headers[i]] = i;
    }
    return idx;
}

function findRowIndex_(sheet, colName, value) {
    var raw = sheet.getDataRange().getValues();
    if (raw.length === 0) return -1;
    var idx = headerIndex_(sheet);
    var col = Object.prototype.hasOwnProperty.call(idx, colName) ? idx[colName] : -1;
    if (col === -1) return -1;
    for (var i = 1; i < raw.length; i++) {
        if (String(raw[i][col]).trim() === value) return i + 1;
    }
    return -1;
}

function apiOk_(payload) {
    return Object.assign({ success: true }, payload);
}

function apiErr_(message) {
    return { success: false, message: message };
}