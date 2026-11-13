function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  if (params['api'] === 'true') {
    return handleApiRequest_(e);
  }
  var html = HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(NAMA_KOPERASI)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  if (params.reset_token) {
    var content = html.getContent();
    var inject = '<script>window.__RESET_TOKEN__=' + JSON.stringify(String(params.reset_token)) + ';</script>';
    html.setContent(content.replace('</body>', inject + '</body>'));
  }
  return html;
}

function handleApiRequest_(e) {
  try {
    var params = e.parameter || {};
    var apiKey = params['key'] || '';
    var resType = params['resource'] || '';
    var storedKey = getKonfigurasi_('api_key_publik') || '';
    if (!storedKey || apiKey !== storedKey) {
      return ContentService.createTextOutput(JSON.stringify({ error: 'API key tidak valid.' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var data = [];
    if (resType === 'produk') {
      data = sheetToObjects(ss.getSheetByName('Produk') || null)
        .filter(function (r) { return r['ID_Produk'] && r['Status'] === 'Aktif'; })
        .map(function (p) { return { id: p['ID_Produk'], nama: p['Nama'], harga: p['Harga_Tunai'], stok: p['Stok'], kategori: p['ID_Kategori'] }; });
    } else if (resType === 'kategori') {
      data = sheetToObjects(ss.getSheetByName('Kategori') || null).filter(function (r) { return r['ID_Kategori']; });
    } else {
      return ContentService.createTextOutput(JSON.stringify({ error: 'Resource tidak dikenal.' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ success: true, data: data, total: data.length, timestamp: new Date().toISOString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (e) {
    return ContentService.createTextOutput(JSON.stringify({ error: e.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function include(filename) {
  return HtmlService.createTemplateFromFile(filename).evaluate().getContent();
}