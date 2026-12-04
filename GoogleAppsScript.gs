/**
 * PPTX Sayacı: E-Tabloya yalnızca seçilen tek hücreye sayısal toplam yazar.
 * İlk kurulumda setApiToken() fonksiyonunu bir kez çalıştırıp uygulamada
 * kullanacağınız aynı anahtarı girin. Sonra bu dosyayı web uygulaması olarak dağıtın.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('PPTX Sayacı')
    .addItem('API anahtarını ayarla', 'setApiToken')
    .addToUi();
}

function setApiToken() {
  const ui = SpreadsheetApp.getUi();
  const result = ui.prompt('PPTX Sayacı', 'Uygulamadaki API anahtarını buraya yapıştırın:', ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton() !== ui.Button.OK) return;
  const token = result.getResponseText().trim();
  if (token.length < 32) {
    ui.alert('Anahtar en az 32 karakter olmalı. Uygulamada “Anahtar üret” düğmesini kullanın.');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('PPTX_SAYACI_TOKEN', token);
  ui.alert('API anahtarı kaydedildi.');
}

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const expected = PropertiesService.getScriptProperties().getProperty('PPTX_SAYACI_TOKEN');
    if (!expected || !data.token || data.token !== expected) return json_({ ok: false, error: 'Geçersiz API anahtarı.' });
    if (!Number.isInteger(data.count) || data.count < 0) return json_({ ok: false, error: 'Sayı geçersiz.' });
    if (typeof data.sheetName !== 'string' || typeof data.cell !== 'string' || !/^[A-Za-z]{1,3}[1-9][0-9]*$/.test(data.cell)) {
      return json_({ ok: false, error: 'Sayfa adı veya hücre adresi geçersiz.' });
    }
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(data.sheetName);
    if (!sheet) return json_({ ok: false, error: 'Hedef sayfa bulunamadı.' });
    sheet.getRange(data.cell.toUpperCase()).setValue(data.count);
    return json_({ ok: true, count: data.count, cell: data.sheetName + '!' + data.cell.toUpperCase() });
  } catch {
    return json_({ ok: false, error: 'İstek işlenemedi. Hedef hücreyi ve dağıtım izinlerini kontrol edin.' });
  }
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
