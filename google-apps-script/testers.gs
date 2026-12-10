// Приймає дані доставки тестерів із сайту і записує їх у таблицю.
// Вставити в таблицю «Тестери - марафон краси (доставка)»: Розширення → Apps Script.
function doPost(e) {
  const d = JSON.parse(e.postData.contents || '{}');
  const sheet = SpreadsheetApp.getActive().getSheetByName('Замовлення');
  const clean = v => String(v || '').slice(0, 500);
  sheet.appendRow([
    clean(d.date) || new Date(),
    clean(d.name), "'" + clean(d.phone), clean(d.city), clean(d.np),
    clean(d.contact), clean(d.comment), 'Нове'
  ]);
  return ContentService.createTextOutput('ok');
}
