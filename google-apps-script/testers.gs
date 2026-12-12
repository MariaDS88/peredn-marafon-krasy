// Приймає дані з сайту марафону і записує їх у таблицю «Тестери - марафон краси (доставка)».
// type "lead"  -> аркуш «Заявки» (ім'я і телефон, щоб зв'язатися)
// інакше       -> аркуш «Замовлення» (доставка тестерів)
function doPost(e) {
  const d = JSON.parse(e.postData.contents || '{}');
  const ss = SpreadsheetApp.getActive();
  const clean = v => String(v || '').slice(0, 500);
  if (d.type === 'lead') {
    ss.getSheetByName('Заявки').appendRow([
      clean(d.date) || new Date(), clean(d.name), "'" + clean(d.phone),
      clean(d.contact), clean(d.source), 'Нова'
    ]);
  } else {
    ss.getSheetByName('Замовлення').appendRow([
      clean(d.date) || new Date(),
      clean(d.name), "'" + clean(d.phone), clean(d.city), clean(d.np),
      clean(d.contact), clean(d.comment), 'Нове'
    ]);
  }
  return ContentService.createTextOutput('ok');
}
