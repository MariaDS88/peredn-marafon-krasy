// Записує в таблицю «Учасниці марафону», хто з бота відкрив лендінг.
// Лендінг шле сюди POST {type:"view", tg:"<Telegram ID>", date:"..."} (посилання з бота виглядає так: .../?tg=<Telegram ID>).
//
// Як підключити:
// 1. Відкрий script.google.com, створи новий проєкт і встав сюди весь цей код.
// 2. Розгорнути > Нове розгортання > Веб-застосунок. Виконувати від імені: Я. Доступ: Усі.
// 3. Скопіюй адресу веб-застосунку і встав її в index.html у VIEW_URL.
//
// У таблиці на аркуші «Учасниці» скрипт сам додасть стовпці:
//   E - «Відкрила лендінг (перший раз)», F - «Скільки разів відкрила»
const SPREADSHEET_ID = '1En2ZBuh4NePa_Bi1kObzKLESlrMrG5spvbNrXeB2EGk';
const SHEET_NAME = 'Учасниці';

function doPost(e) {
  const d = JSON.parse((e.postData && e.postData.contents) || '{}');
  if (d.type !== 'view' || !/^\d{3,15}$/.test(String(d.tg || ''))) {
    return ContentService.createTextOutput('skip');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    if (!sh.getRange('E1').getValue()) {
      sh.getRange('E1:F1').setValues([['Відкрила лендінг (перший раз)', 'Скільки разів відкрила']]);
    }
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const i = ids.indexOf(String(d.tg));
    const when = String(d.date || '').slice(0, 40) || new Date();
    if (i === -1) {
      // людини ще нема в таблиці (відкрила лендінг, але бот її не записав)
      sh.appendRow(["'" + d.tg, '', '', '', when, 1]);
    } else {
      const row = i + 2;
      const first = sh.getRange(row, 5).getValue();
      const n = Number(sh.getRange(row, 6).getValue()) || 0;
      if (!first) sh.getRange(row, 5).setValue(when);
      sh.getRange(row, 6).setValue(n + 1);
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}
