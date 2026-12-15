// Таблица, в которую попадают анкеты.
const SHEET_ID = '15KgoZsc6p7L8X6uTjrRa9HdMylzK9VVkkBBSzjjaucg';
// Приём анкет Connect Квиз: каждая запись становится строкой таблицы.
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d.consent || !d.name || !d.contact || !d.event || !(d.age >= 18 && d.age <= 99)) {
      return reply(false);
    }
    lock.waitLock(10000);
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Когда', 'Игра', 'Имя', 'Возраст', 'Контакт', 'Интересы', 'Цель', 'Telegram ID', 'Согласие']);
      sheet.setFrozenRows(1);
    }
    if (!sheet.getRange(1, 21).getValue()) {
      sheet.getRange(1, 14, 1, 8).setValues([['Общительность', 'Сильные темы', 'Опыт квизов', 'Чем занимается', 'С кем придёт', 'Пожелания', 'Пол', 'Ник друга']]);
    }
    sheet.appendRow([new Date(), safe(d.event), safe(d.name), Number(d.age), safe(d.contact),
      safe([].concat(d.interests || []).join(', ')), safe([].concat(d.goals || []).join(', ')),
      safe(d.telegramId), 'да', '', '', '', '', // J–M заполняет бот
      list(d.social), list(d.strong), list(d.exp), list(d.job), list(d.company), safe(d.wish), list(d.gender), safe(d.friend)]);
    return reply(true);
  } catch (err) {
    return reply(false);
  } finally {
    lock.releaseLock();
  }
}

function list(v) {
  return safe([].concat(v || []).join(', '));
}

// Текст не должен превращаться в формулу.
function safe(v) {
  const s = String(v == null ? '' : v).slice(0, 300);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok }))
    .setMimeType(ContentService.MimeType.JSON);
}
