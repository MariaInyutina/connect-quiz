// Бот Connect Квиз: ответ на сообщения, подтверждения и напоминания.
// Токен хранится в «Настройки проекта → Свойства скрипта → BOT_TOKEN», не в коде.
const GAMES_TAB = 'Игры';
const TZ = 'Europe/Moscow';
const HELP_TEXT = 'Привет! Это Connect Квиз. Чтобы записаться на игру, нажмите кнопку «Записаться» слева от поля сообщения.';

// Запустить один раз вручную.
function setup() {
  const me = tg('getMe', {});
  if (!me.ok) throw new Error('Токен не подошёл. Проверьте свойство BOT_TOKEN.');
  const hook = tg('getWebhookInfo', {});
  if (!hook.ok || hook.result.url) throw new Error('У бота уже есть другой обработчик (webhook). Ничего не меняю.');

  const ss = SpreadsheetApp.openById(SHEET_ID);
  ss.setSpreadsheetTimeZone(TZ);
  const main = ss.getSheets()[0];
  main.getRange(1, 10, 1, 4).setValues([['Подтверждение', 'Дата отправлена', 'Напоминание за день', 'Напоминание за 2 часа']]);
  if (!ss.getSheetByName(GAMES_TAB)) {
    const g = ss.insertSheet(GAMES_TAB, ss.getSheets().length);
    g.getRange(1, 1, 4, 4).setValues([
      ['Игра', 'Дата и время', 'Адрес', 'Ссылка на чат'],
      ['Новогодний квиз', '', 'Золберг, 1-й Люсиновский пер., 3Б', ''],
      ['Классический квиз', '', 'Summer Punch, Столешников пер., 8', ''],
      ['Кино-квиз', '', 'Ketch Up, ул. Покровка, 10с2', '']
    ]);
    g.getRange('B2:B50').setNumberFormat('dd.mm.yyyy hh:mm');
    g.setFrozenRows(1);
  }
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'tick')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(1).create();
}

// Запускается по расписанию раз в минуту.
function tick() {
  const lock = LockService.getUserLock();
  if (!lock.tryLock(1000)) return;
  try {
    answerMessages();
    notifyPlayers();
  } finally {
    lock.releaseLock();
  }
}

function answerMessages() {
  const props = PropertiesService.getScriptProperties();
  const offset = Number(props.getProperty('OFFSET') || 0);
  const res = tg('getUpdates', { offset: offset, timeout: 0, allowed_updates: ['message'] });
  if (!res.ok || !res.result.length) return;
  const seen = {};
  res.result.forEach(u => {
    const m = u.message;
    if (m && m.chat.type === 'private' && !seen[m.chat.id]) {
      seen[m.chat.id] = true;
      tg('sendMessage', { chat_id: m.chat.id, text: HELP_TEXT });
    }
  });
  props.setProperty('OFFSET', String(res.result[res.result.length - 1].update_id + 1));
}

function readGames(ss) {
  const tab = ss.getSheetByName(GAMES_TAB);
  const games = {};
  if (!tab) return games;
  tab.getDataRange().getValues().slice(1).forEach(r => {
    games[String(r[0]).trim()] = {
      date: r[1] instanceof Date ? r[1] : null,
      address: String(r[2]).trim(),
      chat: String(r[3]).trim()
    };
  });
  return games;
}

function notifyPlayers() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheets()[0];
  const last = sheet.getLastRow();
  if (last < 2) return;
  const games = readGames(ss);
  const rows = sheet.getRange(2, 1, last - 1, 13).getValues();
  const now = new Date();
  let sent = 0;

  for (let i = 0; i < rows.length && sent < 20; i++) {
    const r = rows[i];
    const name = String(r[1]).trim();
    const chatId = String(r[7]).trim();
    const g = games[name];
    if (!g || !/^\d+$/.test(chatId)) continue;

    const hours = g.date ? (g.date - now) / 36e5 : null;
    if (hours !== null && hours <= 0) continue;
    const when = g.date ? Utilities.formatDate(g.date, TZ, 'dd.MM в HH:mm') : '';
    const info = g.date
      ? '\nИгра: ' + name + '\nКогда: ' + when + '\nГде: ' + g.address + (g.chat ? '\nЧат участников: ' + g.chat : '')
      : '';
    const mark = (col, value) => {
      sheet.getRange(i + 2, col).setValue(value);
      r[col - 1] = value;
    };
    // true, если сообщение ушло или отправить его этому человеку нельзя.
    const send = (col, text) => {
      const res = tg('sendMessage', { chat_id: chatId, text: text });
      sent++;
      if (res.ok) mark(col, now);
      else if (res.error_code === 400 || res.error_code === 403) mark(col, 'не доставлено');
      return res.ok;
    };

    if (!r[9]) {
      const text = g.date
        ? 'Вы записаны на Connect Квиз!' + info
        : 'Мы получили вашу анкету на игру «' + name + '». Дату пришлём сюда, как только назначим.';
      if (send(9 + 1, text) && g.date) {
        mark(11, now);
        if (hours <= 24) mark(12, now);
        if (hours <= 2) mark(13, now);
      }
    } else if (g.date && !r[10]) {
      if (send(11, 'Назначили дату игры Connect Квиз.' + info)) {
        if (hours <= 24) mark(12, now);
        if (hours <= 2) mark(13, now);
      }
    } else if (g.date && hours <= 2) {
      if (!r[12]) send(13, 'Совсем скоро начинаем! Ждём вас.' + info);
    } else if (g.date && hours <= 24) {
      if (!r[11]) send(12, 'Напоминаем об игре Connect Квиз.' + info);
    }
  }
}

function tg(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token) return { ok: false };
  try {
    const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token.trim() + '/' + method, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    return JSON.parse(res.getContentText());
  } catch (err) {
    return { ok: false }; // текст ошибки не пишем: в нём был бы токен
  }
}
