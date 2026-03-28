const BOT_TOKEN = '8795952382:AAGFauznfpjjzBf8RY5GhFQcZLQf39y6HPw';
const TZ = 'Europe/Moscow';

const SHEET_REPORTS = 'reports';
const SHEET_USERS = 'users';
const SHEET_SUBSCRIBERS = 'subscribers';

function setupProject() {
  ensureSheets_();
  clearProjectTriggers_();
  PropertiesService.getScriptProperties().deleteAllProperties();

  ScriptApp.newTrigger('pollTelegramUpdates')
    .timeBased()
    .everyMinutes(1)
    .create();

  ScriptApp.newTrigger('weeklyBroadcastTrigger')
    .timeBased()
    .everyMinutes(1)
    .create();
}

function clearProjectTriggers_() {
  const handlers = new Set(['pollTelegramUpdates', 'weeklyBroadcastTrigger']);
  for (const trigger of ScriptApp.getProjectTriggers()) {
    if (handlers.has(trigger.getHandlerFunction())) {
      ScriptApp.deleteTrigger(trigger);
    }
  }
}

function doGet() {
  return jsonOutput_({
    ok: true,
    service: 'iz-counter-gas',
    now: new Date().toISOString()
  });
}

function doPost(e) {
  try {
    ensureSheets_();
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    if (data.action === 'saveReport') {
      return jsonOutput_(saveReport_(data.report || {}));
    }

    if (data.action === 'getDayReport') {
      return jsonOutput_(getDayReport_(data.date || todayIso_()));
    }

    if (data.action === 'getWeekReport') {
      const from = data.from || addDaysIso_(todayIso_(), -6);
      const to = data.to || todayIso_();
      return jsonOutput_(getWeekReport_(from, to));
    }

    return jsonOutput_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOutput_({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ensureSheets_() {
  getOrCreateSheet_(SHEET_REPORTS, [
    'updated_at',
    'date',
    'source',
    'total_in_range',
    'izi_in_range',
    'iiz_in_range',
    'filtered_total',
    'top_links_json'
  ]);

  getOrCreateSheet_(SHEET_USERS, [
    'updated_at',
    'chat_id',
    'username',
    'first_name',
    'last_name',
    'type'
  ]);

  getOrCreateSheet_(SHEET_SUBSCRIBERS, [
    'updated_at',
    'chat_id',
    'enabled'
  ]);
}

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);

  if (!sheet) {
    sheet = ss.insertSheet(name);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  return sheet;
}

function saveReport_(report) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_REPORTS);
  const date = String(report.date || todayIso_());

  const row = [
    new Date().toISOString(),
    date,
    String(report.source || 'collector'),
    Number(report.total_in_range || 0),
    Number(report.izi_in_range || 0),
    Number(report.iiz_in_range || 0),
    Number(report.filtered_total || 0),
    JSON.stringify(report.top_links || [])
  ];

  const existingRow = findRowByDate_(sheet, date);
  if (existingRow > 0) {
    sheet.getRange(existingRow, 1, 1, row.length).setValues([row]);
    return { ok: true, updated: true, date };
  }

  sheet.appendRow(row);
  return { ok: true, created: true, date };
}

function findRowByDate_(sheet, date) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  const values = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(date)) {
      return i + 2;
    }
  }
  return -1;
}

function pollTelegramUpdates() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;

  try {
    ensureSheets_();

    const props = PropertiesService.getScriptProperties();
    let offset = Number(props.getProperty('tg_offset') || '0');

    const updates = telegramGetUpdates_(offset);
    for (let i = 0; i < updates.length; i++) {
      const upd = updates[i];
      handleTelegramUpdate_(upd);
      offset = Math.max(offset, Number(upd.update_id) + 1);
    }

    props.setProperty('tg_offset', String(offset));
  } finally {
    lock.releaseLock();
  }
}

function telegramGetUpdates_(offset) {
  let url = 'https://api.telegram.org/bot' + BOT_TOKEN + '/getUpdates?timeout=0&limit=50';
  if (offset > 0) {
    url += '&offset=' + encodeURIComponent(String(offset));
  }

  const res = UrlFetchApp.fetch(url, {
    method: 'get',
    muteHttpExceptions: true
  });

  const body = res.getContentText();
  const json = JSON.parse(body);

  if (!json.ok) {
    throw new Error('Telegram getUpdates error: ' + body);
  }

  return json.result || [];
}

function handleTelegramUpdate_(update) {
  const msg = update.message || update.edited_message;
  if (!msg || !msg.chat) return;

  const chat = msg.chat;
  const text = String(msg.text || '').trim();
  saveUser_(chat);

  if (!text) return;

  const command = text.split(/\s+/)[0].replace(/@.+$/, '').toLowerCase();

  if (command === '/start') {
    sendTelegramMessage_(chat.id,
      'Бот подключен.\n\n' +
      'Команды:\n' +
      '/day — отчет за сегодня\n' +
      '/week — отчет за последние 7 дней\n' +
      '/weekly_on — включить weekly\n' +
      '/weekly_off — выключить weekly\n' +
      '/weekly_status — статус weekly'
    );
    return;
  }

  if (command === '/day') {
    const report = getDayReport_(todayIso_());
    sendTelegramMessage_(chat.id, formatDayReport_(report));
    return;
  }

  if (command === '/week') {
    const from = addDaysIso_(todayIso_(), -6);
    const to = todayIso_();
    const report = getWeekReport_(from, to);
    sendTelegramMessage_(chat.id, formatWeekReport_(report));
    return;
  }

  if (command === '/weekly_on') {
    setWeeklySubscription_(chat.id, true);
    sendTelegramMessage_(chat.id, 'Готово. Еженедельный отчет включен.');
    return;
  }

  if (command === '/weekly_off') {
    setWeeklySubscription_(chat.id, false);
    sendTelegramMessage_(chat.id, 'Готово. Еженедельный отчет выключен.');
    return;
  }

  if (command === '/weekly_status') {
    const enabled = isWeeklyEnabled_(chat.id);
    sendTelegramMessage_(chat.id, enabled ? 'Weekly включен.' : 'Weekly выключен.');
    return;
  }

  sendTelegramMessage_(chat.id, 'Не понял команду. Используй /day, /week, /weekly_on, /weekly_off.');
}

function saveUser_(chat) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USERS);
  const row = [
    new Date().toISOString(),
    String(chat.id),
    String(chat.username || ''),
    String(chat.first_name || ''),
    String(chat.last_name || ''),
    String(chat.type || '')
  ];

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    sheet.appendRow(row);
    return;
  }

  const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(chat.id)) {
      sheet.getRange(i + 2, 1, 1, row.length).setValues([row]);
      return;
    }
  }

  sheet.appendRow(row);
}

function setWeeklySubscription_(chatId, enabled) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SUBSCRIBERS);
  const row = [
    new Date().toISOString(),
    String(chatId),
    enabled ? '1' : '0'
  ];

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    sheet.appendRow(row);
    return;
  }

  const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(chatId)) {
      sheet.getRange(i + 2, 1, 1, row.length).setValues([row]);
      return;
    }
  }

  sheet.appendRow(row);
}

function isWeeklyEnabled_(chatId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SUBSCRIBERS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const values = sheet.getRange(2, 2, lastRow - 1, 2).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(chatId)) {
      return String(values[i][1]) === '1';
    }
  }

  return false;
}

function getWeeklySubscribers_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SUBSCRIBERS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 2, lastRow - 1, 2).getValues();
  const out = [];

  for (let i = 0; i < values.length; i++) {
    if (String(values[i][1]) === '1') {
      out.push(String(values[i][0]));
    }
  }

  return out;
}

function sendTelegramMessage_(chatId, text) {
  const url = 'https://api.telegram.org/bot' + BOT_TOKEN + '/sendMessage';

  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      chat_id: String(chatId),
      text: text
    }),
    muteHttpExceptions: true
  });

  const body = res.getContentText();
  const json = JSON.parse(body);

  if (!json.ok) {
    throw new Error('Telegram sendMessage error: ' + body);
  }

  return json;
}

function getDayReport_(date) {
  const target = String(date || todayIso_());
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_REPORTS);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return { found: false, date: target };
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    if (String(row[1]) === target) {
      return {
        found: true,
        date: String(row[1]),
        source: String(row[2] || ''),
        total_in_range: Number(row[3] || 0),
        izi_in_range: Number(row[4] || 0),
        iiz_in_range: Number(row[5] || 0),
        filtered_total: Number(row[6] || 0),
        top_links: parseJsonSafe_(row[7], [])
      };
    }
  }

  return { found: false, date: target };
}

function getWeekReport_(from, to) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_REPORTS);
  const lastRow = sheet.getLastRow();

  const result = {
    found: false,
    from: from,
    to: to,
    total_in_range: 0,
    izi_in_range: 0,
    iiz_in_range: 0,
    filtered_total: 0,
    days: []
  };

  if (lastRow < 2) return result;

  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const date = String(row[1]);

    if (date >= from && date <= to) {
      result.found = true;
      result.total_in_range += Number(row[3] || 0);
      result.izi_in_range += Number(row[4] || 0);
      result.iiz_in_range += Number(row[5] || 0);
      result.filtered_total += Number(row[6] || 0);

      result.days.push({
        date: date,
        total_in_range: Number(row[3] || 0),
        izi_in_range: Number(row[4] || 0),
        iiz_in_range: Number(row[5] || 0),
        filtered_total: Number(row[6] || 0)
      });
    }
  }

  result.days.sort(function(a, b) {
    return a.date.localeCompare(b.date);
  });

  return result;
}

function formatDayReport_(report) {
  if (!report.found) {
    return 'За ' + report.date + ' данных пока нет.';
  }

  const lines = [
    '📊 Отчет за день',
    '',
    'Дата: ' + report.date,
    'Проверено всего: ' + report.total_in_range,
    'Найдено AI-материалов: ' + report.filtered_total,
    '-izi: ' + report.izi_in_range,
    '-iiz: ' + report.iiz_in_range
  ];

  if (report.top_links && report.top_links.length) {
    lines.push('');
    lines.push('Топ ссылки:');
    for (let i = 0; i < Math.min(5, report.top_links.length); i++) {
      lines.push('• ' + report.top_links[i]);
    }
  }

  return lines.join('\n');
}

function formatWeekReport_(report) {
  if (!report.found) {
    return 'За период ' + report.from + ' — ' + report.to + ' данных пока нет.';
  }

  const lines = [
    '📊 Отчет за неделю',
    '',
    'Период: ' + report.from + ' — ' + report.to,
    'Проверено всего: ' + report.total_in_range,
    'Найдено AI-материалов: ' + report.filtered_total,
    '-izi: ' + report.izi_in_range,
    '-iiz: ' + report.iiz_in_range,
    '',
    'По дням:'
  ];

  for (let i = 0; i < report.days.length; i++) {
    const day = report.days[i];
    lines.push(
      '• ' + day.date +
      ': всего ' + day.total_in_range +
      ', -izi ' + day.izi_in_range +
      ', -iiz ' + day.iiz_in_range
    );
  }

  return lines.join('\n');
}

function weeklyBroadcastTrigger() {
  const now = new Date();
  const weekday = Utilities.formatDate(now, TZ, 'u');
  const hm = Utilities.formatDate(now, TZ, 'HH:mm');

  if (!(weekday === '7' && hm === '20:00')) {
    return;
  }

  const props = PropertiesService.getScriptProperties();
  const key = Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm');
  const lastKey = String(props.getProperty('weekly_last_key') || '');

  if (lastKey === key) {
    return;
  }

  const subscribers = getWeeklySubscribers_();
  if (!subscribers.length) {
    props.setProperty('weekly_last_key', key);
    return;
  }

  const to = todayIso_();
  const from = addDaysIso_(to, -6);
  const report = getWeekReport_(from, to);
  const text = formatWeekReport_(report);

  for (let i = 0; i < subscribers.length; i++) {
    try {
      sendTelegramMessage_(subscribers[i], text);
    } catch (e) {}
  }

  props.setProperty('weekly_last_key', key);
}

function parseJsonSafe_(value, fallback) {
  try {
    return JSON.parse(value);
  } catch (e) {
    return fallback;
  }
}

function todayIso_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function addDaysIso_(iso, delta) {
  const parts = iso.split('-');
  const dt = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  dt.setDate(dt.getDate() + delta);
  return Utilities.formatDate(dt, TZ, 'yyyy-MM-dd');
}
