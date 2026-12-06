/**
 * Анкета гостей «Рейс Навсегда» → Google-таблица.
 * Каждый пассажир — отдельная строка на листе «Ответы».
 * Повторная отправка с того же билета заменяет прежние строки.
 * Итоги считаются формулами на листе «Статистика».
 */
const SHEET_ANSWERS = 'Ответы';
const SHEET_STATS = 'Статистика';
const HEADERS = ['Время', 'Билет', 'Пассажир', 'Ночлег', 'Трансфер', 'Напитки', 'Свой вариант'];
const DRINKS = ['Красное вино', 'Белое вино', 'Игристое', 'Водка', 'Виски', 'Коньяк', 'Джин', 'Ром', 'Пиво', 'Без алкоголя'];
const MAX_GUESTS = 8;
const MAX_ROWS = 2000;

/** Запустите один раз вручную: создаст листы и попросит доступ к таблице. */
function setup() {
  ensureSheets_(SpreadsheetApp.getActive());
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > 8000) return json_({ ok: false, error: 'too_large' });
    const data = JSON.parse(raw);
    if (data && data.website) return json_({ ok: true }); // ловушка для ботов
    const rows = buildRows_(data);

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sheet = ensureSheets_(SpreadsheetApp.getActive());
      if (sheet.getLastRow() > MAX_ROWS) return json_({ ok: false, error: 'full' });
      removeTicket_(sheet, rows[0][1]);
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: err && err.message === 'invalid' ? 'invalid' : 'server' });
  }
}

function doGet() {
  return json_({ ok: true, service: 'wedding-survey' });
}

function buildRows_(data) {
  if (!data || typeof data !== 'object') throw new Error('invalid');
  const guests = list_(data.guests).map(function (g) { return clean_(g, 80); }).filter(Boolean);
  if (!guests.length || guests.length > MAX_GUESTS) throw new Error('invalid');
  if (new Set(guests).size !== guests.length) throw new Error('invalid');
  const multi = guests.length > 1;
  const sleep = list_(data.sleep);
  const transfer = list_(data.transfer);
  const drinks = list_(data.drinks);
  const ticket = guests.map(safe_).join(', ');
  const now = new Date();

  return guests.map(function (name, i) {
    const d = drinks[i] || {};
    const picked = list_(d.picked).filter(function (x) { return DRINKS.indexOf(x) !== -1; });
    const other = clean_(d.other, 80);
    if (!picked.length && !other) throw new Error('invalid');
    return [
      now,
      ticket,
      safe_(name),
      answer_(sleep, name, multi),
      answer_(transfer, name, multi),
      picked.join(', '),
      safe_(other)
    ];
  });
}

/** Одиночный билет: ['yes'] или ['no']. Групповой: имена или ['none']. */
function answer_(values, name, multi) {
  if (!multi) {
    if (values.length === 1 && values[0] === 'yes') return 'да';
    if (values.length === 1 && values[0] === 'no') return 'нет';
    throw new Error('invalid');
  }
  if (values.length === 1 && values[0] === 'none') return 'нет';
  if (!values.length) throw new Error('invalid');
  return values.indexOf(name) !== -1 ? 'да' : 'нет';
}

function removeTicket_(sheet, ticket) {
  const last = sheet.getLastRow();
  if (last < 2) return;
  const key = key_(ticket);
  const values = sheet.getRange(2, 2, last - 1, 1).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (key_(String(values[i][0])) === key) sheet.deleteRow(i + 2);
  }
}

function key_(ticket) {
  return String(ticket).toLowerCase().split(',').map(function (s) { return s.trim(); }).sort().join('|');
}

function ensureSheets_(ss) {
  let answers = ss.getSheetByName(SHEET_ANSWERS);
  if (!answers) answers = ss.insertSheet(SHEET_ANSWERS, 0);
  if (answers.getLastRow() === 0) {
    answers.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    answers.setFrozenRows(1);
    answers.getRange('A:A').setNumberFormat('dd.mm.yyyy hh:mm');
  }
  if (!ss.getSheetByName(SHEET_STATS)) buildStats_(ss.insertSheet(SHEET_STATS));
  return answers;
}

function buildStats_(sheet) {
  const A = "'" + SHEET_ANSWERS + "'!";
  const summary = [
    ['Сводка', ''],
    ['Гостей ответило', '=COUNTA(' + A + 'C2:C)'],
    ['Анкет (билетов)', '=COUNTUNIQUE(' + A + 'B2:B)'],
    ['Нужен ночлег', '=COUNTIF(' + A + 'D2:D,"да")'],
    ['Едут трансфером', '=COUNTIF(' + A + 'E2:E,"да")'],
    ['', ''],
    ['Напитки', 'Гостей']
  ].concat(DRINKS.map(function (d) { return [d, '=COUNTIF(' + A + 'F2:F,"*' + d + '*")']; }));
  sheet.getRange(1, 1, summary.length, 2).setValues(summary);
  sheet.getRange(1, 4, 1, 3).setValues([['Нужен ночлег', 'Едут трансфером', 'Свои варианты напитков']]);
  sheet.getRange('D2').setFormula('=IFERROR(FILTER(' + A + 'C2:C,' + A + 'D2:D="да"),"—")');
  sheet.getRange('E2').setFormula('=IFERROR(FILTER(' + A + 'C2:C,' + A + 'E2:E="да"),"—")');
  sheet.getRange('F2').setFormula('=IFERROR(FILTER(' + A + 'C2:C&": "&' + A + 'G2:G,' + A + 'G2:G<>""),"—")');
  sheet.getRangeList(['A1', 'A7:B7', 'D1:F1']).setFontWeight('bold');
  sheet.setColumnWidth(1, 170);
  sheet.setColumnWidths(4, 3, 200);
}

function list_(v) {
  return Array.isArray(v) ? v.slice(0, 20) : [];
}

function clean_(v, max) {
  if (typeof v !== 'string') return '';
  return v.replace(/[\u0000-\u001F\u007F]+/g, ' ').trim().slice(0, max).trim();
}

/** Не даём тексту гостя стать формулой в таблице. */
function safe_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
