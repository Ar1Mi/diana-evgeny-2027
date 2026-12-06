/**
 * Анкета гостей «Рейс Навсегда» → Google-таблица.
 * Каждый пассажир — отдельная строка на листе «Ответы».
 * Повторная отправка с того же билета заменяет прежние строки.
 * Лист «Статистика» пересчитывается скриптом после каждого ответа
 * (без формул, поэтому не зависит от языка таблицы) и из меню «Свадьба».
 */
const SHEET_ANSWERS = 'Ответы';
const SHEET_STATS = 'Статистика';
const HEADERS = ['Время', 'Билет', 'Пассажир', 'Ночлег', 'Трансфер', 'Напитки', 'Свой вариант'];
const DRINKS = ['Красное вино', 'Белое вино', 'Игристое', 'Водка', 'Виски', 'Коньяк', 'Джин', 'Ром', 'Пиво', 'Без алкоголя'];
const YES = 'да';
const NO = 'нет';
const MAX_GUESTS = 8;
const MAX_ROWS = 2000;

/** Запустите один раз вручную: создаст листы и попросит доступ к таблице. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ensureSheets_(ss);
  refreshStats_(ss);
}

/** Меню «Свадьба → Обновить статистику» (например, после ручного удаления строк). */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Свадьба').addItem('Обновить статистику', 'refreshStats').addToUi();
}

function refreshStats() {
  refreshStats_(SpreadsheetApp.getActive());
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
      const ss = SpreadsheetApp.getActive();
      const sheet = ensureSheets_(ss);
      if (sheet.getLastRow() > MAX_ROWS) return json_({ ok: false, error: 'full' });
      removeTicket_(sheet, rows[0][1]);
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
      refreshStats_(ss);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: err && err.message === 'invalid' ? 'invalid' : 'server' });
  }
}

/** Диагностика: номер версии и проверка, что русские буквы в коде не испорчены. */
function doGet() {
  return json_({ ok: true, service: 'wedding-survey', version: 3, encoding: DRINKS[2] === 'Игристое' ? 'ok' : 'broken' });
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
    if (values.length === 1 && values[0] === 'yes') return YES;
    if (values.length === 1 && values[0] === 'no') return NO;
    throw new Error('invalid');
  }
  if (values.length === 1 && values[0] === 'none') return NO;
  if (!values.length) throw new Error('invalid');
  return values.indexOf(name) !== -1 ? YES : NO;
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
  return String(ticket).replace(/^'/, '').toLowerCase()
    .split(',').map(function (s) { return s.trim().replace(/^'/, ''); }).sort().join('|');
}

function ensureSheets_(ss) {
  let answers = ss.getSheetByName(SHEET_ANSWERS);
  if (!answers) answers = ss.insertSheet(SHEET_ANSWERS, 0);
  if (answers.getLastRow() === 0) {
    answers.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    answers.setFrozenRows(1);
    answers.getRange(2, 1, MAX_ROWS, 1).setNumberFormat('dd.mm.yyyy hh:mm');
  }
  if (!ss.getSheetByName(SHEET_STATS)) ss.insertSheet(SHEET_STATS);
  return answers;
}

/** Считает итоги по листу «Ответы» и записывает их числами на лист «Статистика». */
function refreshStats_(ss) {
  const answers = ss.getSheetByName(SHEET_ANSWERS);
  const stats = ss.getSheetByName(SHEET_STATS) || ss.insertSheet(SHEET_STATS);
  const last = answers ? answers.getLastRow() : 0;
  const rows = last > 1
    ? answers.getRange(2, 1, last - 1, HEADERS.length).getValues().filter(function (r) { return String(r[2]).trim(); })
    : [];

  const tickets = new Set(rows.map(function (r) { return key_(r[1]); }));
  const sleepers = rows.filter(function (r) { return r[3] === YES; }).map(function (r) { return String(r[2]); });
  const riders = rows.filter(function (r) { return r[4] === YES; }).map(function (r) { return String(r[2]); });
  const others = rows.filter(function (r) { return String(r[6]).trim(); }).map(function (r) { return r[2] + ': ' + r[6]; });
  const drinkCounts = DRINKS.map(function (d) {
    return [d, rows.filter(function (r) { return String(r[5]).split(', ').indexOf(d) !== -1; }).length];
  });

  const left = [
    ['Сводка', ''],
    ['Гостей ответило', rows.length],
    ['Анкет (билетов)', tickets.size],
    ['Нужен ночлег', sleepers.length],
    ['Едут трансфером', riders.length],
    ['', ''],
    ['Напитки', 'Гостей']
  ].concat(drinkCounts).concat([['', ''], ['Обновлено', new Date()]]);
  const lists = [
    ['Нужен ночлег'].concat(sleepers),
    ['Едут трансфером'].concat(riders),
    ['Свои варианты напитков'].concat(others)
  ];
  const height = Math.max(left.length, lists[0].length, lists[1].length, lists[2].length);
  const grid = [];
  for (let i = 0; i < height; i++) {
    const l = left[i] || ['', ''];
    grid.push([l[0], l[1], '', lists[0][i] || '', lists[1][i] || '', lists[2][i] || '']);
  }

  stats.clear();
  stats.getRange(1, 1, grid.length, 6).setValues(grid);
  stats.getRange(left.length, 2).setNumberFormat('dd.mm.yyyy hh:mm');
  stats.getRangeList(['A1', 'A7:B7', 'D1:F1']).setFontWeight('bold');
  stats.setColumnWidth(1, 170);
  stats.setColumnWidths(4, 3, 220);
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
