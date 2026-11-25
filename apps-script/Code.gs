/**
 * Смяна на контейнери – Красно село: връзка между приложението и тази таблица.
 *
 * Пускане (еднократно), от самата таблица:
 *   Разширения → Apps Script → изтрийте каквото има и поставете този код → Запазване
 *   Внедряване → Ново внедряване → Тип: Уеб приложение
 *   Изпълни като: Аз   ·   Кой има достъп: Всеки
 * Копирайте адреса, който завършва на /exec, и го дайте на Claude (отива в config.js).
 *
 * Листове:
 *   „Смени“   – по един ред за всяка смяна (стар номер -> нов номер)
 *   „Точки“   – точките в Красно село; срещу всяка се попълват новите син / жълт / зелен номер
 *   „Шофьори“ – имената, които приложението предлага (може да се редактира)
 *
 * След промяна на този код: Внедряване → Управление на внедряванията → молив →
 * Версия: Нова версия → Внедряване. Адресът /exec остава същият.
 */

var T_SWAPS = 'Смени';
var T_POINTS = 'Точки';
var T_DRIVERS = 'Шофьори';
var SWAP_HEAD = ['Дата и час', 'Шофьор', 'Цвят', 'Точка №', 'Адрес', 'Стар номер', 'Нов номер',
  'Бележка', 'GPS ширина', 'GPS дължина', 'Код на точката', 'ID на записа', 'GPS точност (м)', 'Метри до точката'];
var POINT_HEAD = ['Код', 'Точка №', 'Адрес', 'Ширина', 'Дължина', 'Нов син №', 'Нов жълт №', 'Нов зелен №'];
var COLORS = { 'Син': 1, 'Жълт': 1, 'Зелен': 1 };

function doGet(e) {
  return respond_(handle_(e && e.parameter ? e.parameter : {}));
}

function doPost(e) {
  var p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { p = {}; }
  return respond_(handle_(p));
}

function respond_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(p) {
  try {
    var ss = SpreadsheetApp.getActive();
    ensureSheets_(ss);
    if (p.action === 'save') return saveSwap_(ss, p.rec);
    if (p.action === 'delete') return deleteSwap_(ss, p.id);
    return readData_(ss);
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  }
}

function ensureSheets_(ss) {
  sheet_(ss, T_SWAPS, SWAP_HEAD);
  sheet_(ss, T_POINTS, POINT_HEAD);
  sheet_(ss, T_DRIVERS, ['Име']);
}

function sheet_(ss, name, head) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readData_(ss) {
  var drivers = rows_(ss.getSheetByName(T_DRIVERS), 1)
    .map(function (r) { return String(r[0]).trim(); }).filter(String);
  var swaps = rows_(ss.getSheetByName(T_SWAPS), SWAP_HEAD.length)
    .filter(function (r) { return r[11] !== ''; })
    .map(function (r) {
      return {
        t: r[0] instanceof Date ? r[0].getTime() : 0, driver: String(r[1]), color: String(r[2]),
        n: String(r[3]), st: String(r[4]), old: String(r[5]), nw: String(r[6]), note: String(r[7]),
        code: String(r[10]), id: String(r[11])
      };
    });
  return { ok: true, drivers: drivers, swaps: swaps };
}

/** Записва една смяна. Повторно изпращане на същия запис (същото ID) не прави втори ред. */
function saveSwap_(ss, r) {
  if (!r || !r.id || !r.nw || !COLORS[r.color]) return { ok: false, error: 'Непълен запис.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(T_SWAPS);
    if (findRow_(sh, 12, r.id) > 0) return { ok: true, duplicate: true };
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 4, 1, 4).setNumberFormat('@');
    sh.getRange(row, 1, 1, SWAP_HEAD.length).setValues([[
      new Date(r.t || Date.now()), txt_(r.driver), r.color, txt_(r.n), txt_(r.st), txt_(r.old), txt_(r.nw),
      txt_(r.note), r.lat == null ? '' : r.lat, r.lon == null ? '' : r.lon, txt_(r.code), txt_(r.id),
      r.acc == null ? '' : r.acc, r.dist == null ? '' : r.dist
    ]]);
    sh.getRange(row, 1).setNumberFormat('dd.mm.yyyy hh:mm');
    if (r.code) rebuildPoint_(ss, r.code);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Изтрива сгрешен запис (бутон „Изтрий“ в приложението). */
function deleteSwap_(ss, id) {
  if (!id) return { ok: false, error: 'Липсва запис.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ss.getSheetByName(T_SWAPS);
    var row = findRow_(sh, 12, id);
    if (row < 2) return { ok: true };
    var code = String(sh.getRange(row, 11).getValue());
    sh.deleteRow(row);
    if (code) rebuildPoint_(ss, code);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Обновява колоните „Нов син/жълт/зелен №“ за една точка в лист „Точки“. */
function rebuildPoint_(ss, code) {
  var pts = ss.getSheetByName(T_POINTS);
  var row = findRow_(pts, 1, code);
  if (row < 2) return;
  var out = { 'Син': [], 'Жълт': [], 'Зелен': [] };
  rows_(ss.getSheetByName(T_SWAPS), SWAP_HEAD.length).forEach(function (r) {
    if (String(r[10]) === String(code) && out[r[2]]) out[r[2]].push(String(r[6]));
  });
  pts.getRange(row, 6, 1, 3).setNumberFormat('@')
    .setValues([[out['Син'].join(', '), out['Жълт'].join(', '), out['Зелен'].join(', ')]]);
}

function rows_(sh, width) {
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
}

function findRow_(sh, col, value) {
  if (!sh || sh.getLastRow() < 2) return -1;
  var vals = sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]) === String(value)) return i + 2;
  return -1;
}

function txt_(v) { return v == null ? '' : String(v).trim().slice(0, 200); }
