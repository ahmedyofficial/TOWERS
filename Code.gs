/**
 * YEHIA - API للموقع (GitHub Pages) + تخزين في Google Sheet
 * 1) افتح Google Sheet جديد > Extensions > Apps Script، والصق الكود ده.
 * 2) غيّر ADMIN_PASSWORD تحت.
 * 3) Deploy > New deployment > Web app:
 *      Execute as: Me
 *      Who has access: Anyone
 *    وانسخ رابط /exec وحطه في index.html (YEHIA_API_URL).
 * البيانات بتتخزن في تاب YEHIA_DATA (key | part | value).
 * القراءة متاحة لأي حد معاه الرابط (عرض فقط). الكتابة محتاجة كلمة المرور.
 */
var SHEET_ID = '';          // اختياري: ID الشيت لو السكريبت مش مربوط بيه
var DATA_SHEET = 'YEHIA_DATA';
var ADMIN_PASSWORD = 'غيّر-كلمة-المرور-دي';
var CHUNK = 40000;          // حد الخلية 50000 حرف

function getSpreadsheet_() {
  var ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('السكريبت مش مربوط بشيت. حط SHEET_ID في أول الكود.');
  return ss;
}

function getSheet_() {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DATA_SHEET);
    sh.getRange(1, 1, 1, 3).setValues([['key', 'part', 'value']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function loadAll_() {
  var sh = getSheet_();
  var last = sh.getLastRow();
  var out = {};
  if (last < 2) return out;
  var rows = sh.getRange(2, 1, last - 1, 3).getValues();
  var parts = {};
  rows.forEach(function (r) {
    if (!r[0]) return;
    (parts[r[0]] = parts[r[0]] || []).push({ i: Number(r[1]) || 0, v: String(r[2]) });
  });
  Object.keys(parts).forEach(function (k) {
    out[k] = parts[k].sort(function (a, b) { return a.i - b.i; }).map(function (p) { return p.v; }).join('');
    if (out[k] === '') delete out[k];
  });
  return out;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function isAdmin_(pw) {
  if (!ADMIN_PASSWORD || String(pw) !== ADMIN_PASSWORD) {
    Utilities.sleep(1000); // يبطّئ التخمين
    return false;
  }
  return true;
}

// قراءة: الكل يقدر يقرأ
function doGet() {
  try {
    return json_({ ok: true, data: loadAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// كتابة / تحقق من الباسورد
function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    if (!isAdmin_(body.pw)) return json_({ ok: false, error: 'غير مصرح: كلمة المرور غلط' });
    if (body.action === 'check') return json_({ ok: true });
    if (body.action === 'save') {
      saveKey_(String(body.key), String(body.value || ''));
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'طلب غير معروف' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function saveKey_(key, value) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = getSheet_();
    var last = sh.getLastRow();
    var keep = [];
    if (last > 1) {
      keep = sh.getRange(2, 1, last - 1, 3).getValues().filter(function (r) { return r[0] !== key; });
    }
    var add = [];
    for (var i = 0, p = 0; i < value.length; i += CHUNK, p++) add.push([key, p, value.substr(i, CHUNK)]);
    var all = keep.concat(add);
    if (last > 1) sh.getRange(2, 1, last - 1, 3).clearContent();
    if (all.length) sh.getRange(2, 1, all.length, 3).setNumberFormat('@').setValues(all);
  } finally {
    lock.releaseLock();
  }
}
