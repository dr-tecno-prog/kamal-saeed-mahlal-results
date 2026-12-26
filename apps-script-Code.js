/**
 * نتيجة مدرسة كمال سعيد مهلهل — خدمة الاستعلام
 * السكربت ده بيرجّع نتيجة طالب واحد بس، والشيت نفسه يفضل مقفول (مش متاح للقراءة العامة).
 *
 * طريقة التشغيل (مرة واحدة): Extensions → Apps Script → الصق الكود ده → Deploy → New deployment
 * → Web app → Execute as: Me → Who has access: Anyone → Deploy → Authorize.
 */

/* ===== الإعدادات ===== */
var SHEET_ID = '';        // لو السكربت مربوط بالشيت (Extensions → Apps Script) سيبه فاضي.
                          // لو مش مربوط، حط معرّف الشيت: الجزء اللي بين /d/ و /edit
var SHEET_NAME = '';      // اسم التاب. فاضي = أول تاب في الشيت
var MAX_REQUESTS_PER_MINUTE = 90;   // حد أقصى للطلبات في الدقيقة (حماية من السحب الجماعي)

function doGet(e) {
  var p = (e && e.parameter) || {};
  var out = lookup_(p.id);
  var body = JSON.stringify(out);

  // JSONP: يسمح للموقع يستدعيه من غير مشاكل CORS
  var cb = String(p.callback || '');
  if (/^[A-Za-z_$][A-Za-z0-9_$.]{0,60}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + body + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

/* ===== الحماية ===== */
function allowRequest_() {
  try {
    var cache = CacheService.getScriptCache();
    var key = 'rl_' + Math.floor(Date.now() / 60000);
    var n = Number(cache.get(key) || 0);
    if (n >= MAX_REQUESTS_PER_MINUTE) return false;
    cache.put(key, String(n + 1), 130);
    return true;
  } catch (err) {
    return true; // لو الكاش مش شغال، منمنعش الخدمة
  }
}

/* ===== أدوات ===== */
function onlyDigits_(v) {
  return String(v == null ? '' : v)
    .replace(/[٠-٩]/g, function (d) { return String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)); })
    .replace(/[^0-9]/g, '');
}

function norm_(v) {
  return String(v == null ? '' : v)
    .replace(/[\u064B-\u0652\u0670\u0640]/g, '')
    .replace(/[إأآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/[ؤئ]/g, 'ء')
    .replace(/\s+/g, ' ').trim().toLowerCase();
}

function getSheet_() {
  var ss;
  if (SHEET_ID) ss = SpreadsheetApp.openById(SHEET_ID);
  else ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('no_spreadsheet');
  return SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
}

function isNum_(v) {
  if (v === '' || v === null || v === undefined) return false;
  return isFinite(Number(String(v).replace(/%/g, '').trim()));
}

function fmtNum_(v) {
  var n = Number(v);
  if (!isFinite(n)) return String(v);
  return String(Math.round(n * 100) / 100);
}

function isThirdPrep_(grade) {
  var n = norm_(grade);
  return n.indexOf('ثالث') >= 0 && n.indexOf('اعداد') >= 0;
}

/* ===== الاستعلام ===== */
function lookup_(rawId) {
  var digits = onlyDigits_(rawId);
  if (!digits) return { ok: false, reason: 'missing_id' };
  if (!allowRequest_()) return { ok: false, reason: 'busy' };

  var sh = getSheet_();
  if (!sh) return { ok: false, reason: 'no_sheet' };

  var values = sh.getDataRange().getValues();
  if (!values || values.length < 2) return { ok: false, reason: 'empty_sheet' };

  var headers = values[0];
  var m = { id: -1, name: -1, grade: -1, total: -1, pct: -1, status: -1, note: -1 };
  for (var i = 0; i < headers.length; i++) {
    var n = norm_(headers[i]);
    if (m.id < 0 && n.indexOf('قومي') >= 0) { m.id = i; continue; }
    if (m.name < 0 && (n.indexOf('اسم') >= 0 || n.indexOf('طالب') >= 0)) { m.name = i; continue; }
    if (m.grade < 0 && (n.indexOf('صف') >= 0 || n.indexOf('مرحل') >= 0)) { m.grade = i; continue; }
    if (m.total < 0 && n.indexOf('مجموع') >= 0) { m.total = i; continue; }
    if (m.pct < 0 && (n.indexOf('نسب') >= 0 || n.indexOf('مئوي') >= 0)) { m.pct = i; continue; }
    if (m.status < 0 && (n.indexOf('نتيج') >= 0 || n.indexOf('تقدير') >= 0 || n.indexOf('حاله') >= 0)) { m.status = i; continue; }
    if (m.note < 0 && n.indexOf('ملاحظ') >= 0) { m.note = i; continue; }
  }
  if (m.id < 0) return { ok: false, reason: 'no_id_column' };

  var row = null;
  for (var r = 1; r < values.length; r++) {
    if (onlyDigits_(values[r][m.id]) === digits) { row = values[r]; break; }
  }
  if (!row) {
    for (var r2 = 1; r2 < values.length; r2++) {
      var c = onlyDigits_(values[r2][m.id]);
      if (c !== '' && Number(c) === Number(digits)) { row = values[r2]; break; }
    }
  }
  if (!row) return { ok: false, reason: 'not_found' };

  var grade = m.grade >= 0 ? String(row[m.grade] || '') : '';
  if (isThirdPrep_(grade)) return { ok: true, thirdPrep: true, grade: grade };

  var used = {};
  [m.id, m.name, m.grade, m.total, m.pct, m.status, m.note].forEach(function (k) { if (k >= 0) used[k] = 1; });

  var subjects = [];
  for (var c2 = 0; c2 < headers.length; c2++) {
    if (used[c2]) continue;
    var v = row[c2];
    if (v === '' || v === null || v === undefined) continue;
    if (!isNum_(v)) continue;
    subjects.push({ n: String(headers[c2]).trim(), v: fmtNum_(v) });
  }

  return {
    ok: true,
    student: {
      name: m.name >= 0 ? String(row[m.name] || '') : '',
      grade: grade,
      status: m.status >= 0 ? String(row[m.status] || '') : '',
      subjects: subjects,
      total: (m.total >= 0 && row[m.total] !== '') ? fmtNum_(row[m.total]) : '',
      percent: m.pct >= 0 ? String(row[m.pct] || '') : '',
      note: m.note >= 0 ? String(row[m.note] || '') : ''
    }
  };
}
