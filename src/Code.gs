/**
 * ระบบคัดกรองบุคคลที่มีความบกพร่อง
 * โรงเรียนองค์การอุตสาหกรรมป่าไม้ 2
 * ------------------------------------------------------------
 * Google Apps Script (Web App) + Google Sheets เป็นฐานข้อมูล
 * แบบคัดกรอง 4 แบบ:
 *   LD_P = ความบกพร่องทางการเรียนรู้ (ประถมศึกษา)
 *   LD_S = ความบกพร่องทางการเรียนรู้ (มัธยมศึกษา)
 *   ID   = ความบกพร่องทางสติปัญญา
 *   AU   = บุคคลออทิสติก
 */

var APP_NAME = 'ระบบคัดกรองบุคคลที่มีความบกพร่อง';

/* ---------- ตารางข้อมูล (ชื่อชีต : คอลัมน์) ---------- */
var SCHEMA = {
  Settings: ['key', 'value'],
  Students: ['id', 'year', 'studentCode', 'prefix', 'firstName', 'lastName', 'gender',
    'birthDate', 'level', 'room', 'no', 'parentName', 'note', 'updatedAt'],
  Screenings: ['id', 'year', 'round', 'formType', 'studentId', 'studentCode', 'prefix',
    'firstName', 'lastName', 'birthDate', 'ageY', 'ageM', 'level', 'room', 'evalDate',
    'answers', 'part1Found', 'readFound', 'writeFound', 'mathFound', 'behavFound',
    'result', 'resultManual', 'summary', 'comment',
    's1Id', 's1Name', 's1Cert', 's2Id', 's2Name', 's2Cert',
    'parentName', 'consent', 'willing', 'status', 'createdAt', 'updatedAt', 'updatedBy'],
  Screeners: ['id', 'year', 'prefix', 'name', 'position', 'certNo', 'phone', 'note',
    'active', 'certIssueNo', 'updatedAt'],
  Certificates: ['id', 'year', 'screenerId', 'screenerName', 'title', 'fileId', 'fileName', 'mimeType',
    'size', 'uploadedAt', 'uploadedBy'],
  Logs: ['time', 'user', 'action', 'detail']
};

var DEFAULT_SETTINGS = {
  schoolName: 'โรงเรียนองค์การอุตสาหกรรมป่าไม้ 2',
  affiliation: 'องค์การอุตสาหกรรมป่าไม้',
  currentYear: String(new Date().getFullYear() + 543 - (new Date().getMonth() < 4 ? 1 : 0)),
  years: '',
  levels: 'อ.1,อ.2,อ.3,ป.1,ป.2,ป.3,ป.4,ป.5,ป.6,ม.1,ม.2,ม.3',
  rooms: '1,2,3',
  themeColor: '#1f1c19',
  themeMode: 'light',
  directorName: '',
  directorPosition: 'ผู้อำนวยการโรงเรียนองค์การอุตสาหกรรมป่าไม้ 2',
  coordinatorName: '',
  coordinatorPosition: 'ครูผู้รับผิดชอบงานการศึกษาพิเศษ',
  logoUrl: '',
  directorSignUrl: '',
  pdfFolderId: '',
  certFolderId: '',
  checkMark: '✓',
  pdfInk: 'black',
  loginPassword: ''
};

/* ================= Web App ================= */
function doGet(e) {
  ensureSetup_();
  var t = HtmlService.createTemplateFromFile('Index');
  return t.evaluate()
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('ระบบคัดกรอง')
    .addItem('ตั้งค่าชีตเริ่มต้น', 'setupSheets')
    .addItem('เปิดลิงก์ระบบ (Web App)', 'showWebAppLink_')
    .addToUi();
}

function showWebAppLink_() {
  var url = ScriptApp.getService().getUrl();
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;padding:8px">' +
    (url ? '<a href="' + url + '" target="_blank">เปิดระบบคัดกรอง</a>' :
      'ยังไม่ได้ Deploy เป็น Web App (Deploy > New deployment > Web app)') + '</div>'
  ).setWidth(360).setHeight(90);
  SpreadsheetApp.getUi().showModalDialog(html, APP_NAME);
}

/* ================= Spreadsheet ================= */
function getSS_() {
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { }
  if (ss) return ss;
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { }
  }
  ss = SpreadsheetApp.create('ฐานข้อมูลระบบคัดกรอง - ' + DEFAULT_SETTINGS.schoolName);
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function setupSheets() {
  ensureSetup_(true);
  var s = getSettings_();
  var msg = 'ตั้งค่าชีตเรียบร้อย\n\nรหัสผ่านเข้าระบบ: ' + s.loginPassword +
    '\n(ดู/เปลี่ยนได้ในชีต Settings แถว loginPassword หรือเมนูตั้งค่าในเว็บ)' +
    '\n\nURL สำหรับ GitHub Pages = ลิงก์ Web App ที่ลงท้ายด้วย /exec';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { }
}

/* ================= ระบบล็อกอิน (ใช้ทั้งหน้าเว็บบน Apps Script และ GitHub Pages) ================= */
var CURRENT_USER = '';
var TOKEN_TTL = 21600; // 6 ชั่วโมง (สูงสุดของ CacheService)

function login_(p) {
  var s = getSettings_();
  var pass = String(s.loginPassword || '');
  if (!pass || String(p.password || '') !== pass) {
    Utilities.sleep(1200);
    throw new Error('รหัสผ่านไม่ถูกต้อง');
  }
  var name = String(p.name || '').trim().slice(0, 60) || 'ผู้ใช้';
  var token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  CacheService.getScriptCache().put('tok_' + token, name, TOKEN_TTL);
  log_('login', name);
  return { token: token, name: name };
}

function checkToken_(token) {
  if (!token) return null;
  var cache = CacheService.getScriptCache();
  var name = cache.get('tok_' + token);
  if (name) cache.put('tok_' + token, name, TOKEN_TTL); // ต่ออายุเมื่อมีการใช้งาน
  return name;
}

/* เรียกจาก GitHub Pages: POST {action, payload, token} (Content-Type: text/plain) */
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { }
  var out = api(body.action, body.payload, body.token);
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

function publicSettings_(s) {
  var c = {};
  Object.keys(s).forEach(function (k) { if (k !== 'loginPassword') c[k] = s[k]; });
  return c;
}

function ensureSetup_(force) {
  var cache = CacheService.getScriptCache();
  if (!force && cache.get('setup_ok_v4')) return;
  var ss = getSS_();
  Object.keys(SCHEMA).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    var cols = SCHEMA[name];
    if (!sh) {
      sh = ss.insertSheet(name);
    }
    var lastCol = Math.max(sh.getLastColumn(), 1);
    var head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    if (!head[0]) {
      sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    } else {
      // เพิ่มคอลัมน์ที่ขาด (รองรับการอัปเดตเวอร์ชัน)
      cols.forEach(function (c) {
        if (head.indexOf(c) < 0) {
          sh.getRange(1, sh.getLastColumn() + 1).setValue(c);
        }
      });
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#eef2ff');
    // เก็บทุกค่าเป็นข้อความ ป้องกัน Sheet แปลงวันที่/ตัวเลขเอง
    sh.getRange(1, 1, sh.getMaxRows(), sh.getLastColumn()).setNumberFormat('@');
  });
  var def = ss.getSheetByName('Sheet1') || ss.getSheetByName('แผ่น1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);

  // ค่าตั้งต้น
  var s = readSettingsRaw_();
  var add = [];
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
    if (!(k in s)) add.push([k, DEFAULT_SETTINGS[k]]);
  });
  if (add.length) {
    var sh2 = ss.getSheetByName('Settings');
    sh2.getRange(sh2.getLastRow() + 1, 1, add.length, 2).setValues(add);
  }
  if (!getSettings_().loginPassword) {
    saveSettings_({ loginPassword: String(Math.floor(100000 + Math.random() * 900000)) });
  }
  cache.put('setup_ok_v4', '1', 21600);
}

/* ---------- Table helpers ---------- */
function sheet_(name) { return getSS_().getSheetByName(name); }

function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
}

var TZ_ = null;
function tz_() {
  if (!TZ_) { try { TZ_ = getSS_().getSpreadsheetTimeZone(); } catch (e) { } TZ_ = TZ_ || 'Asia/Bangkok'; }
  return TZ_;
}
/* แปลงค่าจากชีตเป็นข้อความ: วันที่เก็บเป็น ค.ศ. รูปแบบ yyyy-MM-dd เสมอ
   (กันกรณีชีตตั้งภาษาไทยแล้วแปลงปี พ.ศ./ค.ศ. ผิด) */
function toStr_(v) {
  if (v instanceof Date) {
    var y = Number(Utilities.formatDate(v, tz_(), 'yyyy'));
    var hasTime = Utilities.formatDate(v, tz_(), 'HH:mm:ss') !== '00:00:00';
    var rest = Utilities.formatDate(v, tz_(), hasTime ? '-MM-dd HH:mm:ss' : '-MM-dd');
    if (y > 2400) y -= 543; else if (y < 1800) y += 543;
    return y + rest;
  }
  return v === null || v === undefined ? '' : String(v);
}

function readTable_(name, filterFn) {
  var sh = sheet_(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var head = headers_(sh);
  var data = sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues();
  var out = [];
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (row.join('') === '') continue;
    var o = { _row: i + 2 };
    for (var j = 0; j < head.length; j++) o[head[j]] = toStr_(row[j]);
    if (!filterFn || filterFn(o)) out.push(o);
  }
  return out;
}

function rowFromObj_(head, obj) {
  return head.map(function (h) {
    var v = obj[h];
    if (v === null || v === undefined) return '';
    if (typeof v === 'object') return JSON.stringify(v);
    return String(v);
  });
}

function upsert_(name, obj) {
  var sh = sheet_(name);
  var head = headers_(sh);
  var now = nowStr_();
  if ('updatedAt' in SCHEMA_INDEX_(name)) obj.updatedAt = now;
  if (!obj.id) {
    obj.id = Utilities.getUuid().slice(0, 8) + Date.now().toString(36);
    if (head.indexOf('createdAt') >= 0) obj.createdAt = now;
    appendObj_(sh, head, obj);
    return obj;
  }
  var row = findRowById_(sh, obj.id);
  if (row < 0) {
    if (head.indexOf('createdAt') >= 0 && !obj.createdAt) obj.createdAt = now;
    appendObj_(sh, head, obj);
  } else {
    var old = sh.getRange(row, 1, 1, head.length).getValues()[0];
    var merged = {};
    head.forEach(function (h, i) { merged[h] = toStr_(old[i]); });
    Object.keys(obj).forEach(function (k) { merged[k] = obj[k]; });
    sh.getRange(row, 1, 1, head.length).setNumberFormat('@').setValues([rowFromObj_(head, merged)]);
    obj = merged;
  }
  return obj;
}

/* เขียนแถวใหม่เป็น "ข้อความ" เสมอ ไม่ให้ Google Sheets แปลงวันที่เอง */
function appendObj_(sh, head, obj) {
  var r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, head.length).setNumberFormat('@').setValues([rowFromObj_(head, obj)]);
}

function SCHEMA_INDEX_(name) {
  var o = {};
  SCHEMA[name].forEach(function (c) { o[c] = true; });
  return o;
}

function findRowById_(sh, id) {
  if (sh.getLastRow() < 2) return -1;
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function deleteById_(name, id) {
  var sh = sheet_(name);
  var r = findRowById_(sh, id);
  if (r > 0) sh.deleteRow(r);
  return r > 0;
}

function bulkAppend_(name, objs) {
  if (!objs.length) return;
  var sh = sheet_(name);
  var head = headers_(sh);
  var rows = objs.map(function (o) { return rowFromObj_(head, o); });
  var start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, head.length).setNumberFormat('@').setValues(rows);
}

function nowStr_() {
  return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
}

function userEmail_() {
  if (CURRENT_USER) return CURRENT_USER;
  try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; }
}

function log_(action, detail) {
  try {
    sheet_('Logs').appendRow([nowStr_(), userEmail_(), action, String(detail || '').slice(0, 500)]);
  } catch (e) { }
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ================= Settings ================= */
function readSettingsRaw_() {
  var sh = sheet_('Settings');
  var o = {};
  if (!sh || sh.getLastRow() < 2) return o;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0] !== '') o[String(r[0])] = toStr_(r[1]);
  });
  return o;
}

function getSettings_() {
  var s = readSettingsRaw_();
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { if (!(k in s)) s[k] = DEFAULT_SETTINGS[k]; });
  return s;
}

function saveSettings_(obj) {
  var sh = sheet_('Settings');
  var cur = {};
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r, i) { cur[String(r[0])] = i + 2; });
  }
  Object.keys(obj).forEach(function (k) {
    var v = obj[k] === null || obj[k] === undefined ? '' : String(obj[k]);
    if (cur[k]) sh.getRange(cur[k], 2).setNumberFormat('@').setValue(v);
    else { sh.appendRow([k, v]); cur[k] = sh.getLastRow(); }
  });
  return getSettings_();
}

/* ================= API (เรียกจากหน้าเว็บ) ================= */
function api(action, payload, token) {
  try {
    ensureSetup_();
    payload = payload || {};
    if (action === 'login') return JSON.stringify({ ok: true, data: login_(payload) });
    if (action === 'publicInfo') {
      var ps = getSettings_();
      return JSON.stringify({ ok: true, data: { schoolName: ps.schoolName, themeColor: ps.themeColor, themeMode: ps.themeMode } });
    }
    var user = checkToken_(token);
    if (!user) return JSON.stringify({ ok: false, error: 'AUTH_REQUIRED' });
    CURRENT_USER = user;
    if (action === 'logout') { CacheService.getScriptCache().remove('tok_' + token); return JSON.stringify({ ok: true, data: true }); }
    var fn = API_[action];
    if (!fn) throw new Error('ไม่รู้จักคำสั่ง: ' + action);
    var res = fn(payload);
    return JSON.stringify({ ok: true, data: res });
  } catch (err) {
    return JSON.stringify({ ok: false, error: String(err && err.message || err) });
  }
}

var API_ = {
  /* โหลดข้อมูลเริ่มต้นของปีการศึกษา */
  bootstrap: function (p) {
    var s = getSettings_();
    var year = p.year || s.currentYear;
    return {
      settings: publicSettings_(s),
      year: year,
      years: listYears_(s),
      students: readTable_('Students', function (o) { return o.year === year; }).map(clean_),
      screenings: readTable_('Screenings', function (o) { return o.year === year; }).map(lightScreening_),
      screeners: readTable_('Screeners', function (o) { return o.year === year || o.year === ''; }).map(clean_),
      certificates: readTable_('Certificates', function (o) { return o.year === year; }).map(clean_),
      user: userEmail_(),
      sheetUrl: getSS_().getUrl()
    };
  },

  saveSettings: function (p) {
    return withLock_(function () {
      var input = p.settings || {};
      var np = String(input.newPassword || '').trim();
      delete input.newPassword; delete input.loginPassword;
      if (np) {
        if (np.length < 4) throw new Error('รหัสผ่านต้องมีอย่างน้อย 4 ตัวอักษร');
        input.loginPassword = np;
      }
      var s = saveSettings_(input);
      CacheService.getScriptCache().remove('assets_v1');
      log_('saveSettings', Object.keys(input).filter(function (k) { return k !== 'loginPassword'; }).join(',') + (np ? ',password' : ''));
      return publicSettings_(s);
    });
  },

  /* ---------- นักเรียน ---------- */
  saveStudent: function (p) {
    return withLock_(function () {
      var st = p.student;
      if (!st.year) st.year = getSettings_().currentYear;
      var res = clean_(upsert_('Students', st));
      log_('saveStudent', st.studentCode + ' ' + st.firstName);
      return res;
    });
  },

  deleteStudent: function (p) {
    return withLock_(function () { log_('deleteStudent', p.id); return deleteById_('Students', p.id); });
  },

  importStudents: function (p) {
    // p.rows = [{studentCode,prefix,firstName,lastName,...}], p.year, p.mode = 'upsert' | 'replace'
    return withLock_(function () {
      var year = p.year || getSettings_().currentYear;
      var sh = sheet_('Students');
      var existing = readTable_('Students', function (o) { return o.year === year; });
      if (p.mode === 'replace') {
        // ลบรายชื่อปีนี้ทั้งหมดก่อน (ลบจากล่างขึ้นบน)
        existing.map(function (o) { return o._row; }).sort(function (a, b) { return b - a; })
          .forEach(function (r) { sh.deleteRow(r); });
        existing = [];
      }
      var byKey = {};
      existing.forEach(function (o) { byKey[keyOf_(o)] = o; });
      var head = headers_(sh);
      var added = [], updated = 0;
      (p.rows || []).forEach(function (r) {
        r.year = year;
        var k = keyOf_(r);
        var ex = byKey[k];
        if (ex) {
          var merged = {};
          head.forEach(function (h) { merged[h] = (r[h] !== undefined && r[h] !== '') ? r[h] : ex[h]; });
          merged.id = ex.id; merged.updatedAt = nowStr_();
          sh.getRange(ex._row, 1, 1, head.length).setNumberFormat('@').setValues([rowFromObj_(head, merged)]);
          updated++;
        } else {
          r.id = Utilities.getUuid().slice(0, 8) + Date.now().toString(36) + added.length;
          r.updatedAt = nowStr_();
          added.push(r);
          byKey[k] = r;
        }
      });
      bulkAppend_('Students', added);
      log_('importStudents', year + ' add=' + added.length + ' upd=' + updated);
      return { added: added.length, updated: updated };
    });
  },

  /* ---------- การคัดกรอง ---------- */
  getScreening: function (p) {
    var r = readTable_('Screenings', function (o) { return o.id === p.id; })[0];
    return r ? clean_(r) : null;
  },

  saveScreening: function (p) {
    return withLock_(function () {
      var rec = p.record;
      rec.updatedBy = userEmail_();
      if (!rec.year) rec.year = getSettings_().currentYear;
      var res = upsert_('Screenings', rec);
      log_('saveScreening', rec.formType + ' ' + rec.firstName + ' ' + rec.lastName);
      return lightScreening_(clean_(res));
    });
  },

  deleteScreening: function (p) {
    return withLock_(function () { log_('deleteScreening', p.id); return deleteById_('Screenings', p.id); });
  },

  getScreeningsFull: function (p) {
    var ids = {};
    (p.ids || []).forEach(function (i) { ids[i] = true; });
    return readTable_('Screenings', function (o) { return ids[o.id]; }).map(clean_);
  },

  /* ประวัติการคัดกรองของนักเรียนคนเดียวกันทุกปี (จับคู่ด้วยเลขประจำตัว/ชื่อ) */
  studentHistory: function (p) {
    return readTable_('Screenings', function (o) {
      if (p.studentCode && o.studentCode === p.studentCode) return true;
      return o.firstName === p.firstName && o.lastName === p.lastName;
    }).map(clean_).sort(function (a, b) { return (b.year + b.evalDate).localeCompare(a.year + a.evalDate); });
  },

  /* ---------- ผู้คัดกรอง ---------- */
  saveScreener: function (p) {
    return withLock_(function () {
      var sc = p.screener;
      if (!sc.year) sc.year = getSettings_().currentYear;
      return clean_(upsert_('Screeners', sc));
    });
  },

  deleteScreener: function (p) {
    return withLock_(function () { return deleteById_('Screeners', p.id); });
  },

  /* ---------- ขึ้นปีการศึกษาใหม่ / ดึงข้อมูลไปปีถัดไป ---------- */
  carryOver: function (p) {
    return withLock_(function () { return carryOver_(p); });
  },

  /* ---------- ไฟล์/รูปภาพ ---------- */
  getAssets: function () {
    var cache = CacheService.getScriptCache();
    var c = cache.get('assets_v1');
    if (c) return JSON.parse(c);
    var s = getSettings_();
    var out = { logo: toDataUrl_(s.logoUrl), sign: toDataUrl_(s.directorSignUrl) };
    try { cache.put('assets_v1', JSON.stringify(out), 21600); } catch (e) { }
    return out;
  },

  uploadImage: function (p) {
    // p.dataUrl, p.name -> เก็บลง Drive แล้วคืน fileId
    var m = String(p.dataUrl).match(/^data:(.+?);base64,(.*)$/);
    if (!m) throw new Error('ไฟล์รูปไม่ถูกต้อง');
    var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], p.name || 'image');
    var file = getFolder_().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    CacheService.getScriptCache().remove('assets_v1');
    return { id: file.getId(), url: 'https://drive.google.com/uc?id=' + file.getId() };
  },

  savePdf: function (p) {
    // p.base64, p.name
    var blob = Utilities.newBlob(Utilities.base64Decode(p.base64), 'application/pdf', p.name || 'แบบคัดกรอง.pdf');
    var file = getFolder_().createFile(blob);
    log_('savePdf', p.name);
    return { id: file.getId(), url: file.getUrl(), name: file.getName() };
  },

  sheetUrl: function () { return getSS_().getUrl(); },

  /* ---------- ไฟล์ต้นฉบับแบบคัดกรอง + ฟอนต์ TH SarabunPSK (เก็บในไฟล์ Templates.html) ---------- */
  getTemplates: function () {
    var raw = HtmlService.createHtmlOutputFromFile('Templates').getContent();
    var out = {}, key = null, buf = [];
    raw.split(/\r?\n/).forEach(function (line) {
      var m = line.match(/^##(\w+)/);
      if (m) { if (key) out[key] = buf.join(''); key = m[1]; buf = []; }
      else if (key) buf.push(line.replace(/[^A-Za-z0-9+\/=]/g, ''));
    });
    if (key) out[key] = buf.join('');
    return out;
  },

  /* ---------- เกียรติบัตรของผู้คัดกรอง (อัปโหลด / ดาวน์โหลด) ---------- */
  uploadCertificate: function (p) {
    // p = {screenerId, title, name, mime, base64, year}
    var sc = readTable_('Screeners', function (o) { return o.id === p.screenerId; })[0];
    if (!sc) throw new Error('ไม่พบผู้คัดกรอง');
    var year = p.year || sc.year || getSettings_().currentYear;
    var blob = Utilities.newBlob(Utilities.base64Decode(p.base64), p.mime || 'application/octet-stream', p.name || 'certificate');
    var file = getCertFolder_(year).createFile(blob);
    var rec = withLock_(function () {
      return clean_(upsert_('Certificates', {
        year: year, screenerId: sc.id, screenerName: (sc.prefix || '') + sc.name, title: p.title || p.name,
        fileId: file.getId(), fileName: file.getName(), mimeType: blob.getContentType(), size: String(file.getSize()),
        uploadedAt: nowStr_(), uploadedBy: userEmail_()
      }));
    });
    log_('uploadCertificate', rec.screenerName + ' ' + rec.fileName);
    return rec;
  },

  downloadCertificate: function (p) {
    var c = readTable_('Certificates', function (o) { return o.id === p.id; })[0];
    if (!c) throw new Error('ไม่พบไฟล์');
    var blob = DriveApp.getFileById(c.fileId).getBlob();
    return { name: c.fileName, mime: blob.getContentType(), base64: Utilities.base64Encode(blob.getBytes()) };
  },

  deleteCertificate: function (p) {
    return withLock_(function () {
      var c = readTable_('Certificates', function (o) { return o.id === p.id; })[0];
      if (c) { try { DriveApp.getFileById(c.fileId).setTrashed(true); } catch (e) { } }
      log_('deleteCertificate', c ? c.fileName : p.id);
      return deleteById_('Certificates', p.id);
    });
  },

  renameCertificate: function (p) {
    return withLock_(function () { return clean_(upsert_('Certificates', { id: p.id, title: p.title })); });
  }
};

function getCertFolder_(year) {
  var s = getSettings_(), root = null;
  if (s.certFolderId) { try { root = DriveApp.getFolderById(s.certFolderId); } catch (e) { } }
  if (!root) {
    root = DriveApp.createFolder('ระบบคัดกรอง - เกียรติบัตรผู้คัดกรอง');
    saveSettings_({ certFolderId: root.getId() });
  }
  var it = root.getFoldersByName('ปีการศึกษา ' + year);
  return it.hasNext() ? it.next() : root.createFolder('ปีการศึกษา ' + year);
}

/* ---------- utilities ---------- */
function clean_(o) { var c = {}; for (var k in o) if (k !== '_row') c[k] = o[k]; return c; }

function lightScreening_(o) {
  var c = clean_(o);
  delete c.answers;
  return c;
}

function keyOf_(o) {
  if (o.studentCode) return 'C:' + String(o.studentCode).trim();
  return 'N:' + String(o.firstName || '').trim() + '|' + String(o.lastName || '').trim();
}

function listYears_(s) {
  var set = {};
  set[s.currentYear] = true;
  String(s.years || '').split(',').forEach(function (y) { if (y.trim()) set[y.trim()] = true; });
  ['Students', 'Screenings'].forEach(function (n) {
    var sh = sheet_(n);
    if (sh && sh.getLastRow() > 1) {
      var col = headers_(sh).indexOf('year') + 1;
      sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { if (r[0]) set[String(r[0])] = true; });
    }
  });
  return Object.keys(set).sort().reverse();
}

function getFolder_() {
  var s = getSettings_();
  if (s.pdfFolderId) {
    try { return DriveApp.getFolderById(s.pdfFolderId); } catch (e) { }
  }
  var f = DriveApp.createFolder('ระบบคัดกรอง - ไฟล์ PDF');
  saveSettings_({ pdfFolderId: f.getId() });
  return f;
}

function toDataUrl_(src) {
  if (!src) return '';
  try {
    var id = null;
    var m = String(src).match(/[-\w]{25,}/);
    if (!/^https?:/.test(src)) id = src;
    else if (/drive\.google\.com|docs\.google\.com/.test(src) && m) id = m[0];
    var blob;
    if (id) blob = DriveApp.getFileById(id).getBlob();
    else blob = UrlFetchApp.fetch(src, { muteHttpExceptions: true }).getBlob();
    return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) {
    return '';
  }
}

/* ---------- เลื่อนชั้น / ดึงข้อมูลไปปีการศึกษาใหม่ ---------- */
function carryOver_(p) {
  var s = getSettings_();
  var from = String(p.fromYear), to = String(p.toYear);
  if (!from || !to || from === to) throw new Error('กรุณาเลือกปีต้นทางและปลายทางให้ถูกต้อง');
  var levels = String(s.levels).split(',').map(function (x) { return x.trim(); }).filter(String);
  var result = { students: 0, graduated: 0, screenings: 0, screeners: 0, skipped: 0 };

  // 1) นักเรียน
  var targetStudents = readTable_('Students', function (o) { return o.year === to; });
  var tKeys = {};
  targetStudents.forEach(function (o) { tKeys[keyOf_(o)] = o; });
  var srcStudents = readTable_('Students', function (o) { return o.year === from; });
  var newStudents = [];
  var idMap = {}; // oldId -> new student obj
  if (p.copyStudents) {
    srcStudents.forEach(function (o, i) {
      var lv = o.level;
      if (p.promote) {
        var idx = levels.indexOf(o.level);
        if (idx < 0 || idx === levels.length - 1) { result.graduated++; return; }
        lv = levels[idx + 1];
      }
      var k = keyOf_(o);
      if (tKeys[k]) { idMap[o.id] = tKeys[k]; result.skipped++; return; }
      var n = clean_(o);
      n.id = Utilities.getUuid().slice(0, 8) + Date.now().toString(36) + i;
      n.year = to; n.level = lv; n.updatedAt = nowStr_();
      newStudents.push(n); idMap[o.id] = n; tKeys[k] = n;
    });
    bulkAppend_('Students', newStudents);
    result.students = newStudents.length;
  } else {
    srcStudents.forEach(function (o) { if (tKeys[keyOf_(o)]) idMap[o.id] = tKeys[keyOf_(o)]; });
  }

  // 2) ข้อมูลการคัดกรอง -> สร้างเป็น "ฉบับร่าง" ในปีใหม่ (ประเมินครั้งถัดไป)
  if (p.screeningMode && p.screeningMode !== 'none') {
    var src = readTable_('Screenings', function (o) { return o.year === from; });
    var existing = readTable_('Screenings', function (o) { return o.year === to; });
    var exKey = {};
    existing.forEach(function (o) { exKey[keyOf_(o) + '|' + o.formType] = true; });
    var toAdd = [];
    src.forEach(function (o, i) {
      if (p.screeningMode === 'found' && o.result !== 'พบ') return;
      if (exKey[keyOf_(o) + '|' + o.formType]) return;
      var n = clean_(o);
      var st = idMap[o.studentId];
      n.id = Utilities.getUuid().slice(0, 8) + Date.now().toString(36) + 's' + i;
      n.year = to;
      n.round = String((parseInt(o.round, 10) || 1) + 1);
      if (st) { n.studentId = st.id; n.level = st.level; n.room = st.room; }
      else if (p.promote) {
        var idx = levels.indexOf(o.level);
        if (idx >= 0 && idx < levels.length - 1) n.level = levels[idx + 1];
      }
      n.evalDate = '';
      n.ageY = ''; n.ageM = '';
      n.status = 'draft';
      n.createdAt = nowStr_(); n.updatedAt = nowStr_(); n.updatedBy = userEmail_();
      // ปรับแบบ LD ตามระดับชั้นใหม่ (ประถม -> มัธยม)
      if ((o.formType === 'LD_P' || o.formType === 'LD_S')) {
        var nt = /^ม/.test(n.level) ? 'LD_S' : 'LD_P';
        if (nt !== o.formType) { n.formType = nt; n.answers = ''; }
      }
      toAdd.push(n);
    });
    bulkAppend_('Screenings', toAdd);
    result.screenings = toAdd.length;
  }

  // 3) ผู้คัดกรอง
  if (p.copyScreeners) {
    var exS = {};
    readTable_('Screeners', function (o) { return o.year === to; }).forEach(function (o) { exS[o.name] = true; });
    var sAdd = readTable_('Screeners', function (o) { return o.year === from && !exS[o.name]; }).map(function (o, i) {
      var n = clean_(o);
      n.id = Utilities.getUuid().slice(0, 8) + Date.now().toString(36) + 'c' + i;
      n.year = to; n.certIssueNo = ''; n.updatedAt = nowStr_();
      return n;
    });
    bulkAppend_('Screeners', sAdd);
    result.screeners = sAdd.length;
  }

  // 4) บันทึกปีใหม่ในรายการปี + ตั้งเป็นปีปัจจุบัน (ถ้าเลือก)
  var years = String(s.years || '').split(',').filter(String);
  if (years.indexOf(to) < 0) years.push(to);
  var upd = { years: years.join(',') };
  if (p.setCurrent) upd.currentYear = to;
  saveSettings_(upd);
  log_('carryOver', from + '->' + to + ' ' + JSON.stringify(result));
  return result;
}
