/**
 * ระบบรายงานสถิติการมาโรงเรียน โรงเรียนบรรจบรักษ์
 * ฐานข้อมูล: Google Sheets   (ใช้คู่กับไฟล์ index.html)        by kruCom
 *
 * วิธีติดตั้ง
 *  1) สร้าง Google Sheets ใหม่ > ส่วนขยาย > Apps Script
 *  2) วางไฟล์นี้แทน Code.gs แล้วสร้างไฟล์ HTML ชื่อ index (วางเนื้อหา index.html) > บันทึก
 *  3) กลับไปที่ Google Sheets แล้วรีเฟรชหน้า จะมีเมนู "📊 ระบบสถิติ"
 *       - ติดตั้งระบบ            (ครั้งแรกจะขออนุญาตใช้งาน)
 *       - ตั้ง/เปลี่ยนรหัสครู
 *  4) ใน Apps Script: การทำให้ใช้งานได้ (Deploy) > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป
 *       ดำเนินการในฐานะ: ฉัน (Me)     ผู้มีสิทธิ์เข้าถึง: ทุกคน (Anyone)
 *  5) เมนู "ดูลิงก์" จะแสดงลิงก์ครู และลิงก์ผู้อำนวยการ (ดูได้อย่างเดียว)
 *
 * เมื่อแก้โค้ดภายหลัง: Deploy > จัดการการทำให้ใช้งานได้ > แก้ไข > เวอร์ชันใหม่
 */

var SHEETS = {
  settings: { name: 'ตั้งค่า', head: ['คีย์', 'ค่า'], text: [1, 2] },
  classes:  { name: 'ชั้นเรียน', head: ['ชั้น', 'ระดับ', 'ชาย', 'หญิง'], text: [1, 2] },
  reports:  { name: 'รายงาน', head: ['รหัส', 'ครั้งที่', 'วันที่', 'โรงเรียน', 'ผู้บันทึก', 'ผู้อำนวยการ', 'นับเตรียมอนุบาล',
              'นักเรียนเต็ม', 'มาเรียน', 'ป่วย', 'ลา', 'ขาด', 'ร้อยละมาเรียน', 'หมายเหตุ', 'สร้างเมื่อ', 'แก้ไขเมื่อ'],
              text: [1, 3, 4, 5, 6, 7, 14, 15, 16] },
  details:  { name: 'รายละเอียด', head: ['รหัสรายงาน', 'ครั้งที่', 'วันที่', 'ชั้น', 'ระดับ', 'เต็มชาย', 'เต็มหญิง',
              'มาชาย', 'มาหญิง', 'ป่วย', 'ลา', 'ขาด', 'หมายเหตุ'], text: [1, 3, 4, 5, 13] },
  signs:    { name: 'ลายเซ็น', head: ['รหัสรายงาน', 'ลายเซ็นผู้บันทึก'], text: [1, 2] }
};

var LEVELS = ['เตรียมอนุบาล', 'อนุบาล', 'ประถม'];
var TOKEN_SECONDS = 21600; // 6 ชั่วโมง
var SIGNATURE_LIMIT = 48000; // 1 เซลล์เก็บได้ไม่เกิน 50,000 ตัวอักษร

/* ---------------------------------------------------------------- หน้าเว็บ และเมนูในชีต */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('สถิติการมาเรียน | โรงเรียนบรรจบรักษ์')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📊 ระบบสถิติ')
    .addItem('ติดตั้งระบบ', 'menuSetup')
    .addItem('ตั้ง/เปลี่ยนรหัสครู', 'menuSetPin')
    .addItem('ดูลิงก์ครู และลิงก์ผู้อำนวยการ', 'menuShowLinks')
    .addToUi();
}

// ฟังก์ชันเมนูเรียก getUi() เป็นบรรทัดแรก จึงถูกเรียกจากหน้าเว็บไม่ได้
function menuSetup() {
  var ui = SpreadsheetApp.getUi();
  setup_();
  ui.alert('ติดตั้งเรียบร้อย', 'สร้างชีตข้อมูลแล้ว ขั้นต่อไปให้เลือกเมนู "ตั้ง/เปลี่ยนรหัสครู"', ui.ButtonSet.OK);
}

function menuSetPin() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('ตั้งรหัสครู', 'พิมพ์รหัสใหม่อย่างน้อย 6 ตัวอักษรหรือตัวเลข', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var pin = String(res.getResponseText()).trim();
  if (pin.length < 6) { ui.alert('รหัสต้องยาวอย่างน้อย 6 ตัว'); return; }
  setup_();
  var salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({
    PIN_SALT: salt,
    PIN_HASH: hash_(salt, pin),
    PIN_VER: Utilities.getUuid() // เปลี่ยนรหัสแล้ว อุปกรณ์เดิมต้องเข้าระบบใหม่
  });
  CacheService.getScriptCache().remove('pin_fail');
  ui.alert('บันทึกรหัสครูแล้ว');
}

function menuShowLinks() {
  var ui = SpreadsheetApp.getUi();
  setup_();
  var base = baseUrl_();
  if (!base) { ui.alert('ยังไม่ได้ทำให้ใช้งานได้ (Deploy) เป็นเว็บแอป'); return; }
  ui.alert('ลิงก์เว็บแอป',
    'ครู (แก้ไขได้ ต้องใส่รหัส)\n' + base +
    '\n\nผู้อำนวยการ (ดูได้อย่างเดียว)\n' + directorUrl_(base), ui.ButtonSet.OK);
}

/* ---------------------------------------------------------------- API เดียวสำหรับหน้าเว็บ */

function api(req) {
  try {
    req = req || {};
    var action = String(req.action || '');
    var data = req.data || {};
    if (!PropertiesService.getScriptProperties().getProperty('SHEET_ID')) setup_();

    if (action === 'login') return ok_(withLock_(function () { return login_(data.pin); }));

    var role = auth_(req.auth);
    if (action === 'load') return ok_(load_(role));
    if (action === 'signature') return ok_(signature_(data.id));

    if (role !== 'teacher') fail_('FORBIDDEN', 'ลิงก์นี้ดูข้อมูลได้อย่างเดียว');
    var writes = {
      saveReport: saveReport_,
      changeDate: changeDate_,
      deleteReport: deleteReport_,
      saveSettings: saveSettings_,
      saveClasses: saveClasses_,
      resetShareKey: resetShareKey_,
      logout: logout_
    };
    if (!Object.prototype.hasOwnProperty.call(writes, action)) fail_('BAD', 'ไม่รู้จักคำสั่ง');
    return ok_(withLock_(function () { return writes[action](data, req.auth); }));
  } catch (err) {
    return { ok: false, code: err.code || 'ERROR', message: err.message || String(err) };
  }
}

function ok_(data) { return { ok: true, data: data }; }

function fail_(code, message) {
  var e = new Error(message);
  e.code = code;
  throw e;
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var out = fn();
    SpreadsheetApp.flush();
    return out;
  } finally {
    lock.releaseLock();
  }
}

/* ---------------------------------------------------------------- สิทธิ์การใช้งาน */

function auth_(auth) {
  auth = auth || {};
  var props = PropertiesService.getScriptProperties();
  if (auth.token) {
    var ver = CacheService.getScriptCache().get('tk_' + String(auth.token));
    if (ver && ver === props.getProperty('PIN_VER')) return 'teacher';
    fail_('AUTH', 'หมดเวลาใช้งาน กรุณาใส่รหัสครูอีกครั้ง');
  }
  if (auth.key && String(auth.key) === props.getProperty('VIEW_KEY')) return 'director';
  fail_('AUTH', 'ลิงก์ไม่ถูกต้อง หรือไม่มีสิทธิ์เข้าถึง');
}

function login_(pin) {
  var props = PropertiesService.getScriptProperties();
  var cache = CacheService.getScriptCache();
  var saved = props.getProperty('PIN_HASH');
  if (!saved) fail_('NOPIN', 'ยังไม่ได้ตั้งรหัสครู ให้เปิด Google Sheets แล้วเลือกเมนู 📊 ระบบสถิติ > ตั้ง/เปลี่ยนรหัสครู');
  var fails = Number(cache.get('pin_fail') || 0);
  if (fails >= 5) fail_('LOCKED', 'ใส่รหัสผิดหลายครั้ง กรุณารอ 10 นาที');
  if (hash_(props.getProperty('PIN_SALT'), String(pin || '')) !== saved) {
    cache.put('pin_fail', String(fails + 1), 600);
    fail_('PIN', 'รหัสไม่ถูกต้อง');
  }
  cache.remove('pin_fail');
  var token = Utilities.getUuid();
  cache.put('tk_' + token, props.getProperty('PIN_VER'), TOKEN_SECONDS);
  return { token: token };
}

function logout_(data, auth) {
  CacheService.getScriptCache().remove('tk_' + String(auth.token));
  return {};
}

function hash_(salt, pin) {
  return Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + '|' + pin, Utilities.Charset.UTF_8));
}

/* ---------------------------------------------------------------- อ่านข้อมูล */

function load_(role) {
  var out = {
    role: role,
    settings: settings_(),
    classes: classes_(),
    reports: reports_()
  };
  if (role === 'teacher') {
    var base = baseUrl_();
    out.shareUrl = base ? directorUrl_(base) : '';
  } else {
    delete out.settings.webAppUrl;
  }
  return out;
}

function settings_() {
  var s = { schoolName: '', teacherName: '', directorName: '', countPreK: 'yes', webAppUrl: '' };
  rows_('settings').forEach(function (r) { s[String(r[0])] = text_(r[1]); });
  return s;
}

function classes_() {
  return rows_('classes').filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { name: text_(r[0]), level: text_(r[1]), m: num_(r[2]), f: num_(r[3]) };
  });
}

function reports_() {
  var tz = ss_().getSpreadsheetTimeZone();
  var detail = {};
  rows_('details').forEach(function (r) {
    var id = String(r[0]);
    (detail[id] = detail[id] || []).push({
      name: text_(r[3]), level: text_(r[4]),
      fm: num_(r[5]), ff: num_(r[6]), pm: num_(r[7]), pf: num_(r[8]),
      sick: num_(r[9]), leave: num_(r[10]), absent: num_(r[11]), note: text_(r[12])
    });
  });
  var signed = {};
  var signSheet = sheet_('signs');
  if (signSheet.getLastRow() > 1) {
    signSheet.getRange(2, 1, signSheet.getLastRow() - 1, 1).getValues()
      .forEach(function (r) { signed[String(r[0])] = true; });
  }
  return rows_('reports').filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var id = String(r[0]);
    return {
      id: id, no: num_(r[1]), date: dateStr_(r[2], tz),
      school: text_(r[3]), recorder: text_(r[4]), director: text_(r[5]),
      countPreK: String(r[6]) !== 'no', note: text_(r[13]),
      rows: detail[id] || [], signed: !!signed[id]
    };
  });
}

function signature_(id) {
  var found = rows_('signs').filter(function (r) { return String(r[0]) === String(id); })[0];
  return { id: String(id), image: found ? String(found[1]) : '' };
}

/* ---------------------------------------------------------------- เพิ่ม แก้ไข ลบ */

function saveReport_(data) {
  var r = data.report || {};
  var id = String(r.id || '');
  if (!/^R[a-z0-9]{8,24}$/.test(id)) fail_('BAD', 'รหัสรายงานไม่ถูกต้อง');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(r.date || ''))) fail_('BAD', 'กรุณาเลือกวันที่');
  if (!r.rows || !r.rows.length || r.rows.length > 60) fail_('BAD', 'ไม่มีข้อมูลชั้นเรียน');

  var countPreK = r.countPreK !== false;
  var total = { full: 0, present: 0, sick: 0, leave: 0, absent: 0 };
  var rows = r.rows.map(function (x) {
    var c = {
      name: clean_(x.name, 80), level: LEVELS.indexOf(x.level) >= 0 ? x.level : 'ประถม',
      fm: int_(x.fm), ff: int_(x.ff), pm: int_(x.pm), pf: int_(x.pf),
      sick: int_(x.sick), leave: int_(x.leave), absent: int_(x.absent), note: clean_(x.note, 200)
    };
    if (c.pm > c.fm || c.pf > c.ff) fail_('BAD', c.name + ': จำนวนมาเรียนมากกว่านักเรียนเต็ม');
    var away = c.fm + c.ff - c.pm - c.pf;
    if (c.sick + c.leave + c.absent !== away) {
      fail_('BAD', c.name + ': ป่วย + ลา + ขาด ต้องเท่ากับ ' + away + ' คน');
    }
    if (countPreK || c.level !== 'เตรียมอนุบาล') {
      total.full += c.fm + c.ff;
      total.present += c.pm + c.pf;
      total.sick += c.sick;
      total.leave += c.leave;
      total.absent += c.absent;
    }
    return c;
  });

  var sh = sheet_('reports');
  var all = rows_('reports');
  var index = -1, maxNo = 0;
  all.forEach(function (row, i) {
    if (String(row[0]) === id) index = i;
    maxNo = Math.max(maxNo, num_(row[1]));
  });
  if (index < 0 && !data.isNew) fail_('GONE', 'ไม่พบรายงานนี้ อาจถูกลบไปแล้ว');

  var now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  var no = index < 0 ? maxNo + 1 : num_(all[index][1]);
  var created = index < 0 ? now : text_(all[index][14]);
  var pct = total.full ? Math.round(total.present * 10000 / total.full) / 100 : 0;
  var line = [id, no, r.date, safe_(r.school, 150), safe_(r.recorder, 100), safe_(r.director, 100),
    countPreK ? 'yes' : 'no', total.full, total.present, total.sick, total.leave, total.absent,
    pct, safe_(r.note, 500), created, now];

  // ตรวจลายเซ็นให้ผ่านก่อน จึงเริ่มเขียนข้อมูล
  var sign = data.signature;
  if (typeof sign === 'string' && sign) {
    if (!/^data:image\/png;base64,[A-Za-z0-9+\/=]+$/.test(sign) || sign.length > SIGNATURE_LIMIT) {
      fail_('BAD', 'ไฟล์ลายเซ็นใหญ่เกินไปหรือไม่ถูกต้อง กรุณาเซ็นใหม่');
    }
  }

  if (index < 0) append_(sh, [line]);
  else sh.getRange(index + 2, 1, 1, line.length).setValues([line]);

  var dsh = sheet_('details');
  remove_(dsh, id);
  append_(dsh, rows.map(function (c) {
    return [id, no, r.date, safe_(c.name, 80), c.level, c.fm, c.ff, c.pm, c.pf,
      c.sick, c.leave, c.absent, safe_(c.note, 200)];
  }));

  if (typeof sign === 'string') { // ไม่ส่งมา = คงลายเซ็นเดิม, ส่งค่าว่าง = ลบ
    var ssh = sheet_('signs');
    remove_(ssh, id);
    if (sign) append_(ssh, [[id, sign]]);
  }
  return { id: id, no: no, reports: reports_() };
}

// แก้เฉพาะวันที่ของรายงาน (จำนวนนักเรียน ครั้งที่ และลายเซ็น คงเดิม)
function changeDate_(data) {
  var id = String(data.id || '');
  var date = String(data.date || '');
  var p = date.split('-').map(Number);
  var d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || d.toISOString().slice(0, 10) !== date) fail_('BAD', 'กรุณาเลือกวันที่ให้ถูกต้อง');

  var index = -1;
  rows_('reports').forEach(function (row, i) { if (String(row[0]) === id) index = i; });
  if (index < 0) fail_('GONE', 'ไม่พบรายงานนี้ อาจถูกลบไปแล้ว');

  var sh = sheet_('reports');
  sh.getRange(index + 2, 3).setNumberFormat('@').setValue(date);
  sh.getRange(index + 2, 16).setValue(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'));

  var dsh = sheet_('details');
  rows_('details').forEach(function (row, i) {
    if (String(row[0]) === id) dsh.getRange(i + 2, 3).setNumberFormat('@').setValue(date);
  });
  return { reports: reports_() };
}

function deleteReport_(data) {
  var id = String(data.id || '');
  if (!id) fail_('BAD', 'ไม่ระบุรายงาน');
  ['reports', 'details', 'signs'].forEach(function (key) { remove_(sheet_(key), id); });
  return { reports: reports_() };
}

function saveSettings_(data) {
  var s = data.settings || {};
  var url = String(s.webAppUrl || '').trim();
  if (url && !/^https:\/\/script\.google\.com\/[^\s?#]+\/exec$/.test(url)) {
    fail_('BAD', 'ลิงก์เว็บแอปต้องขึ้นต้นด้วย https://script.google.com/ และลงท้ายด้วย /exec');
  }
  writeSettings_({
    schoolName: safe_(s.schoolName, 150),
    teacherName: safe_(s.teacherName, 100),
    directorName: safe_(s.directorName, 100),
    countPreK: s.countPreK === 'no' ? 'no' : 'yes',
    webAppUrl: url
  });
  var base = baseUrl_();
  return { settings: settings_(), shareUrl: base ? directorUrl_(base) : '' };
}

function saveClasses_(data) {
  var list = data.classes || [];
  if (!list.length || list.length > 60) fail_('BAD', 'ต้องมีชั้นเรียน 1-60 ชั้น');
  var seen = {};
  var rows = list.map(function (c) {
    var name = clean_(c.name, 80);
    if (!name) fail_('BAD', 'กรุณาใส่ชื่อชั้นให้ครบ');
    if (seen['#' + name]) fail_('BAD', 'ชื่อชั้นซ้ำ: ' + name);
    seen['#' + name] = true;
    return [safe_(name, 80), LEVELS.indexOf(c.level) >= 0 ? c.level : 'ประถม', int_(c.m), int_(c.f)];
  });
  var sh = sheet_('classes');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
  append_(sh, rows);
  return { classes: classes_() };
}

function resetShareKey_() {
  PropertiesService.getScriptProperties().setProperty('VIEW_KEY', newKey_());
  var base = baseUrl_();
  return { shareUrl: base ? directorUrl_(base) : '' };
}

/* ---------------------------------------------------------------- ติดตั้ง และข้อมูลตั้งต้น */

function setup_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet() || ss_();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  if (!props.getProperty('VIEW_KEY')) props.setProperty('VIEW_KEY', newKey_());

  Object.keys(SHEETS).forEach(function (key) {
    var def = SHEETS[key];
    if (ss.getSheetByName(def.name)) return;
    var sh = ss.insertSheet(def.name);
    def.text.forEach(function (col) { sh.getRange(1, col, sh.getMaxRows(), 1).setNumberFormat('@'); });
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head])
      .setFontWeight('bold').setBackground('#1E1A5C').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  });

  if (sheet_('settings').getLastRow() < 2) {
    writeSettings_({
      schoolName: 'โรงเรียนบรรจบรักษ์',
      teacherName: 'ครูอำนาจ อินทโลหิต',
      directorName: 'นางสาวพรรณณิสรา  เนื่องทวีธนรัฐ',
      countPreK: 'yes',
      webAppUrl: ''
    });
  }
  if (sheet_('classes').getLastRow() < 2) append_(sheet_('classes'), seedClasses_());
  if (!props.getProperty('SEEDED')) {
    if (sheet_('reports').getLastRow() < 2) seedReport_();
    props.setProperty('SEEDED', 'yes');
  }
}

function seedClasses_() {
  return [
    ['เตรียมอนุบาล', 'เตรียมอนุบาล', 5, 3],
    ['อนุบาล 1', 'อนุบาล', 6, 6],
    ['อนุบาล 2', 'อนุบาล', 4, 5],
    ['อนุบาล 3', 'อนุบาล', 9, 7],
    ['ประถมศึกษาปีที่ 1', 'ประถม', 7, 6],
    ['ประถมศึกษาปีที่ 2', 'ประถม', 10, 7],
    ['ประถมศึกษาปีที่ 3', 'ประถม', 7, 9],
    ['ประถมศึกษาปีที่ 4', 'ประถม', 12, 11],
    ['ประถมศึกษาปีที่ 5', 'ประถม', 5, 13],
    ['ประถมศึกษาปีที่ 6', 'ประถม', 11, 5]
  ];
}

// ข้อมูลจริงจากไฟล์ สถิตินักเรียน วันที่ 27 พฤศจิกายน 2569
function seedReport_() {
  // [มาชาย, มาหญิง, ป่วย, ลา, ขาด] เรียงตามชั้นใน seedClasses_()
  var came = [[4, 3, 0, 1, 0], [6, 6, 0, 0, 0], [4, 5, 0, 0, 0], [8, 7, 0, 1, 0], [7, 5, 1, 0, 0],
              [9, 6, 2, 0, 0], [6, 9, 0, 1, 0], [11, 10, 0, 2, 0], [4, 13, 0, 1, 0], [11, 5, 0, 0, 0]];
  var rows = seedClasses_().map(function (c, i) {
    var a = came[i];
    return { name: c[0], level: c[1], fm: c[2], ff: c[3], pm: a[0], pf: a[1], sick: a[2], leave: a[3], absent: a[4], note: '' };
  });
  saveReport_({
    isNew: true,
    report: {
      id: 'Rseed25691127', date: '2026-11-27', school: 'โรงเรียนบรรจบรักษ์',
      recorder: 'นายจตุพล  จตุเทน', director: 'นางสาวพรรณณิสรา  เนื่องทวีธนรัฐ',
      countPreK: true, note: '', rows: rows
    }
  });
}

/* ---------------------------------------------------------------- เครื่องมือช่วย */

function ss_() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
}

function sheet_(key) {
  var sh = ss_().getSheetByName(SHEETS[key].name);
  if (!sh) { setup_(); sh = ss_().getSheetByName(SHEETS[key].name); }
  return sh;
}

function rows_(key) {
  var sh = sheet_(key);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, SHEETS[key].head.length).getValues();
}

function append_(sh, rows) {
  if (!rows.length) return;
  var start = sh.getLastRow() + 1;
  var need = start + rows.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 50);
  sh.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}

function remove_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return;
  if (last >= sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50); // ชีตต้องเหลือแถวว่างอย่างน้อย 1 แถว
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === id) sh.deleteRow(i + 2);
  }
}

function writeSettings_(obj) {
  var sh = sheet_('settings');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  append_(sh, Object.keys(obj).map(function (k) { return [k, obj[k]]; }));
}

function baseUrl_() {
  return settings_().webAppUrl || ScriptApp.getService().getUrl() || '';
}

function directorUrl_(base) {
  return base + '?view=director&key=' + PropertiesService.getScriptProperties().getProperty('VIEW_KEY');
}

function newKey_() { return Utilities.getUuid().replace(/-/g, ''); }

function clean_(v, max) { return String(v === null || v === undefined ? '' : v).trim().slice(0, max); }

// กันข้อความที่ขึ้นต้นด้วย = + - @ ถูกตีความเป็นสูตรในชีต
function safe_(v, max) {
  var s = clean_(v, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function text_(v) { return String(v === null || v === undefined ? '' : v).replace(/^'(?=[=+\-@])/, ''); }

function num_(v) { var n = Number(v); return isFinite(n) ? n : 0; }

function int_(v) { return Math.min(9999, Math.max(0, Math.floor(num_(v)))); }

function dateStr_(v, tz) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return String(v);
}
