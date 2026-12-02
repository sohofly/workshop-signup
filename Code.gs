/**
 * 基本學力檢核資料運用線上小班實作研習 — 報名系統
 * 資料庫：本 Google 試算表（場次、報名、建議、設定 四個工作表）
 * 第一次使用：在 Apps Script 編輯器執行 setup()，再部署為網頁應用程式。
 */

var SHEET = { SESSIONS: '場次', REGS: '報名', SUGGEST: '建議', SETTINGS: '設定', CANCELS: '取消紀錄' };
var TZ = 'Asia/Taipei';

var SESSION_HEADERS = ['場次編號', '日期', '開始時間', '結束時間', '階段', '學校上限', '開放報名', '備註', '已寄通知'];
var REG_HEADERS = ['報名時間', '場次編號', '研習日期', '時段', '階段', '校名', '聯繫人姓名', '電話', 'Email'];
var SUGGEST_HEADERS = ['送出時間', '學校', '姓名', 'Email', '建議內容'];

var DEFAULT_SETTINGS = [
  ['研習名稱', '基本學力檢核資料運用線上小班實作研習'],
  ['Meet連結', 'https://meet.google.com/wra-afdo-xra'],
  ['副知Email', 'sohofly@hlc.edu.tw'],
  ['建議收件Email', 'sohofly@hlc.edu.tw'],
  ['通知寄送時刻(前一日幾點)', 17],
  ['承辦單位', '花崗國中']
];

var INITIAL_SESSIONS = [
  ['S01', '2026-12-12', '08:30', '10:00', '國小'],
  ['S02', '2026-12-12', '10:15', '11:45', '國中'],
  ['S03', '2026-12-19', '08:30', '10:00', '國小'],
  ['S04', '2026-12-19', '10:15', '11:45', '國中'],
  ['S05', '2027-01-09', '08:30', '10:00', '國小'],
  ['S06', '2027-01-09', '10:15', '11:45', '國中'],
  ['S07', '2027-01-23', '08:30', '10:00', '國小'],
  ['S08', '2027-01-23', '10:15', '11:45', '國中']
];

/* ---------------- 安裝 ---------------- */

function setup() {
  var ss = SpreadsheetApp.getActive();
  var s = getOrCreate_(ss, SHEET.SESSIONS, SESSION_HEADERS);
  if (s.getLastRow() < 2) {
    var rows = INITIAL_SESSIONS.map(function (r) { return [r[0], r[1], r[2], r[3], r[4], 3, '是', '', '']; });
    s.getRange(2, 1, rows.length, SESSION_HEADERS.length).setValues(rows);
  }
  s.getRange('B:D').setNumberFormat('@'); // 日期、時間以文字保存，避免被自動轉格式
  getOrCreate_(ss, SHEET.REGS, REG_HEADERS);
  getOrCreate_(ss, SHEET.SUGGEST, SUGGEST_HEADERS);
  var st = getOrCreate_(ss, SHEET.SETTINGS, ['項目', '內容']);
  if (st.getLastRow() < 2) st.getRange(2, 1, DEFAULT_SETTINGS.length, 2).setValues(DEFAULT_SETTINGS);
  var def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  installTrigger_();
  SpreadsheetApp.getUi && safeAlert_('安裝完成：已建立工作表，並設定每小時檢查是否需寄出「明日研習上線通知」。');
}

function installTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendReminders').timeBased().everyHours(1).create();
}

function getOrCreate_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
  }
  return sh;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('研習報名')
    .addItem('初始化／修復（第一次使用請按）', 'setup')
    .addItem('立即檢查並寄出明日通知', 'sendReminders')
    .addItem('寄一封測試通知給自己', 'sendTestReminder')
    .addToUi();
}

function safeAlert_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

/* ---------------- 讀取資料 ---------------- */

function settings_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  var map = {};
  DEFAULT_SETTINGS.forEach(function (r) { map[r[0]] = r[1]; });
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (String(r[0]).trim() && String(r[1]).trim() !== '') map[String(r[0]).trim()] = r[1];
    });
  }
  return map;
}

function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  var s = String(v).trim().replace(/\//g, '-');
  var m = s.match(/^(\d{2,4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) return s;
  var y = Number(m[1]); if (y < 1000) y += 1911; // 支援民國年，例如 115-12-12
  return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

function fmtTime_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'HH:mm');
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : s;
}

function readSessions_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SESSIONS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, SESSION_HEADERS.length).getValues()
    .map(function (r, i) {
      return {
        row: i + 2,
        id: String(r[0]).trim(),
        date: fmtDate_(r[1]),
        start: fmtTime_(r[2]),
        end: fmtTime_(r[3]),
        level: String(r[4]).trim(),
        cap: Number(r[5]) || 3,
        open: !/^(否|n|no|false|關閉)$/i.test(String(r[6]).trim()),
        note: String(r[7] || '').trim(),
        notified: String(r[8] || '').trim()
      };
    })
    .filter(function (s) { return s.id && /^\d{4}-\d{2}-\d{2}$/.test(s.date); });
}

function readRegs_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET.REGS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, REG_HEADERS.length).getValues().map(function (r) {
    return { sid: String(r[1]).trim(), school: String(r[5]).trim(), name: String(r[6]).trim(), phone: String(r[7]).trim(), email: String(r[8]).trim() };
  });
}

function normSchool_(s) {
  return String(s).replace(/\s+/g, '').replace(/^花蓮縣(立)?/, '').replace(/臺/g, '台');
}

function sessionStart_(s) {
  var p = s.date.split('-').map(Number), t = s.start.split(':').map(Number);
  // 以台灣時間 (UTC+8) 計算
  return new Date(Date.UTC(p[0], p[1] - 1, p[2], t[0] - 8, t[1]));
}

/* ---------------- 網頁 ---------------- */

function doGet() {
  var t = HtmlService.createTemplateFromFile('Index');
  t.title = settings_()['研習名稱'];
  return t.evaluate()
    .setTitle(t.title + '報名')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 給網頁呼叫：取得場次與名額狀況（不回傳個資，只回傳校名） */
function getSessions() {
  var now = new Date();
  var regs = readRegs_();
  var cfg = settings_();
  return {
    title: cfg['研習名稱'],
    organizer: cfg['承辦單位'],
    sessions: readSessions_().map(function (s) {
      var schools = [];
      regs.forEach(function (r) {
        if (r.sid === s.id && schools.indexOf(r.school) < 0) schools.push(r.school);
      });
      var past = sessionStart_(s) <= now;
      return {
        id: s.id, date: s.date, start: s.start, end: s.end, level: s.level, note: s.note,
        cap: s.cap, count: schools.length, schools: schools,
        status: past ? 'past' : (!s.open ? 'closed' : (schools.length >= s.cap ? 'full' : 'open'))
      };
    }).sort(function (a, b) { return (a.date + a.start).localeCompare(b.date + b.start); })
  };
}

function clean_(v, max) { return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max || 100); }
function noFormula_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function validEmail_(e) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e); }

/** 給網頁呼叫：報名 */
function register(form) {
  var sid = clean_(form.sessionId, 20);
  var school = clean_(form.school, 60);
  var name = clean_(form.name, 40);
  var phone = clean_(form.phone, 30);
  var email = clean_(form.email, 100);
  if (!sid || !school || !name || !phone || !email) throw new Error('請完整填寫所有欄位。');
  if (!validEmail_(email)) throw new Error('Email 格式不正確。');
  if (!/^[0-9#\-()+ 轉ext.]{6,30}$/i.test(phone)) throw new Error('電話格式不正確。');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000); // 避免同時報名造成超額
  try {
    var s = readSessions_().filter(function (x) { return x.id === sid; })[0];
    if (!s) throw new Error('找不到此場次，請重新整理頁面。');
    if (sessionStart_(s) <= new Date()) throw new Error('此場次已開始或結束，無法報名。');
    if (!s.open) throw new Error('此場次目前未開放報名。');
    var regs = readRegs_().filter(function (r) { return r.sid === sid; });
    var key = normSchool_(school);
    if (regs.some(function (r) { return normSchool_(r.school) === key; })) {
      throw new Error('「' + school + '」已報名此場次，無須重複報名。如需更換聯繫人請洽承辦單位。');
    }
    var schools = {};
    regs.forEach(function (r) { schools[normSchool_(r.school)] = 1; });
    if (Object.keys(schools).length >= s.cap) throw new Error('很抱歉，此場次已額滿（' + s.cap + ' 所學校）。歡迎使用下方「建議增加場次」。');

    SpreadsheetApp.getActive().getSheetByName(SHEET.REGS).appendRow([
      Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), sid, s.date, s.start + '-' + s.end, s.level,
      noFormula_(school), noFormula_(name), "'" + phone, noFormula_(email)
    ]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  try {
    sendConfirmation_(s, school, name, email);
    // 若上線通知已寄出（研習前一日之後才報名），立即補寄通知給此人
    if (s.notified.indexOf(s.date) >= 0) sendReminderMail_(s, [{ school: school, name: name, email: email }], settings_());
  } catch (e) { Logger.log('寄信失敗：' + e); }
  return { ok: true, message: '報名成功！' + school + ' 已報名 ' + describe_(s) + '。確認信已寄至 ' + email + '，研習前一日會再寄上線通知。' };
}

/** 給網頁呼叫：取消報名（需輸入與報名時相同的 Email 與電話） */
function cancel(form) {
  var sid = clean_(form.sessionId, 20);
  var school = clean_(form.school, 60);
  var email = clean_(form.email, 100).toLowerCase();
  var phone = clean_(form.phone, 30).replace(/\D/g, '');
  if (!sid || !school || !email || !phone) throw new Error('請輸入報名時填寫的 Email 與電話。');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var s, removed;
  try {
    s = readSessions_().filter(function (x) { return x.id === sid; })[0];
    if (!s) throw new Error('找不到此場次，請重新整理頁面。');
    if (sessionStart_(s) <= new Date()) throw new Error('此場次已開始或結束，無法取消。');
    var sh = SpreadsheetApp.getActive().getSheetByName(SHEET.REGS);
    var last = sh.getLastRow();
    if (last < 2) throw new Error('查無報名資料。');
    var rows = sh.getRange(2, 1, last - 1, REG_HEADERS.length).getValues();
    var key = normSchool_(school), idx = -1;
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (String(r[1]).trim() === sid && normSchool_(r[5]) === key &&
          String(r[8]).trim().toLowerCase() === email &&
          String(r[7]).replace(/\D/g, '') === phone) { idx = i; break; }
    }
    if (idx < 0) throw new Error('Email 或電話與報名資料不符，無法取消。如有問題請洽承辦單位。');
    removed = rows[idx];
    var log = getOrCreate_(SpreadsheetApp.getActive(), SHEET.CANCELS, ['取消時間'].concat(REG_HEADERS));
    log.appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')].concat(removed.map(function (v, j) {
      return j === 7 ? "'" + v : (v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : v);
    })));
    sh.deleteRow(idx + 2);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  try {
    var cfg = settings_();
    MailApp.sendEmail({
      to: String(removed[8]).trim(),
      subject: '已取消報名｜' + cfg['研習名稱'] + '｜' + describe_(s),
      body: String(removed[6]) + ' 老師您好：\n\n' + String(removed[5]) + ' 已取消報名：\n' + cfg['研習名稱'] + '\n' + describe_(s) +
        '\n\n如需再報名，請回到報名網站重新填寫。\n\n' + cfg['承辦單位'] + ' 敬上\n（本信為系統自動寄出）'
    });
  } catch (e) { Logger.log('取消信寄送失敗：' + e); }
  return { ok: true, message: String(removed[5]) + ' 已取消 ' + describe_(s) + ' 的報名，名額已釋出。' };
}

/** 給網頁呼叫：建議增加場次 */
function suggest(form) {
  var school = clean_(form.school, 60), name = clean_(form.name, 40), email = clean_(form.email, 100);
  var content = String(form.content == null ? '' : form.content).trim().slice(0, 1000);
  if (!school || !name || !email) throw new Error('請填寫學校、姓名與 Email。');
  if (!validEmail_(email)) throw new Error('Email 格式不正確。');

  var cache = CacheService.getScriptCache();
  var k = 'sg_' + email.toLowerCase();
  if (cache.get(k)) throw new Error('已收到您的建議，請稍候幾分鐘再送出。');
  cache.put(k, '1', 300);

  SpreadsheetApp.getActive().getSheetByName(SHEET.SUGGEST).appendRow([
    Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'), noFormula_(school), noFormula_(name), noFormula_(email), noFormula_(content)
  ]);

  var cfg = settings_();
  MailApp.sendEmail({
    to: cfg['建議收件Email'],
    replyTo: email,
    subject: '【建議增加場次】' + school + ' ' + name,
    body: '有人建議增加「' + cfg['研習名稱'] + '」場次：\n\n學校：' + school + '\n姓名：' + name + '\nEmail：' + email +
      '\n建議內容：' + (content || '（未填）') + '\n\n（直接回覆此信即可回覆建議者）'
  });
  MailApp.sendEmail({
    to: email,
    subject: '已收到您的場次建議｜' + cfg['研習名稱'],
    body: name + ' 老師您好：\n\n已收到您（' + school + '）對「' + cfg['研習名稱'] + '」增加場次的建議，' +
      '承辦單位將評估後再行公告，謝謝您的回饋。\n\n' + cfg['承辦單位'] + ' 敬上\n（本信為系統自動寄出）'
  });
  return { ok: true, message: '已送出建議，確認信已寄至 ' + email + '，謝謝！' };
}

/* ---------------- 寄信 ---------------- */

var WEEK = ['日', '一', '二', '三', '四', '五', '六'];
function describe_(s) {
  var p = s.date.split('-').map(Number);
  var w = WEEK[new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay()];
  return (p[0] - 1911) + '年' + p[1] + '月' + p[2] + '日(' + w + ') ' + s.start + '-' + s.end + ' ' + s.level + '場';
}

function sendConfirmation_(s, school, name, email) {
  var cfg = settings_();
  MailApp.sendEmail({
    to: email,
    subject: '報名成功｜' + cfg['研習名稱'] + '｜' + describe_(s),
    body: name + ' 老師您好：\n\n' + school + ' 已完成報名：\n' + cfg['研習名稱'] + '\n' + describe_(s) + '（線上）\n\n' +
      '研習前一日將寄送上線通知與 Google Meet 連結。\n請事先準備本校 114 學年度基本學力檢核相關報表（試題通過率、學生答題分析等），資料請以去識別化方式呈現。\n\n' +
      cfg['承辦單位'] + ' 敬上\n（本信為系統自動寄出）'
  });
}

/** 每小時由觸發器執行：若明天有研習且已到設定時刻，寄出上線通知（每場只寄一次） */
function sendReminders() {
  var cfg = settings_();
  var hour = Number(cfg['通知寄送時刻(前一日幾點)']);
  if (isNaN(hour)) hour = 17;
  var now = new Date();
  var tomorrow = Utilities.formatDate(new Date(now.getTime() + 24 * 3600 * 1000), TZ, 'yyyy-MM-dd');
  var nowHour = Number(Utilities.formatDate(now, TZ, 'H'));
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SESSIONS);
  var regs = readRegs_();
  readSessions_().forEach(function (s) {
    if (s.notified.indexOf(s.date) >= 0) return; // 已寄過（若之後改了日期，會依新日期重新寄）
    var due = (s.date === tomorrow && nowHour >= hour) ||
              // 若錯過前一天（例如臨時新增場次），開始前 24 小時內補寄
              (sessionStart_(s) > now && sessionStart_(s) - now < 24 * 3600 * 1000 && s.date !== tomorrow);
    if (!due) return;
    var list = regs.filter(function (r) { return r.sid === s.id && validEmail_(r.email); });
    if (list.length) sendReminderMail_(s, list, cfg);
    sh.getRange(s.row, 9).setValue(s.date + ' 場次通知於 ' + Utilities.formatDate(now, TZ, 'MM-dd HH:mm') + (list.length ? ' 寄出 ' + list.length + ' 人' : ' 無人報名'));
  });
}

function sendReminderMail_(s, list, cfg) {
  var schools = list.map(function (r) { return r.school + ' ' + r.name; }).join('、');
  var body = '各位老師好：\n\n提醒您明天參加「' + cfg['研習名稱'] + '」：\n' +
    '時間：' + describe_(s) + '\n' +
    'Google Meet 連結：' + cfg['Meet連結'] + '\n\n' +
    '請於開始前 10 分鐘上線報到，並備妥本校基本學力檢核報表（請去識別化）。\n' +
    '本場參加學校：' + schools + '\n\n' + cfg['承辦單位'] + ' 敬上';
  var html = body.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/\n/g, '<br>')
    .replace(cfg['Meet連結'], '<a href="' + cfg['Meet連結'] + '">' + cfg['Meet連結'] + '</a>');
  MailApp.sendEmail({
    to: list.map(function (r) { return r.email.toLowerCase(); }).filter(function (e, i, a) { return a.indexOf(e) === i; }).join(','),
    cc: cfg['副知Email'],
    subject: '【明日研習上線通知】' + cfg['研習名稱'] + '｜' + describe_(s),
    body: body,
    htmlBody: html
  });
}

/** 選單用：寄一封範例通知給自己，確認格式 */
function sendTestReminder() {
  var cfg = settings_();
  var s = readSessions_()[0];
  if (!s) return safeAlert_('場次工作表沒有資料。');
  MailApp.sendEmail({
    to: Session.getActiveUser().getEmail() || cfg['副知Email'],
    subject: '（測試）【明日研習上線通知】' + describe_(s),
    body: '這是測試信。正式通知會寄給該場報名者並副知 ' + cfg['副知Email'] + '。\nMeet：' + cfg['Meet連結']
  });
  safeAlert_('已寄出測試信。');
}
