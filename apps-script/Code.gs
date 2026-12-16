/**
 * בסבבא – צד השרת (Google Apps Script)
 * ההרשמות נשמרות בגיליון "הרשמות" בתוך הגיליון הזה.
 * תזכורות: מייל אוטומטי כל בוקר (8:00) למי שנרשם עם אימייל, ומייל סיכום למארגן.
 * בפעם הראשונה: להריץ מהעורך את הפונקציה setup ולאשר הרשאות.
 */
// סיסמת מנהל: לא כותבים אותה בקוד (הקוד ציבורי בגיטהאב).
// שומרים אותה בעורך Apps Script: Project Settings > Script Properties, מאפיין בשם ADMIN_CODE.
// בלי המאפיין, מסך הניהול סגור.
const ADMIN_CODE = PropertiesService.getScriptProperties().getProperty('ADMIN_CODE') || '';
// מאיזה יום אפשר להירשם (שנה-חודש-יום). ערבים לפני היום הזה מוצגים כלא פתוחים.
const START_DATE = '2026-12-20';
const SHEET_NAME = 'הרשמות';
const TZ = 'Asia/Jerusalem';
const HEAD = ['תאריך', 'תאריך עברי', 'שם', 'טלפון', 'אימייל', 'הערה', 'וואטסאפ', 'נרשם ב', 'קוד', 'תזכורות'];
const C = { date: 0, heb: 1, name: 2, phone: 3, email: 4, note: 5, wa: 6, created: 7, token: 8, sent: 9 };
const PLAN = 'מיד אחרי תפילת ערבית ועד תפילת שחרית: ארוחת ערב, לימוד או שיחה, ולינה (להביא מצעים). אפשר להצטרף גם למנחה וערבית ולשחרית, לא חובה.';

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.ics) return ics_(p.ics, p.n);
  if (p.action) return json_(api_(p.action, p.arg ? JSON.parse(p.arg) : null));
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('בסבבא')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ממשק לדף האפליקציה שמתארח מחוץ ל-Google: מקבל {action, arg} ומחזיר JSON */
function doPost(e) {
  let q = {};
  try { q = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { q = {}; }
  return json_(api_(q.action, q.arg));
}

function api_(action, arg) {
  const fns = {
    list: getBookings, book: book, cancel: cancel, startDate: startDate,
    adminCheck: adminCheck, adminList: adminList, adminSet: adminSet, adminCancel: adminCancel
  };
  const fn = fns[action];
  if (!fn) return { ok: false, err: 'unknown' };
  try { return { ok: true, data: fn(arg) }; } catch (err) { return { ok: false, err: String(err && err.message || err) }; }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function appUrl() {
  return ScriptApp.getService().getUrl();
}

function startDate() {
  return START_DATE;
}

/** להריץ פעם אחת מהעורך: יוצר את הגיליון ואת התזכורת היומית, ומבקש הרשאות. */
function setup() {
  sheet_();
  ensureTrigger_();
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET_NAME);
  if (s && s.getLastColumn() > 0 && s.getRange(1, 2).getValue() !== HEAD[1]) {
    migrate_(ss, s);
    s = ss.getSheetByName(SHEET_NAME);
  }
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
    s.getRange('A:B').setNumberFormat('@');
    s.appendRow(HEAD);
    s.getRange(1, 1, 1, HEAD.length).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setRightToLeft(true);
    s.hideColumns(C.token + 1, 2);
  }
  return s;
}

// גרסה ראשונה של הגיליון: תאריך, שם, טלפון, הערה, נרשם ב, קוד
function migrate_(ss, old) {
  old.setName(SHEET_NAME + ' (ישן ' + Utilities.formatDate(new Date(), TZ, 'HHmmss') + ')');
  const n = old.getLastRow();
  const data = n > 1 ? old.getRange(2, 1, n - 1, 6).getValues() : [];
  const s = sheet_();
  data.forEach(r => {
    const date = dateKey_(r[0]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !r[1]) return;
    s.appendRow(row_({ date: date, heb: '', name: String(r[1]), phone: String(r[2]), email: '', note: String(r[3]), token: String(r[5]) }, r[4] || new Date()));
  });
}

function dateKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v).replace(/^'/, '').trim();
}

function rows_() {
  const s = sheet_();
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, HEAD.length).getValues()
    .map((r, i) => ({
      row: i + 2, date: dateKey_(r[C.date]), heb: String(r[C.heb]), name: String(r[C.name]),
      phone: String(r[C.phone]), email: String(r[C.email]), note: String(r[C.note]),
      token: String(r[C.token]), sent: String(r[C.sent])
    }))
    .filter(r => r.date && r.name);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

// מונע מהגיליון לפרש טקסט כנוסחה
function safe_(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function waNum_(p) {
  let x = String(p || '').replace(/[^\d+]/g, '');
  if (x.charAt(0) === '+') x = x.slice(1);
  else if (x.charAt(0) === '0') x = '972' + x.slice(1);
  return /^\d{9,15}$/.test(x) ? x : '';
}

function longDate_(date) {
  const p = date.split('-').map(Number);
  const d = new Date(p[0], p[1] - 1, p[2]);
  const days = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת'];
  const months = ['ינואר', 'פברואר', 'מרץ', 'אפריל', 'מאי', 'יוני', 'יולי', 'אוגוסט', 'ספטמבר', 'אוקטובר', 'נובמבר', 'דצמבר'];
  return 'יום ' + days[d.getDay()] + ', ' + p[2] + ' ב' + months[p[1] - 1];
}

function waLink_(r, forHost) {
  const num = waNum_(r.phone);
  if (!num) return '';
  const when = longDate_(r.date) + (r.heb ? ' (' + r.heb + ')' : '');
  const text = forHost
    ? 'היי ' + r.name + ', תזכורת מבסבבא: ' + when + ' את/ה אצל סבא. ' + PLAN + ' תודה!'
    : 'תזכורת: ' + when + ' אני אצל סבא. ' + PLAN;
  return 'https://wa.me/' + num + '?text=' + encodeURIComponent(text);
}

function row_(b, created) {
  const url = waLink_(b, true);
  const wa = url ? '=HYPERLINK("' + url.replace(/"/g, '%22') + '","שליחה")' : '';
  const r = [];
  r[C.date] = "'" + b.date; r[C.heb] = safe_(b.heb); r[C.name] = safe_(b.name); r[C.phone] = safe_(b.phone);
  r[C.email] = safe_(b.email); r[C.note] = safe_(b.note); r[C.wa] = wa; r[C.created] = created;
  r[C.token] = b.token; r[C.sent] = '';
  return r;
}

function getBookings() {
  // האימייל לא נשלח לדפדפן, רק שם, טלפון והערה
  return rows_().map(r => r.token === 'BLOCK'
    ? { date: r.date, name: r.name, blocked: true }
    : { date: r.date, name: r.name, phone: r.phone, note: r.note });
}

function book(b) {
  b = b || {};
  const x = {
    date: clean_(b.date, 10), heb: clean_(b.heb, 40), name: clean_(b.name, 40), phone: clean_(b.phone, 20),
    email: clean_(b.email, 80), note: clean_(b.note, 200), token: clean_(b.token, 40)
  };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(x.date) || !x.name) return { ok: false, msg: 'חסרים פרטים' };
  if (x.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(x.email)) x.email = '';
  const p = x.date.split('-').map(Number);
  if (new Date(p[0], p[1] - 1, p[2]).getDay() === 5) return { ok: false, msg: 'ליל שבת לא פתוח להרשמה' };
  if (x.date < Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')) return { ok: false, msg: 'התאריך הזה כבר עבר' };
  if (x.date < START_DATE) return { ok: false, msg: 'ההרשמה נפתחת ב' + longDate_(START_DATE) };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const taken = rows_().find(r => r.date === x.date);
    if (taken) return { ok: false, taken: true, msg: taken.token === 'BLOCK' ? 'הערב הזה סגור להרשמה' : taken.name + ' כבר נרשם/ה לערב הזה. בחרו ערב אחר.' };
    sheet_().appendRow(row_(x, new Date()));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  try { ensureTrigger_(); } catch (err) { /* setup עדיין לא הורץ */ }
  return { ok: true };
}

function cancel(c) {
  c = c || {};
  const date = clean_(c.date, 10), token = clean_(c.token, 40), name = clean_(c.name, 40);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const r = rows_().find(x => x.date === date);
    if (!r) return { ok: true };
    const byToken = token && r.token === token;
    const byName = name && r.name.trim() === name;
    if (!byToken && !byName) return { ok: false, msg: 'השם לא תואם להרשמה. כתבו אותו בדיוק כפי שנרשם.' };
    sheet_().deleteRow(r.row);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- תזכורות ---------- */

function ensureTrigger_() {
  const has = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'dailyReminders');
  if (!has) ScriptApp.newTrigger('dailyReminders').timeBased().everyDays(1).atHour(8).inTimezone(TZ).create();
}

function plus_(days) {
  const d = new Date();
  d.setDate(d.getDate() + days);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

function esc_(s) {
  return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

function mail_(to, subject, lines) {
  const html = '<div dir="rtl" style="font-family:Arial,sans-serif;font-size:16px;line-height:1.6;color:#2a1d17">' +
    lines.join('<br>') + '<br><br><a href="' + esc_(appUrl()) + '" style="color:#6b1f26;font-weight:bold">ללוח בסבבא</a></div>';
  MailApp.sendEmail({ to: to, subject: subject, htmlBody: html, name: 'בסבבא' });
}

/** רץ כל בוקר: תזכורת למי שנרשם להערב או למחר, וסיכום למארגן. */
function dailyReminders() {
  const today = plus_(0), tomorrow = plus_(1);
  const all = rows_();
  const s = sheet_();
  all.forEach(r => {
    if (!r.email || r.token === 'BLOCK') return;
    const tag = r.date === today ? 'D0' : r.date === tomorrow ? 'D1' : '';
    if (!tag || r.sent.indexOf(tag) >= 0) return;
    const when = longDate_(r.date) + (r.heb ? ' · ' + r.heb : '');
    const first = r.name.trim().split(/\s+/)[0];
    try {
      mail_(r.email, tag === 'D0' ? 'הערב את/ה אצל סבא' : 'מחר בערב את/ה אצל סבא',
        ['שלום ' + esc_(first) + ',', (tag === 'D0' ? 'הערב' : 'מחר בערב') + ' את/ה אצל סבא: <b>' + esc_(when) + '</b>.', esc_(PLAN), 'תודה שבאת!']);
      s.getRange(r.row, C.sent + 1).setValue((r.sent ? r.sent + ',' : '') + tag);
    } catch (err) { /* מכסת מיילים או כתובת שגויה */ }
  });

  // סיכום יומי למארגן, עם קישור וואטסאפ בלחיצה אחת
  const owner = Session.getEffectiveUser().getEmail();
  if (!owner) return;
  const lines = [];
  [[today, 'הערב'], [tomorrow, 'מחר בערב']].forEach(([d, label]) => {
    const r = all.find(x => x.date === d);
    const p = d.split('-').map(Number);
    if (new Date(p[0], p[1] - 1, p[2]).getDay() === 5) { lines.push(label + ': ליל שבת'); return; }
    if (!r) { lines.push(label + ': <b>עוד אין מי שנרשם</b>'); return; }
    if (r.token === 'BLOCK') { lines.push(label + ': סגור (' + esc_(r.name) + ')'); return; }
    const wa = waLink_(r, true);
    lines.push(label + ': <b>' + esc_(r.name) + '</b>' + (wa ? ' · <a href="' + esc_(wa) + '">שליחת תזכורת בוואטסאפ</a>' : ''));
  });
  const free = [];
  for (let i = 2; i <= 7; i++) {
    const d = plus_(i), p = d.split('-').map(Number);
    if (new Date(p[0], p[1] - 1, p[2]).getDay() === 5 || d < START_DATE) continue;
    if (!all.some(x => x.date === d)) free.push(longDate_(d));
  }
  if (free.length) lines.push('', 'ערבים פנויים השבוע: ' + esc_(free.join(' · ')));
  mail_(owner, 'בסבבא: מי אצל סבא הערב ומחר', lines);
}

/* ---------- קובץ יומן עם התראות ---------- */

function ics_(date, name) {
  date = clean_(date, 10);
  name = clean_(name, 40);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return ContentService.createTextOutput('');
  const p = date.split('-').map(Number);
  const next = new Date(p[0], p[1] - 1, p[2] + 1);
  const ymd = date.replace(/-/g, ''), ymd2 = Utilities.formatDate(next, TZ, 'yyyyMMdd');
  const r = rows_().find(x => x.date === date);
  const tx = s => String(s).replace(/[\\;,]/g, m => '\\' + m).replace(/[\r\n]+/g, ' ');
  const text = [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//basababa//he', 'BEGIN:VEVENT',
    'UID:' + ymd + '-' + Utilities.getUuid() + '@basababa',
    'DTSTAMP:' + Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'"),
    'DTSTART:' + ymd + 'T180000', 'DTEND:' + ymd2 + 'T063000',
    'SUMMARY:' + tx('ערב ולילה אצל סבא'),
    'DESCRIPTION:' + tx((r && r.heb ? r.heb + '. ' : '') + PLAN + (name ? ' נרשם/ה: ' + name : '')),
    'BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:' + tx('מחר בערב אצל סבא'), 'TRIGGER:-P1D', 'END:VALARM',
    'BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:' + tx('הערב אצל סבא'), 'TRIGGER:-PT3H', 'END:VALARM',
    'END:VEVENT', 'END:VCALENDAR'
  ].join('\r\n');
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.ICAL).downloadAsFile('basababa.ics');
}

/* ---------- ממשק מנהל ---------- */

function isAdmin_(code) {
  return !!ADMIN_CODE && String(code || '') === ADMIN_CODE;
}

function adminCheck(code) {
  if (!ADMIN_CODE) return { ok: false, msg: 'עדיין לא נקבעה סיסמת מנהל. כתבו אותה בראש הקובץ Code.gs.' };
  return isAdmin_(code) ? { ok: true } : { ok: false, msg: 'הסיסמה לא נכונה' };
}

function adminList(code) {
  if (!isAdmin_(code)) return { ok: false, msg: 'הסיסמה לא נכונה' };
  return {
    ok: true, rows: rows_().map(r => ({
      date: r.date, heb: r.heb, name: r.name, phone: r.phone, email: r.email, note: r.note, blocked: r.token === 'BLOCK'
    }))
  };
}

/** יצירה או עריכה של הרשמה בערב מסוים, או סגירת הערב (block: true). */
function adminSet(o) {
  o = o || {};
  if (!isAdmin_(o.code)) return { ok: false, msg: 'הסיסמה לא נכונה' };
  const date = clean_(o.date, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, msg: 'תאריך לא תקין' };
  const x = o.block
    ? { date: date, heb: clean_(o.heb, 40), name: clean_(o.name, 40) || 'סגור', phone: '', email: '', note: '', token: 'BLOCK' }
    : { date: date, heb: clean_(o.heb, 40), name: clean_(o.name, 40), phone: clean_(o.phone, 20), email: clean_(o.email, 80), note: clean_(o.note, 200), token: '' };
  if (!x.name) return { ok: false, msg: 'כתבו שם' };
  if (x.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(x.email)) x.email = '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const old = rows_().find(r => r.date === date);
    if (old && !o.block && old.token !== 'BLOCK') x.token = old.token;
    if (!x.token) x.token = Utilities.getUuid();
    const s = sheet_();
    if (old) s.getRange(old.row, 1, 1, HEAD.length).setValues([row_(x, new Date())]);
    else s.appendRow(row_(x, new Date()));
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function adminCancel(o) {
  o = o || {};
  if (!isAdmin_(o.code)) return { ok: false, msg: 'הסיסמה לא נכונה' };
  const date = clean_(o.date, 10);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const r = rows_().find(x => x.date === date);
    if (r) sheet_().deleteRow(r.row);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}
