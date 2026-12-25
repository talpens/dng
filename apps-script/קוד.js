/**
 * סטודיו DNG – מערכת שיעורים והשלמות
 * Google Apps Script (מוצמד לגיליון Google).
 */

const TZ = 'Asia/Jerusalem';
/* ברירת המחדל. בפועל הימים, השעות והמקומות נשמרים בגיליון Settings (SLOTS) ונערכים במסך "ניהול ← הגדרות". */
const DEF_SLOTS = [
  { id: 'sun-am', dow: 0, from: '10:00', to: '13:00' },
  { id: 'sun-pm', dow: 0, from: '19:00', to: '22:00' },
  { id: 'tue-pm', dow: 2, from: '19:00', to: '22:00' },
  { id: 'wed-am', dow: 3, from: '10:00', to: '13:00' },
  { id: 'wed-pm', dow: 3, from: '19:00', to: '22:00' },
];
const DAYS_HE = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת'];
let SLOTS = [], ALL_SLOTS = [], RULES = { am: '19:00', pm: '10:00' }; // נטענים מ-Settings בתוך load_ (useSettings_)
const SHEETS = {
  Students:  ['token', 'name', 'phone', 'slot', 'status', 'since', 'bonus', 'requestedAt', 'note'],
  Invites:   ['token', 'label', 'createdAt', 'slot'],
  Absences:  ['token', 'lessonKey', 'createdAt'],
  Makeups:   ['token', 'lessonKey', 'status', 'createdAt', 'decidedAt'],
  Cancelled: ['lessonKey', 'createdAt'],
  Workshops: ['id', 'title', 'date', 'from', 'to', 'seats', 'price', 'desc', 'approve', 'status', 'createdAt', 'who'],
  WsSignups: ['wsId', 'sid', 'token', 'name', 'phone', 'status', 'createdAt', 'payUrl', 'payDesc', 'paid', 'company', 'taxId', 'email'],
  Inventory: ['id', 'name', 'qty', 'min', 'unit', 'cat', 'note', 'updatedAt', 'alerted'],
  Recipes:   ['id', 'name', 'parts', 'note', 'createdAt', 'lastMade', 'lastKg'],
  Teachers:  ['id', 'name', 'phone', 'slots', 'createdAt'],
  Subs:      ['lessonKey', 'teacherId', 'createdAt'],
  GroupLinks: ['month', 'slot', 'lessons', 'price', 'linkId', 'url', 'desc', 'createdAt'],
  Payments:  ['id', 'month', 'token', 'name', 'phone', 'slot', 'lessons', 'amount', 'status', 'url', 'docId', 'createdAt', 'paidAt'],
  Trash:     ['id', 'at', 'label', 'items'],
  Settings:  ['key', 'value'],
};

/* ===================== spreadsheet (bound or standalone) ===================== */
let SS_ = null;
function ss_() {
  if (SS_) return SS_;
  return SS_ = openSs_();
}
function openSs_() {
  let s = null;
  try { s = SpreadsheetApp.getActive(); } catch (e) {}
  if (s) return s;
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  s = SpreadsheetApp.create('שיעורים – סטודיו DNG');
  props.setProperty('SHEET_ID', s.getId());
  return s;
}

/* ===================== setup & menu ===================== */
function setup() {
  const ss = ss_();
  Object.keys(SHEETS).forEach(name => {
    let s = ss.getSheetByName(name), isNew = !s;
    if (!s) s = ss.insertSheet(name);
    const h = SHEETS[name];
    s.getRange(1, 1, s.getMaxRows(), h.length).setNumberFormat('@');
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setTabColor(name === 'Settings' ? '#e8742b' : '#161616');
    if (isNew && name === 'Teachers') seedTeachers_();
  });
  const st = settings_();
  if (!st.ADMIN_KEY) setSetting_('ADMIN_KEY', randomToken_(24));
  if (!st.SEATS) setSetting_('SEATS', '8');
  if (!st.APP_URL) setSetting_('APP_URL', 'https://talpens.github.io/dng/site/');
  if (!st.NOTIFY_EMAIL) setSetting_('NOTIFY_EMAIL', Session.getEffectiveUser().getEmail());
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('גיליון1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  bumpCache_();
  const key = settings_().ADMIN_KEY;
  console.log('הגיליון: ' + ss.getUrl());
  const url = ScriptApp.getService().getUrl();
  console.log(url ? 'קישור ניהול: ' + url + '?admin=' + key : 'אחרי Deploy להריץ את adminLink כדי לקבל את קישור הניהול');
  return 'ok';
}
/** להריץ מהעורך אחרי Deploy – מדפיס את קישור הניהול ביומן (Execution log). */
function adminLink() {
  const url = ScriptApp.getService().getUrl();
  console.log(url ? 'קישור ניהול: ' + url + '?admin=' + settings_().ADMIN_KEY : 'עוד לא פורסם (Deploy ← New deployment ← Web app)');
}
function onOpen() {
  try { SpreadsheetApp.getUi().createMenu('סטודיו DNG')
    .addItem('הגדרה ראשונית', 'setupUi')
    .addItem('הצג קישור ניהול', 'showAdminLink')
    .addItem('רענון נתונים באפליקציה (אחרי עריכה ידנית)', 'clearCache')
    .addToUi(); } catch (e) {}
}
/** כשהסקריפט מוצמד לגיליון: עריכה ידנית מרעננת את המטמון מיד. */
function onEdit() { bumpCache_(); }
function setupUi() {
  setup();
  SpreadsheetApp.getUi().alert('ההגדרה הושלמה. עכשיו צריך לפרסם: Deploy ← New deployment ← Web app. אחר כך: סטודיו DNG ← הצג קישור ניהול.');
}
function showAdminLink() {
  const url = ScriptApp.getService().getUrl();
  const ui = SpreadsheetApp.getUi();
  if (!url) { ui.alert('עוד לא פורסם. Deploy ← New deployment ← Web app.'); return; }
  ui.alert('קישור הניהול שלך (לא לשתף!):\n\n' + url + '?admin=' + settings_().ADMIN_KEY);
}

/* ===================== web app ===================== */
function doGet(e) {
  let t;
  try { t = HtmlService.createTemplateFromFile('Index'); }
  catch (err) { t = HtmlService.createTemplateFromFile('Index.html'); }
  const token = clean_(e.parameter.t), admin = clean_(e.parameter.admin), ws = clean_(e.parameter.w), tch = clean_(e.parameter.m);
  // המצב הראשון נשלח יחד עם הדף, כדי שלא יהיה עוד סיבוב לשרת אחרי שהדף נטען.
  let state = null, week = 0; STALE_OK_ = true;
  try { week = admin || token ? bootWeek_() : 0; state = admin ? adminState(admin, week) : token ? studentState(token) : tch ? teacherState(tch) : ws ? wsPublicState(ws) : null; } catch (err) { console.log('boot state failed: ' + err); }
  t.boot = JSON.stringify({ token, admin, ws, tch, week, state, old: STALE_HIT_ }).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  return t.evaluate()
    .setTitle('שיעורים – סטודיו DNG')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ===================== sheet helpers ===================== */
const SH_ = {};
const LAZY_SHEETS = ['Workshops', 'WsSignups', 'Inventory', 'Recipes', 'Teachers', 'Subs', 'Payments', 'GroupLinks', 'Trash'];
function sh_(n) {
  if (SH_[n]) return SH_[n];
  let s = ss_().getSheetByName(n);
  if (s && n === 'WsSignups' && s.getLastColumn() < SHEETS[n].length) { const h = SHEETS[n]; s.getRange(1, 1, s.getMaxRows(), h.length).setNumberFormat('@'); s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold'); }
  if (!s && LAZY_SHEETS.indexOf(n) >= 0) { // גיליונות חדשים נוצרים לבד בפעם הראשונה, בלי להריץ setup
    s = ss_().insertSheet(n); const h = SHEETS[n];
    s.getRange(1, 1, s.getMaxRows(), h.length).setNumberFormat('@');
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold'); s.setFrozenRows(1); s.setTabColor('#161616');
    SH_[n] = s;
    if (n === 'Teachers') seedTeachers_();
  }
  return SH_[n] = s;
}
function rows_(n) {
  const s = sh_(n); if (!s) throw new Error('חסר גיליון ' + n + ' – צריך להריץ setup');
  const v = s.getDataRange().getValues(), h = SHEETS[n], out = [];
  for (let i = 1; i < v.length; i++) {
    if (v[i].every(x => x === '' || x === null)) continue;
    const o = { _row: i + 1 };
    h.forEach((k, j) => { o[k] = norm_(v[i][j]); });
    out.push(o);
  }
  return out;
}
function norm_(x) { return x instanceof Date ? Utilities.formatDate(x, TZ, 'yyyy-MM-dd') : String(x == null ? '' : x); }
function rowVals_(n, obj) { return SHEETS[n].map(k => obj[k] == null ? '' : String(obj[k])); }
function append_(n, obj) {
  const s = sh_(n), h = SHEETS[n], r = s.getLastRow() + 1;
  s.getRange(r, 1, 1, h.length).setNumberFormat('@').setValues([rowVals_(n, obj)]);
  return r;
}
/** כותב את כל השורה בקריאה אחת (במקום תא-תא). rec היא השורה המלאה כפי שנקראה. */
function update_(n, rec, obj) {
  Object.keys(obj).forEach(k => { rec[k] = String(obj[k]); });
  sh_(n).getRange(rec._row, 1, 1, SHEETS[n].length).setNumberFormat('@').setValues([rowVals_(n, rec)]);
}
function settings_() { const o = {}; rows_('Settings').forEach(r => o[r.key] = r.value); return o; }
function setSetting_(k, v) {
  const r = rows_('Settings').find(x => x.key === k);
  if (r) update_('Settings', r, { value: v }); else append_('Settings', { key: k, value: v });
  bumpCache_();
}

/* ===================== data in memory + cache =====================
 * כל קריאה לשרת קראה את כל 6 הגיליונות מחדש. עכשיו:
 *  - קריאה בלבד (פתיחת הדף, מעבר שבוע) מגיעה מ-CacheService, אם יש.
 *  - פעולה שכותבת קוראת תמיד מהגיליון עצמו (בתוך הנעילה), מעדכנת גם את הזיכרון,
 *    ושומרת את הנתונים המעודכנים במטמון, כך שהתשובה לא קוראת שוב את הגיליון.
 *  - שינוי ידני בגיליון מופיע באפליקציה תוך CACHE_TTL שניות לכל היותר
 *    (או מיד, עם תפריט "סטודיו DNG ← רענון נתונים" / הפונקציה clearCache).
 *  - פתיחת הדף מקבלת גם נתונים ישנים יותר (עד CACHE_KEEP), כדי שהמסך יעלה מיד, והדף מבקש אחר כך נתונים טריים (BOOT.old).
 *    אחרי החלפת ADMIN_KEY ביד בגיליון צריך להריץ clearCache, אחרת המפתח הישן עוד פותח את הדף עד הרענון הבא.
 */
let STALE_OK_ = false, STALE_HIT_ = false, MEMO_ = null;
const CACHE_KEEP = 21600, CACHE_TTL = 300, CACHE_CHUNK = 90000, LIST_SHEET = { stu: 'Students', inv: 'Invites', abs: 'Absences', mk: 'Makeups', can: 'Cancelled', ws: 'Workshops', wss: 'WsSignups', stock: 'Inventory', rec: 'Recipes', tch: 'Teachers', sub: 'Subs', pay: 'Payments', grp: 'GroupLinks' };
function cacheVer_(c) { return c.get('dver') || '0'; }
function cacheGet_() {
  try {
    const c = CacheService.getScriptCache(), ver = cacheVer_(c), n = +c.get('dn_' + ver);
    if (!n) return snapGet_();
    const keys = []; for (let i = 0; i < n; i++) keys.push('dc_' + ver + '_' + i);
    const got = c.getAll(keys); let json = '';
    for (let i = 0; i < n; i++) { if (got[keys[i]] == null) return snapGet_(); json += got[keys[i]]; }
    const D = JSON.parse(json), old = !(Date.now() - D._at <= CACHE_TTL * 1000);
    if (!D._at || !D.trash || (old && !STALE_OK_)) return null;
    STALE_HIT_ = old; return D;
  } catch (e) { console.log('cache read failed: ' + e); return null; }
}
function cachePut_(D, ver) {
  try {
    const c = CacheService.getScriptCache();
    if (ver != null && cacheVer_(c) !== ver) return; // מישהו כתב בינתיים – לא לדרוס בנתונים ישנים
    ver = cacheVer_(c);
    const json = JSON.stringify(D), o = {}; let n = 0;
    for (let i = 0; i < json.length; i += CACHE_CHUNK) o['dc_' + ver + '_' + (n++)] = json.slice(i, i + CACHE_CHUNK);
    o['dn_' + ver] = String(n);
    c.putAll(o, CACHE_KEEP);
    snapPut_(json);
  } catch (e) { console.log('cache write failed: ' + e); }
}
/** עותק אחרון ב-Script Properties: כשהמטמון התרוקן (לילה), הדף עדיין נפתח מיד ולא מחכה לקריאת כל הגיליונות. רק לפתיחת הדף. */
const SNAP_CHUNK = 4000;
function snapPut_(json) {
  try {
    const p = PropertiesService.getScriptProperties(), o = {}, id = Date.now().toString(36); let n = 0;
    for (let i = 0; i < json.length; i += SNAP_CHUNK) o['snap_' + (n++)] = id + '|' + json.slice(i, i + SNAP_CHUNK);
    if (n > 100) { p.deleteProperty('snap_n'); return; } // גדול מדי ל-Properties
    o.snap_n = id + '|' + n; p.setProperties(o);
  } catch (e) { console.log('snapshot failed: ' + e); }
}
function snapGet_() {
  if (!STALE_OK_) return null;
  const all = PropertiesService.getScriptProperties().getProperties(), h = String(all.snap_n || '').split('|'), n = +h[1]; if (!n) return null;
  let json = '';
  for (let i = 0; i < n; i++) { const v = all['snap_' + i] || ''; if (v.indexOf(h[0] + '|') !== 0) return null; json += v.slice(h[0].length + 1); } // חלקים משתי שמירות שונות לא מתערבבים
  const D = JSON.parse(json); if (!D._at || !D.trash) return null;
  STALE_HIT_ = true; return D;
}
function bumpCache_() {
  try { const c = CacheService.getScriptCache(); c.put('dver', String(Date.now()) + Math.floor(Math.random() * 1000), 21600); }
  catch (e) { console.log('cache bump failed: ' + e); }
}
/** להריץ מהעורך (או מהתפריט) אחרי עריכה ידנית בגיליון, כדי שהאפליקציה תראה אותה מיד. */
function clearCache() { bumpCache_(); PropertiesService.getScriptProperties().deleteProperty('snap_n'); return 'ok'; }

/** הוספת שורה גם לגיליון וגם לנתונים שבזיכרון. */
function addRow_(D, list, obj) {
  const n = LIST_SHEET[list], rec = { _row: append_(n, obj) };
  SHEETS[n].forEach(k => { rec[k] = obj[k] == null ? '' : String(obj[k]); });
  D[list].push(rec); D._dirty = true;
  return rec;
}
function setRow_(D, list, rec, obj) { update_(LIST_SHEET[list], rec, obj); D._dirty = true; }
function delRow_(D, list, rec) {
  if (D._tr) { const o = {}; SHEETS[LIST_SHEET[list]].forEach(k => { o[k] = rec[k]; }); D._tr.push({ l: list, o }); } // נשמר ב"נמחקו לאחרונה"
  sh_(LIST_SHEET[list]).deleteRow(rec._row);
  D[list] = D[list].filter(r => r !== rec);
  D[list].forEach(r => { if (r._row > rec._row) r._row--; });
  D._dirty = true;
}
/** אחרי כתיבה: גרסה חדשה במטמון, עם הנתונים המעודכנים. */
function saveCache_(D) { if (!D._dirty) return; delete D._dirty; bumpCache_(); cachePut_(D, null); }
function clean_(s) { return String(s || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 64); }
function randomToken_(n) {
  const a = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789'; let s = '';
  for (let i = 0; i < n; i++) s += a.charAt(Math.floor(Math.random() * a.length));
  return s;
}
function withLock_(fn) {
  const l = LockService.getScriptLock(); l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}

/* ===================== dates (Israel) ===================== */
let NOW_ = null, NOW_AT_ = 0;
function ilNow_() {
  if (NOW_ && Date.now() - NOW_AT_ < 20000) return NOW_;
  NOW_AT_ = Date.now(); return NOW_ = ilNow0_();
}
function ilNow0_() {
  const p = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH mm u').split(' ');
  return { date: p[0], min: (+p[1]) * 60 + (+p[2]), dow: (+p[3]) % 7 };
}
function addDays_(iso, n) { const d = new Date(iso + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function weekOf_(iso) { return addDays_(iso, -new Date(iso + 'T12:00:00Z').getUTCDay()); }
function weekStart_(off) { const n = ilNow_(); return addDays_(n.date, -n.dow + 7 * (off || 0)); }
function partOf_(from) { const h = +String(from).slice(0, 2); return h < 12 ? 'בוקר' : h < 17 ? 'צהריים' : 'ערב'; }
function slotSort_(a, b) { return a.dow - b.dow || a.from.localeCompare(b.from); }
/** טוען את השיעורים ואת כללי הביטול מההגדרות. חייב לרוץ לפני כל שימוש ב-SLOTS (load_ עושה את זה). */
function useSettings_(set) {
  let raw = null;
  try { raw = JSON.parse(set.SLOTS || 'null'); } catch (e) { console.log('bad SLOTS: ' + e); }
  if (!Array.isArray(raw) || !raw.length) raw = DEF_SLOTS;
  ALL_SLOTS = raw.map(s => Object.assign({}, s, { seats: +s.seats || +set.SEATS || 8, on: s.on !== false, day: DAYS_HE[s.dow], part: partOf_(s.from), hist: s.hist || [] })).sort(slotSort_);
  ALL_SLOTS.forEach(s => { s.name0 = s.day + ' ' + s.part; });
  SLOTS = ALL_SLOTS.filter(s => s.on);
  // שני שיעורים באותו יום ובאותו חלק של היום: השעה נכנסת לשם, כדי שהתשלומים והייבוא לא יתבלבלו ביניהם
  SLOTS.forEach(s => { if (SLOTS.filter(x => x.name0 === s.name0).length > 1) s.part += ' ' + s.from; });
  RULES = { am: hm_(set.CANCEL_AM) || '19:00', pm: hm_(set.CANCEL_PM) || '10:00' };
}
function hm_(x) { const m = /^(\d{1,2}):(\d{2})$/.exec(String(x || '')); return m && +m[1] < 24 && +m[2] < 60 ? ('0' + m[1]).slice(-2) + ':' + m[2] : ''; }
function slotById_(id) { return ALL_SLOTS.find(s => s.id === id); }
function activeSlot_(id) { return SLOTS.find(s => s.id === id); }
/** השיעור כפי שהיה בשבוע מסוים: שינוי של יום או שעה חל משבוע מסוים והלאה, והעבר נשאר כמו שהיה. */
function slotAt_(s, wk) {
  const h = s && s.hist.find(x => wk < x.until);
  return h ? Object.assign({}, s, { dow: h.dow, from: h.from, to: h.to, day: DAYS_HE[h.dow], part: partOf_(h.from) }) : s;
}
/** השיעורים שמתקיימים בשבוע מסוים, לפי סדר הימים. */
function weekSlots_(wk) { return SLOTS.filter(s => !s.start || wk >= s.start).map(s => slotAt_(s, wk)).sort(slotSort_); }
function when_(s) { return { day: s.day, part: s.part, from: s.from, to: s.to }; }
/** השבוע שהאפליקציה נפתחת עליו: אם כל מה שהיה השבוע כבר נגמר, השבוע הבא. */
function bootWeek_() {
  const D = load_(), wk = weekStart_(0), end = addDays_(wk, 7);
  return weekSlots_(wk).every(s => ended_(wk + '_' + s.id)) && !D.ws.some(w => w.date >= wk && w.date < end && !wsEnded_(w)) ? 1 : 0;
}
function lesson_(key) { const wk = key.slice(0, 10), s = slotAt_(slotById_(key.slice(11)), wk); return { wk, s, date: s ? addDays_(wk, s.dow) : wk }; }
function toMin_(hhmm) { const p = hhmm.split(':'); return (+p[0]) * 60 + (+p[1]); }
function started_(key) { const L = lesson_(key), n = ilNow_(); if (!L.s) return true; return L.date < n.date || (L.date === n.date && n.min >= toMin_(L.s.from)); }
function ended_(key) { const L = lesson_(key), n = ilNow_(); if (!L.s) return true; return L.date < n.date || (L.date === n.date && n.min >= toMin_(L.s.to)); }
function absDeadline_(key) {
  const L = lesson_(key); if (!L.s) return null;
  if (toMin_(L.s.from) < 720) return { date: addDays_(L.date, -1), min: toMin_(RULES.am), txt: 'עד ' + RULES.am + ' ביום הקודם' };
  const t = toMin_(RULES.pm) > toMin_(L.s.from) ? L.s.from : RULES.pm; // לא אחרי שהשיעור כבר התחיל
  return { date: L.date, min: toMin_(t), txt: 'עד ' + t + ' באותו יום' };
}
function absLate_(key) { const d = absDeadline_(key), n = ilNow_(); if (!d) return true; return n.date > d.date || (n.date === d.date && n.min >= d.min); }
function slotName_(id) { const s = slotById_(id); return s ? s.day + ' ' + s.part : id; }
function fmtD_(iso) { const p = iso.split('-'); return (+p[2]) + '.' + (+p[1]); }

/* ===================== domain ===================== */
/** fresh=true: לקרוא מהגיליון (לפני כתיבה). אחרת: מהמטמון אם יש. */
function load_(fresh, lists) { if (!fresh && MEMO_) return MEMO_; const D = load0_(fresh, lists); useSettings_(D.set); MEMO_ = fresh ? null : D; return D; }
function load0_(fresh, lists) {
  let ver = null;
  if (fresh && lists) { // פעולה שכותבת: מהמטמון, ורק הגיליונות שהפעולה נוגעת בהם נקראים מחדש (במקום כל 13)
    const hit = cacheGet_();
    if (hit && hit.ws && hit.wss && hit.stock && hit.rec && hit.tch && hit.sub && hit.pay && hit.grp) {
      lists.forEach(l => { hit[l] = rows_(LIST_SHEET[l]); });
      return hit;
    }
  }
  if (!fresh) {
    const hit = cacheGet_(); if (hit && hit.ws && hit.wss && hit.stock && hit.rec && hit.tch && hit.sub && hit.pay && hit.grp) return hit;
    try { ver = cacheVer_(CacheService.getScriptCache()); } catch (e) {}
  }
  const D = {
    _at: Date.now(), trash: trashList_(), stu: rows_('Students'), inv: rows_('Invites'), abs: rows_('Absences'), mk: rows_('Makeups'),
    can: rows_('Cancelled'), ws: rows_('Workshops'), wss: rows_('WsSignups'), stock: rows_('Inventory'), rec: rows_('Recipes'), tch: rows_('Teachers'), sub: rows_('Subs'), pay: rows_('Payments'), grp: rows_('GroupLinks'), set: settings_(),
  };
  if (fresh) bumpCache_();
  cachePut_(D, fresh ? null : ver);
  return D;
}
function cancelled_(D, key) { return D.can.some(r => r.lessonKey === key); }
function seats_(D) { return +(D.set.SEATS || 8); }
function seat_(D, key) {
  const L = lesson_(key);
  const regs = D.stu.filter(s => s.status === 'approved' && s.slot === L.s.id && s.since <= L.date);
  const absent = regs.filter(s => D.abs.some(a => a.token === s.token && a.lessonKey === key));
  const mkOk = D.mk.filter(m => m.lessonKey === key && m.status === 'ok');
  const cancelled = cancelled_(D, key);
  return { regs, absent, mkOk, cancelled, total: L.s.seats, free: cancelled ? 0 : Math.max(0, L.s.seats - regs.length + absent.length - mkOk.length) };
}
function credits_(D, token) {
  const st = D.stu.find(s => s.token === token); if (!st || st.status !== 'approved') return 0;
  let c = +st.bonus || 0;
  c += D.abs.filter(a => a.token === token).length;
  D.can.forEach(r => {
    const k = r.lessonKey, L = lesson_(k);
    if (L.s && L.s.id === st.slot && st.since <= L.date && !D.abs.some(a => a.token === token && a.lessonKey === k)) c += 1;
  });
  c -= D.mk.filter(m => m.token === token && m.status === 'ok').length;
  return c;
}
function pendingMkCount_(D, token) { return D.mk.filter(m => m.token === token && m.status === 'pending' && !ended_(m.lessonKey)).length; }
function notify_(D, subject, body, linkLabel) {
  try {
    const to = D.set.NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
    const url = ScriptApp.getService().getUrl();
    MailApp.sendEmail(to, subject, body + (url ? '\n\n' + (linkLabel || 'לאישור') + ': ' + url + '?admin=' + D.set.ADMIN_KEY : ''));
  } catch (e) { console.log('mail failed: ' + e); }
}

/* ===================== student API ===================== */
function studentState(token) { return studentState_(load_(), clean_(token)); }
function studentState_(D, token) {
  if (!token || !D.inv.some(i => i.token === token)) return { state: 'invalid' };
  const st = D.stu.find(s => s.token === token);
  const occupancy = {}; SLOTS.forEach(s => occupancy[s.id] = D.stu.filter(x => x.status === 'approved' && x.slot === s.id).length);
  const inv = D.inv.find(i => i.token === token) || {};
  const base = { slots: SLOTS, seats: seats_(D), occupancy, fixedSlot: activeSlot_(inv.slot) ? inv.slot : '', set: { foot: footTxt_(D) } };
  if (!st) return Object.assign(base, { state: 'new', label: inv.label || '' });
  if (st.status === 'pending') return Object.assign(base, { state: 'pending', me: { name: st.name, phone: st.phone, slot: st.slot, note: st.note } });
  if (st.status === 'rejected') return Object.assign(base, { state: 'rejected', me: { name: st.name, phone: st.phone, slot: st.slot, note: st.note } });
  if (st.status !== 'approved') return Object.assign(base, { state: 'removed' });
  const weeks = [0, 1, 2, 3].map(w => {
    const wk = weekStart_(w);
    return { wk, lessons: weekSlots_(wk).map(s => {
      const key = wk + '_' + s.id, L = lesson_(key), S = seat_(D, key), m = D.mk.find(x => x.token === token && x.lessonKey === key);
      return { key, slot: s.id, t: when_(s), date: L.date, free: S.free, total: S.total, cancelled: S.cancelled,
        mine: s.id === st.slot && st.since <= L.date,
        absent: D.abs.some(a => a.token === token && a.lessonKey === key),
        mk: m ? m.status : '', teacher: teacherNames_(D, key), started: started_(key), ended: ended_(key), absLate: absLate_(key), absBy: absDeadline_(key).txt };
    }) };
  });
  return Object.assign(base, { state: 'ok', me: { name: st.name, slot: st.slot }, credits: credits_(D, token), pendingMk: pendingMkCount_(D, token), weeks,
    workshops: D.ws.filter(w => w.status === 'open' && !wsEnded_(w)).sort(wsSort_).map(w => wsPub_(D, w, token)) });
}
function register(token, f) {
  token = clean_(token);
  return withLock_(() => {
    const D = load_(true);
    const inv = D.inv.find(i => i.token === token);
    if (!inv) throw new Error('קישור לא תקין');
    if (activeSlot_(inv.slot)) f.slot = inv.slot;
    const name = String(f.name || '').trim().slice(0, 40), phone = String(f.phone || '').trim().slice(0, 20);
    const slot = activeSlot_(f.slot) ? f.slot : '', note = String(f.note || '').trim().slice(0, 140);
    if (!name || !slot) throw new Error('צריך שם ושיעור');
    const st = D.stu.find(s => s.token === token);
    if (st && (st.status === 'approved' || st.status === 'removed')) throw new Error('כבר רשום/ה');
    const obj = { token, name, phone, slot, status: 'pending', requestedAt: Date.now(), note };
    if (st) setRow_(D, 'stu', st, obj); else addRow_(D, 'stu', Object.assign({ since: '', bonus: '0' }, obj));
    saveCache_(D);
    notify_(D, 'בקשת הרשמה: ' + name, name + ' (' + phone + ') מבקש/ת מקום קבוע ב' + slotName_(slot) + (note ? '\nהערה: ' + note : ''));
    return studentState_(D, token);
  });
}
function setAbsence(token, key, on) {
  token = clean_(token);
  return withLock_(() => {
    const D = load_(true), st = D.stu.find(s => s.token === token && s.status === 'approved');
    if (!st) throw new Error('אין הרשאה');
    const L = lesson_(key);
    if (!L.s || L.s.id !== st.slot || st.since > L.date) throw new Error('זה לא השיעור הקבוע שלך');
    if (absLate_(key)) throw new Error('עבר מועד הביטול (' + absDeadline_(key).txt + '). לביטול מאוחר פנו לסטודיו');
    const ex = D.abs.find(a => a.token === token && a.lessonKey === key);
    if (on && !ex) addRow_(D, 'abs', { token, lessonKey: key, createdAt: Date.now() });
    if (!on && ex) delRow_(D, 'abs', ex);
    saveCache_(D);
    return studentState_(D, token);
  });
}
function requestMakeup(token, key) {
  token = clean_(token);
  return withLock_(() => {
    const D = load_(true), st = D.stu.find(s => s.token === token && s.status === 'approved');
    if (!st) throw new Error('אין הרשאה');
    const L = lesson_(key); if (!L.s || !weekSlots_(L.wk).some(s => s.id === L.s.id)) throw new Error('שיעור לא קיים');
    if (started_(key)) throw new Error('השיעור כבר התחיל');
    if (L.s.id === st.slot && st.since <= L.date) throw new Error('זה השיעור הקבוע שלך');
    if (D.mk.some(m => m.token === token && m.lessonKey === key)) throw new Error('כבר ביקשת את השיעור הזה');
    if (seat_(D, key).free <= 0) throw new Error('אין מקום פנוי בשיעור');
    if (credits_(D, token) - pendingMkCount_(D, token) <= 0) throw new Error('אין יתרת השלמות');
    addRow_(D, 'mk', { token, lessonKey: key, status: 'pending', createdAt: Date.now(), decidedAt: '' });
    saveCache_(D);
    notify_(D, 'בקשת השלמה: ' + st.name, st.name + ' מבקש/ת השלמה ב' + L.s.day + ' ' + L.s.part + ' ' + fmtD_(L.date));
    return studentState_(D, token);
  });
}
function cancelMakeup(token, key) {
  token = clean_(token);
  return withLock_(() => {
    const D = load_(true), m = D.mk.find(x => x.token === token && x.lessonKey === key && x.status === 'pending');
    if (m) delRow_(D, 'mk', m);
    saveCache_(D);
    return studentState_(D, token);
  });
}

/* ===================== admin API ===================== */
function isAdmin_(D, key) { return !!key && clean_(key) === D.set.ADMIN_KEY; }
function adminState(adminKey, weekOff, month) { return adminState_(load_(), adminKey, weekOff, month); }
function adminState_(D, adminKey, weekOff, month) {
  if (!isAdmin_(D, adminKey)) return { state: 'denied' };
  const byTok = {}; D.stu.forEach(s => byTok[s.token] = s);
  const nm = t => (byTok[t] && byTok[t].name) || 'ללא שם';
  const url = D.set.APP_URL || ScriptApp.getService().getUrl() || '';
  const pendingJoin = D.stu.filter(s => s.status === 'pending').map(s => ({ token: s.token, name: s.name, phone: s.phone, slot: s.slot, note: s.note, taken: D.stu.filter(x => x.status === 'approved' && x.slot === s.slot).length }));
  const pendingMk = D.mk.filter(m => m.status === 'pending' && !ended_(m.lessonKey)).map(m => {
    const L = lesson_(m.lessonKey); return { token: m.token, key: m.lessonKey, name: nm(m.token), slot: L.s ? L.s.id : '', date: L.date, free: seat_(D, m.lessonKey).free, credits: credits_(D, m.token) };
  });
  const wk = weekStart_(weekOff || 0);
  const week = weekSlots_(wk).map(s => {
    const key = wk + '_' + s.id, S = seat_(D, key);
    const sub = D.sub.find(x => x.lessonKey === key);
    return { key, slot: s.id, t: when_(s), date: lesson_(key).date, free: S.free, total: S.total, cancelled: S.cancelled, ended: ended_(key),
      teacher: teacherNames_(D, key), regular: tchNames_(regularTeachers_(D, s.id)), sub: sub ? sub.teacherId : '',
      regs: S.regs.map(r => ({ token: r.token, name: r.name, absent: S.absent.some(a => a.token === r.token) })),
      mk: S.mkOk.map(m => ({ token: m.token, name: nm(m.token) })) };
  });
  const students = D.stu.filter(s => s.status === 'approved').map(s => ({ token: s.token, name: s.name, phone: s.phone, slot: s.slot, bonus: +s.bonus || 0, credits: credits_(D, s.token) }))
    .sort((a, b) => a.name.localeCompare(b.name, 'he'));
  const invites = D.inv.slice(-200).reverse().map(i => ({ token: i.token, label: i.label, slot: i.slot, grp: i.slot || ((D.stu.find(x => x.token === i.token) || {}).slot || ''), used: !!byTok[i.token], link: (D.set.APP_URL || url) ? (D.set.APP_URL || url) + '?t=' + i.token : '' }));
  const base = D.set.APP_URL || url;
  const workshops = D.ws.slice().sort(wsSort_).filter(w => !wsEnded_(w) || w.date >= addDays_(ilNow_().date, -14)).map(w => Object.assign(wsPub_(D, w, ''), {
    status: w.status, link: base ? base + '?w=' + w.id : '',
    signups: D.wss.filter(x => x.wsId === w.id && x.status !== 'no').map(x => ({ sid: x.sid, name: x.name, phone: x.phone, status: x.status, student: !!x.token, payUrl: x.payUrl || '', company: x.company ? x.company + ' · ח.פ ' + x.taxId + ' · ' + x.email : '', paid: x.paid === '1' })) }));
  const pendingWs = D.wss.filter(x => x.status === 'pending').map(x => { const w = D.ws.find(y => y.id === x.wsId); return w && !wsEnded_(w) ? { sid: x.sid, name: x.name, phone: x.phone, title: w.title, date: w.date, free: wsFree_(D, w) } : null; }).filter(Boolean);
  const stock = D.stock.map(stockPub_).sort((a, b) => (a.cat || '\uffff').localeCompare(b.cat || '\uffff', 'he') || a.name.localeCompare(b.name, 'he'));
  return { state: 'ok', slots: SLOTS, allSlots: ALL_SLOTS.map(s => ({ id: s.id, dow: s.dow, from: s.from, to: s.to, seats: s.seats, on: s.on, start: s.start || '' })), set: setPub_(D), nextWk: weekStart_(1), seats: seats_(D), wk, pendingJoin, pendingMk, pendingWs, week, students, invites, workshops, stock, recipes: D.rec.map(recPub_).sort((a, b) => a.name.localeCompare(b.name, 'he')),
    trash: D.trash,
    teachers: D.tch.map(t => Object.assign(tchPub_(t), { link: base ? base + '?m=' + t.id : '' })).sort((a, b) => a.name.localeCompare(b.name, 'he')), pay: payState_(D, month), hasUrl: !!url };
}
/** הגיליונות שכל פעולת ניהול נוגעת בהם. פעולה לא מוכרת קוראת הכל מחדש. */
function actLists_(act) {
  if (/^(approve|reject|slot|bonus|remove)$/.test(act)) return ['stu'];
  if (/^mk(ok|no)$/.test(act)) return ['mk'];
  if (act === 'absence') return ['abs', 'stu'];
  if (act === 'cancel') return ['can'];
  if (act === 'invite' || act === 'revoke') return ['inv'];
  if (act === 'invRelease') return ['inv', 'stu', 'abs', 'mk'];
  if (act.indexOf('ws') === 0) return ['ws', 'wss'];
  if (act.indexOf('stock') === 0) return ['stock', 'rec'];
  if (act.indexOf('tch') === 0) return ['tch', 'sub'];
  if (act.indexOf('pay') === 0) return ['pay', 'grp', 'stu', 'inv', 'can'];
  return null;
}
/* ===================== "נמחקו לאחרונה" (התחרטתי) =====================
 * כל מחיקה בניהול נשמרת בגיליון Trash (שורות שנמחקו, או הסטטוס הקודם של תלמיד שהוסר),
 * וניתן להחזיר אותה בלחיצה. רשומות נמחקות מעצמן אחרי TRASH_DAYS ימים.
 */
const TRASH_ACTS = ['remove', 'revoke', 'wsDelete', 'stockDelete', 'stockRecipeDelete', 'tchDelete', 'payDelete'];
const TRASH_DAYS = 30, TRASH_KEY = { stu: 'token', inv: 'token', ws: 'id', wss: 'sid', stock: 'id', rec: 'id', tch: 'id', pay: 'id' };
/** בלי תוכן השורות שנמחקו: רק מה שהמסך מציג. נשמר במטמון עם שאר הנתונים. */
function trashList_() { return rows_('Trash').sort((a, b) => b.at - a.at).slice(0, 20).map(r => ({ id: r.id, at: +r.at, label: r.label })); }
function trashLog_(items) {
  if (!items.length) return;
  const last = items[items.length - 1].o, label = last.name || last.title || last.label || 'פריט';
  const s = sh_('Trash'), cut = Date.now() - TRASH_DAYS * 86400000;
  rows_('Trash').filter(r => +r.at < cut).sort((a, b) => b._row - a._row).forEach(r => s.deleteRow(r._row));
  append_('Trash', { id: randomToken_(10), at: Date.now(), label, items: JSON.stringify(items) });
}
function trashUndo_(D, id) {
  const r = rows_('Trash').find(x => x.id === clean_(id)); if (!r) throw new Error('כבר לא ניתן להחזיר');
  JSON.parse(r.items).forEach(it => {
    const key = TRASH_KEY[it.l], cur = D[it.l].find(x => x[key] === it.o[key]);
    if (it.s !== undefined) { if (cur) setRow_(D, it.l, cur, { status: it.s }); }
    else if (!cur) addRow_(D, it.l, it.o);
  });
  sh_('Trash').deleteRow(r._row); D.trash = trashList_();
}
function adminAction(adminKey, act, p) {
  p = p || {};
  return withLock_(() => {
    const D = load_(true, actLists_(act)); if (!isAdmin_(D, adminKey)) throw new Error('אין הרשאה');
    const st = p.token ? D.stu.find(s => s.token === clean_(p.token)) : null;
    if (TRASH_ACTS.indexOf(act) >= 0) D._tr = [];
    if (act === 'trashUndo') trashUndo_(D, p.id);
    else if (act === 'approve' && st) setRow_(D, 'stu', st, { status: 'approved', since: weekStart_(0), bonus: st.bonus || '0' });
    else if (act === 'reject' && st) setRow_(D, 'stu', st, { status: 'rejected' });
    else if ((act === 'mkok' || act === 'mkno') && p.key) {
      const m = D.mk.find(x => x.token === clean_(p.token) && x.lessonKey === p.key);
      if (m) setRow_(D, 'mk', m, { status: act === 'mkok' ? 'ok' : 'no', decidedAt: Date.now() });
    }
    else if (act === 'absence' && st && p.key) {
      const ex = D.abs.find(a => a.token === st.token && a.lessonKey === p.key);
      if (p.on && !ex) addRow_(D, 'abs', { token: st.token, lessonKey: p.key, createdAt: Date.now() });
      if (!p.on && ex) delRow_(D, 'abs', ex);
    }
    else if (act === 'cancel' && p.key) {
      const r = D.can.find(x => x.lessonKey === p.key);
      if (r) delRow_(D, 'can', r); else addRow_(D, 'can', { lessonKey: p.key, createdAt: Date.now() });
    }
    else if (act === 'slot' && st && activeSlot_(p.slot)) setRow_(D, 'stu', st, { slot: p.slot, since: weekStart_(0) });
    else if (act === 'bonus' && st) setRow_(D, 'stu', st, { bonus: (+st.bonus || 0) + (+p.delta || 0) });
    else if (act === 'remove' && st) { if (D._tr) D._tr.push({ l: 'stu', o: { token: st.token, name: st.name }, s: st.status }); setRow_(D, 'stu', st, { status: 'removed' }); }
    else if (act === 'invite') addRow_(D, 'inv', { token: randomToken_(16), label: String(p.label || '').slice(0, 40), createdAt: Date.now(), slot: activeSlot_(p.slot) ? p.slot : '' });
    else if (act === 'invRelease' && p.token) {
      // שחרור קישור: מוחקים את התלמיד/ה שתפס/ה אותו, כדי שהקישור יהיה פתוח לשימוש מחדש
      const t = clean_(p.token);
      D.stu.filter(x => x.token === t).forEach(x => delRow_(D, 'stu', x));
      D.abs.filter(x => x.token === t).forEach(x => delRow_(D, 'abs', x));
      D.mk.filter(x => x.token === t).forEach(x => delRow_(D, 'mk', x));
    }
    else if (act === 'revoke' && p.token) { const r = D.inv.find(i => i.token === clean_(p.token)); if (r) delRow_(D, 'inv', r); }
    else if (act === 'wsSave') {
      const f = wsFields_(p), w = p.id ? D.ws.find(x => x.id === clean_(p.id)) : null;
      if (w) setRow_(D, 'ws', w, f); else addRow_(D, 'ws', Object.assign({ id: randomToken_(10), status: 'open', createdAt: Date.now() }, f));
    }
    else if (act === 'wsToggle' && p.id) { const w = D.ws.find(x => x.id === clean_(p.id)); if (w) setRow_(D, 'ws', w, { status: w.status === 'open' ? 'closed' : 'open' }); }
    else if (act === 'wsDelete' && p.id) {
      const id = clean_(p.id), w = D.ws.find(x => x.id === id);
      D.wss.filter(x => x.wsId === id).sort((a, b) => b._row - a._row).forEach(x => delRow_(D, 'wss', x));
      if (w) delRow_(D, 'ws', w);
    }
    else if ((act === 'wsOk' || act === 'wsNo') && p.sid) {
      const x = D.wss.find(y => y.sid === clean_(p.sid));
      if (x) setRow_(D, 'wss', x, { status: act === 'wsOk' ? 'ok' : 'no' });
    }
    else if (act === 'wsPayCheck' && p.id) { // מי שילם: חשבוניות ב-Morning עם התיאור של קישור הנרשם
      const id = clean_(p.id), L = D.wss.filter(x => x.wsId === id && x.payDesc && x.paid !== '1');
      if (L.length) {
        const from = Utilities.formatDate(new Date(Math.min.apply(null, L.map(x => +x.createdAt || Date.now())) - 864e5), TZ, 'yyyy-MM-dd'), docs = [];
        for (let pg = 1; pg <= 10; pg++) {
          const d = mFetch_('post', '/documents/search', { fromDate: from, toDate: addDays_(ilNow_().date, 1), page: pg, pageSize: 100 });
          (d.items || []).forEach(x => docs.push(x));
          if (!d.pages || pg >= d.pages) break;
        }
        L.forEach(x => { if (docs.some(d => d.description === x.payDesc || (d.income || []).some(i => i.description === x.payDesc))) setRow_(D, 'wss', x, { paid: '1' }); });
      }
    }
    else if (act === 'wsAdd' && p.id) { // רישום ידני על ידי טל (למשל מי שהתקשר/ה)
      const w = D.ws.find(x => x.id === clean_(p.id)), name = String(p.name || '').trim().slice(0, 40);
      if (w && name) addRow_(D, 'wss', { wsId: w.id, sid: randomToken_(12), token: '', name, phone: String(p.phone || '').trim().slice(0, 20), status: 'ok', createdAt: Date.now() });
    }
    else if (act === 'setSave') setSave_(D, p);
    else if (act.indexOf('stock') === 0) stockAction_(D, act, p);
    else if (act.indexOf('tch') === 0) teacherAction_(D, act, p);
    else if (act.indexOf('pay') === 0) payAction_(D, act, p);
    if (D._tr) { if (D._tr.length) { trashLog_(D._tr); D.trash = trashList_(); D._dirty = true; } delete D._tr; }
    saveCache_(D);
    return adminState_(D, adminKey, p.week || 0, p.month);
  });
}

/* ===================== settings (ניהול ← הגדרות) =====================
 * טל עורך לבד: ימים, שעות ומקומות, מחיר לשיעור, שעות ביטול, טקסטים ומייל. הכל נשמר בגיליון Settings.
 * המזהה של שיעור (id) לא משתנה לעולם, כי הוא חלק מהמפתח של היעדרויות, השלמות וביטולים.
 */
const TEXTS = {
  foot: ['TXT_FOOT', 'לא יכול/ה להגיע? מסמנים "לא אגיע" ומקבלים שיעור השלמה. שיעורי בוקר אפשר לבטל עד {בוקר} ביום הקודם, ושיעורי ערב עד {ערב} באותו יום. את ההשלמה מבקשים בשיעור שיש בו מקום פנוי, והיא נכנסת לתוקף אחרי אישור.'],
  hello: ['TXT_HELLO', 'היי {שם}, זה הקישור האישי שלך להרשמה לשיעורים בסטודיו DNG: {קישור}'],
  payMsg: ['TXT_PAY', 'היי לכולם! התשלום על {קבוצה} בחודש {חודש}: {שיעורים} שיעורים ({תאריכים}), {סכום} ₪ לכל אחד/ת.\nלתשלום: {קישור}\nתודה!'],
};
function text_(D, k) { return D.set[TEXTS[k][0]] || TEXTS[k][1]; }
function footTxt_(D) { return text_(D, 'foot').split('{בוקר}').join(RULES.am).split('{ערב}').join(RULES.pm); }
function setPub_(D) {
  return { price: lessonPrice_(D), amH: RULES.am, pmH: RULES.pm, mail: D.set.NOTIFY_EMAIL || '', foot: text_(D, 'foot'), hello: text_(D, 'hello'), payMsg: text_(D, 'payMsg') };
}
function setSave_(D, p) {
  const v = p.set || {}, W = {}, next = weekStart_(1), list = Array.isArray(p.slots) ? p.slots.slice(0, 20) : [];
  // קודם בודקים הכל, ורק אז כותבים
  const price = num_(v.price); if (!(price > 0)) throw new Error('צריך מחיר לשיעור');
  const am = hm_(v.amH), pm = hm_(v.pmH); if (!am || !pm) throw new Error('צריך שעות ביטול');
  const mail = String(v.mail || '').trim(); if (mail && !mail.split(',').every(x => /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(x.trim()))) throw new Error('כתובת המייל לא תקינה');
  if (text1_(v.hello) && v.hello.indexOf('{קישור}') < 0) throw new Error('בהודעה עם הקישור האישי חסר {קישור}');
  if (text1_(v.payMsg) && v.payMsg.indexOf('{קישור}') < 0) throw new Error('בהודעת התשלום חסר {קישור}');
  const out = list.map(x => {
    const old = slotById_(x.id), dow = Math.floor(+x.dow), from = hm_(x.from), to = hm_(x.to), seats = Math.floor(+x.seats), on = x.on !== false;
    if (!(dow >= 0 && dow <= 6) || !from || !to || to <= from) throw new Error('בשיעור אחד היום או השעות לא תקינים');
    if (!(seats >= 1 && seats <= 30)) throw new Error('מספר המקומות צריך להיות בין 1 ל־30');
    const name = DAYS_HE[dow] + ' ' + partOf_(from);
    if (!old) return { id: newSlotId_(), dow, from, to, seats, on, start: next };
    const n = D.stu.filter(s => s.slot === old.id && s.status === 'approved').length;
    if (on && seats < n && seats < old.seats) throw new Error('ב' + name + ' יש ' + n + ' תלמידים קבועים, אי אפשר פחות מקומות');
    if (old.on && !on) {
      if (D.stu.some(s => s.slot === old.id && (s.status === 'approved' || s.status === 'pending'))) throw new Error('ב' + name + ' יש תלמידים. קודם מעבירים אותם לשיעור אחר');
      if (D.mk.some(m => m.lessonKey.slice(11) === old.id && (m.status === 'ok' || m.status === 'pending') && !ended_(m.lessonKey))) throw new Error('ב' + name + ' יש השלמות שעוד לא היו');
    }
    const hist = old.hist.slice(), changed = old.dow !== dow || old.from !== from || old.to !== to;
    // שינוי ראשון לשבוע הבא: שומרים איך זה היה עד אז. שיעור שעוד לא התחיל אין לו עבר
    if (changed && !(old.start && old.start >= next) && !hist.some(h => h.until === next)) hist.push({ until: next, dow: old.dow, from: old.from, to: old.to });
    const o = { id: old.id, dow, from, to, seats, on, hist: hist.filter(h => !(h.until === next && h.dow === dow && h.from === from && h.to === to)) };
    if (old.start) o.start = old.start;
    return o;
  });
  ALL_SLOTS.forEach(s => { if (!out.some(o => o.id === s.id)) throw new Error('ההגדרות השתנו בינתיים. צריך לרענן את הדף'); });
  if (!out.some(o => o.on)) throw new Error('צריך לפחות שיעור אחד פעיל');
  const seen = {}; out.filter(o => o.on).forEach(o => { const k = o.dow + o.from; if (seen[k]) throw new Error('יש שני שיעורים באותו יום ובאותה שעה'); seen[k] = 1; });
  W.SLOTS = JSON.stringify(out); W.LESSON_PRICE = String(price); W.CANCEL_AM = am; W.CANCEL_PM = pm; W.NOTIFY_EMAIL = mail;
  Object.keys(TEXTS).forEach(k => { const t = text1_(v[k]); W[TEXTS[k][0]] = t === TEXTS[k][1] ? '' : t; });
  Object.keys(W).forEach(k => { if (String(D.set[k] || '') !== W[k]) { setSetting_(k, W[k]); D.set[k] = W[k]; } });
  D._dirty = true; useSettings_(D.set);
}
function text1_(x) { return String(x || '').replace(/\r/g, '').trim().slice(0, 600); }
function newSlotId_() { return 's' + randomToken_(8).toLowerCase(); }

/* ===================== workshops (סדנאות חד-פעמיות) =====================
 * סדנה = אירוע חד-פעמי עם תאריך, שעות, מספר מקומות, מחיר ותיאור. לא קשורה לשיעורים
 * הקבועים ולא ליתרת ההשלמות. נרשמים אליה תלמידים (מהקישור האישי) או כל אחד מקישור
 * הסדנה (?w=ID). אם הסדנה "דורשת אישור", ההרשמה מחכה לאישור של טל; אחרת נכנסת מיד.
 * מקום נתפס גם ע"י הרשמה שממתינה לאישור, כדי שלא יהיה עודף נרשמים.
 */
function wsSort_(a, b) { return (a.date + a.from).localeCompare(b.date + b.from); }
function wsEnded_(w) { const n = ilNow_(); return w.date < n.date || (w.date === n.date && n.min >= toMin_(w.to || '23:59')); }
function wsStarted_(w) { const n = ilNow_(); return w.date < n.date || (w.date === n.date && n.min >= toMin_(w.from || '00:00')); }
function wsTaken_(D, w) { return D.wss.filter(x => x.wsId === w.id && (x.status === 'ok' || x.status === 'pending')).length; }
function wsFree_(D, w) { return Math.max(0, (+w.seats || 0) - wsTaken_(D, w)); }
function wsPub_(D, w, token) {
  const me = token ? D.wss.find(x => x.wsId === w.id && x.token === token && x.status !== 'no') : null;
  return { id: w.id, title: w.title, date: w.date, from: w.from, to: w.to, seats: +w.seats || 0, price: w.price, desc: w.desc,
    approve: w.approve === '1', studentsOnly: w.who === 'students', open: w.status === 'open', free: wsFree_(D, w), started: wsStarted_(w), ended: wsEnded_(w), mine: me ? me.status : '' };
}
function wsFields_(p) {
  const hm = s => /^\d{1,2}:\d{2}$/.test(String(s || '')) ? ('0' + s).slice(-5) : '';
  const title = String(p.title || '').trim().slice(0, 60), date = /^\d{4}-\d{2}-\d{2}$/.test(p.date || '') ? p.date : '';
  const from = hm(p.from), to = hm(p.to), seats = Math.max(1, Math.min(99, Math.floor(+p.seats || 0)));
  if (!title || !date || !from || !to) throw new Error('צריך שם, תאריך ושעות');
  if (to <= from) throw new Error('שעת הסיום צריכה להיות אחרי שעת ההתחלה');
  if (!(+p.seats > 0)) throw new Error('צריך מספר מקומות');
  return { title, date, from, to, seats, price: String(p.price || '').trim().slice(0, 30), desc: String(p.desc || '').trim().slice(0, 400), approve: p.approve ? '1' : '', who: p.studentsOnly ? 'students' : '' };
}
function wsDateTxt_(w) { return fmtD_(w.date) + ' ' + w.from + '–' + w.to; }
function wsDayName_(iso) { return DAYS_HE[new Date(iso + 'T12:00:00Z').getUTCDay()]; }

/** דף ציבורי של סדנה (?w=ID) */
function wsPublicState(id) { return wsPublicState_(load_(), clean_(id)); }
function wsPublicState_(D, id, done, payUrl) {
  const w = D.ws.find(x => x.id === id);
  if (!w) return { state: 'wsinvalid' };
  return { state: 'ws', ws: wsPub_(D, w, ''), done: done || '', payUrl: payUrl || '' };
}
/** הרשמה לסדנה. token = קישור אישי של תלמיד/ה (אם יש). f = { name, phone } למי שנרשם/ת מקישור הסדנה. */
function wsSignup(id, token, f) {
  id = clean_(id); token = clean_(token); f = f || {};
  return withLock_(() => {
    const D = load_(true), w = D.ws.find(x => x.id === id);
    if (!w) throw new Error('הסדנה לא נמצאה');
    if (w.status !== 'open') throw new Error('ההרשמה לסדנה סגורה');
    if (wsStarted_(w)) throw new Error('הסדנה כבר התחילה');
    let name, phone;
    if (token) {
      const st = D.stu.find(s => s.token === token && s.status === 'approved');
      if (!st) throw new Error('אין הרשאה');
      if (D.wss.some(x => x.wsId === id && x.token === token && x.status !== 'no')) throw new Error('כבר נרשמת לסדנה הזו');
      name = st.name; phone = st.phone;
    } else {
      if (w.who === 'students') throw new Error('הסדנה הזו פתוחה רק לתלמידי הסטודיו');
      name = String(f.name || '').trim().slice(0, 40); phone = String(f.phone || '').trim().slice(0, 20);
      if (!name || !phone) throw new Error('צריך שם וטלפון');
      const digits = s => String(s).replace(/\D/g, '');
      if (D.wss.some(x => x.wsId === id && x.status !== 'no' && digits(x.phone) === digits(phone))) throw new Error('המספר הזה כבר רשום לסדנה');
    }
    if (wsFree_(D, w) <= 0) throw new Error('אין יותר מקומות בסדנה');
    const status = w.approve === '1' ? 'pending' : 'ok';
    const rec = { wsId: id, sid: randomToken_(12), token, name, phone, status, createdAt: Date.now() };
    if (!token && String(f.company || '').trim()) { // תשלום על ידי חברה: שם חברה, ח.פ ומייל
      rec.company = String(f.company).trim().slice(0, 60); rec.taxId = String(f.taxId || '').replace(/\D/g, '').slice(0, 12); rec.email = String(f.email || '').trim().slice(0, 60);
      if (!rec.taxId || !/^\S+@\S+\.\S+$/.test(rec.email)) throw new Error('לתשלום על ידי חברה צריך ח.פ ומייל תקין');
    }
    // תשלום: למי שנרשם מקישור הסדנה ויש מחיר בסדנה – נוצר קישור תשלום אישי ב-Morning. אם נכשל, ההרשמה נשמרת בלי קישור.
    const amount = token ? 0 : num_(String(w.price || '').replace(/[^\d.,]/g, ''));
    if (amount > 0 && mProps_().id) {
      try {
        const desc = 'סדנה ' + w.title + ' ' + fmtD_(w.date) + ' – ' + (rec.company ? rec.company + ' (' + name + ')' : name) + ' (' + rec.sid.slice(0, 4) + ')';
        rec.payUrl = mCreateGroupLink_(desc, amount, rec.company).url; rec.payDesc = desc;
      } catch (e) { console.log('ws pay link failed: ' + e.message); }
    }
    addRow_(D, 'wss', rec);
    saveCache_(D);
    notify_(D, (status === 'pending' ? 'בקשת הרשמה לסדנה: ' : 'נרשמ/ה לסדנה: ') + name,
      name + ' (' + phone + ') ' + (status === 'pending' ? 'מבקש/ת להירשם' : 'נרשמ/ה') + ' לסדנה "' + w.title + '" ב' + wsDayName_(w.date) + ' ' + wsDateTxt_(w) +
      '\nנשארו ' + wsFree_(D, w) + ' מקומות.');
    return token ? studentState_(D, token) : wsPublicState_(D, id, status, rec.payUrl);
  });
}
/** תלמיד/ה מבטל/ת הרשמה לסדנה (רק לפני שהתחילה). */
function wsCancel(id, token) {
  id = clean_(id); token = clean_(token);
  return withLock_(() => {
    const D = load_(true), w = D.ws.find(x => x.id === id);
    const x = D.wss.find(y => y.wsId === id && y.token === token && y.status !== 'no');
    if (!w || !x || !token) throw new Error('לא נמצאה הרשמה');
    if (wsStarted_(w)) throw new Error('הסדנה כבר התחילה');
    delRow_(D, 'wss', x);
    saveCache_(D);
    notify_(D, 'ביטול הרשמה לסדנה: ' + x.name, x.name + ' ביטל/ה את ההרשמה לסדנה "' + w.title + '" (' + wsDateTxt_(w) + ').');
    return studentState_(D, token);
  });
}

/* ===================== inventory (מלאי) =====================
 * כל פריט: שם, כמות, מינימום, יחידה (ק"ג, שקית, בקבוק…) וקטגוריה (לא חובה).
 * פריט "חסר" כשהכמות הגיעה למינימום או ירדה ממנו (ומינימום > 0).
 * ברגע שפריט יורד למינימום נשלח מייל אחד (alerted=1), ושוב רק אחרי שחזר מעל המינימום.
 */
function num_(x) { const n = parseFloat(String(x == null ? '' : x).replace(',', '.')); return isFinite(n) ? Math.round(n * 1000) / 1000 : 0; }
function stockLow_(r) { const m = num_(r.min); return m > 0 && num_(r.qty) <= m; }
function stockPub_(r) { return { id: r.id, name: r.name, qty: num_(r.qty), min: num_(r.min), unit: r.unit, cat: r.cat, note: r.note, low: stockLow_(r), updatedAt: +r.updatedAt || 0 }; }
function stockTxt_(r) { return r.name + ': יש ' + num_(r.qty) + (r.unit ? ' ' + r.unit : '') + ' (מינימום ' + num_(r.min) + ')'; }
function stockOrderList_(D) { return D.stock.filter(stockLow_).sort((a, b) => a.name.localeCompare(b.name, 'he')).map(r => '• ' + stockTxt_(r)).join('\n'); }
/** אחרי שינוי כמות: מייל כשפריט ירד עכשיו למינימום. */
function stockCheck_(D, recs) {
  const fell = [];
  recs.forEach(r => {
    const low = stockLow_(r);
    if (low && r.alerted !== '1') { setRow_(D, 'stock', r, { alerted: '1' }); fell.push(r); }
    else if (!low && r.alerted === '1') setRow_(D, 'stock', r, { alerted: '' });
  });
  if (fell.length) notify_(D, 'מלאי: צריך להזמין ' + fell.map(r => r.name).join(', '),
    'ירד למינימום:\n' + fell.map(r => '• ' + stockTxt_(r)).join('\n') + '\n\nכל מה שצריך להזמין עכשיו:\n' + stockOrderList_(D), 'למלאי');
}
/* מתכון גלזורה: רשימת חומרים מהמלאי עם אחוז מהמשקל היבש (כמו במתכוני גלזורה – יכול לעבור 100% עם תוספים).
 * "הכנתי X ק"ג" מוריד מכל חומר X × אחוז / 100 ק"ג (או בגרמים, אם יחידת החומר היא גרם). */
function recParts_(rr) { try { const a = JSON.parse(rr.parts || '[]'); return Array.isArray(a) ? a : []; } catch (e) { return []; } }
function isGram_(unit) { return /^(גרם|ג'|ג|גר|gr|g)$/i.test(String(unit || '').trim().replace(/["׳.]/g, '')); }
function recNeed_(r, kg, pct) { return num_(kg * num_(pct) / 100 * (isGram_(r.unit) ? 1000 : 1)); }
function recPub_(rr) { return { id: rr.id, name: rr.name, note: rr.note, parts: recParts_(rr), lastMade: +rr.lastMade || 0, lastKg: num_(rr.lastKg) }; }
function stockFields_(p) {
  const name = String(p.name || '').trim().slice(0, 60);
  if (!name) throw new Error('צריך שם לפריט');
  return { name, qty: Math.max(0, num_(p.qty)), min: Math.max(0, num_(p.min)), unit: String(p.unit || '').trim().slice(0, 20),
    cat: String(p.cat || '').trim().slice(0, 30), note: String(p.note || '').trim().slice(0, 140), updatedAt: Date.now() };
}
function stockAction_(D, act, p) {
  const r = p.id ? D.stock.find(x => x.id === clean_(p.id)) : null;
  if (act === 'stockSave') {
    const f = stockFields_(p);
    if (D.stock.some(x => x !== r && x.name === f.name)) throw new Error('כבר יש פריט בשם הזה');
    stockCheck_(D, [r ? (setRow_(D, 'stock', r, f), r) : addRow_(D, 'stock', Object.assign({ id: randomToken_(10), alerted: '' }, f))]);
  }
  else if (act === 'stockDelta' && r) { setRow_(D, 'stock', r, { qty: Math.max(0, num_(num_(r.qty) + num_(p.delta))), updatedAt: Date.now() }); stockCheck_(D, [r]); }
  else if (act === 'stockSet' && r) { setRow_(D, 'stock', r, { qty: Math.max(0, num_(p.qty)), updatedAt: Date.now() }); stockCheck_(D, [r]); }
  else if (act === 'stockDelete' && r) {
    if (D.rec.some(x => recParts_(x).some(y => y.id === r.id))) throw new Error('החומר נמצא במתכון. קודם להוציא אותו מהמתכון');
    delRow_(D, 'stock', r);
  }
  else if (act === 'stockRecipeSave') {
    const name = String(p.name || '').trim().slice(0, 60), rr = p.id ? D.rec.find(x => x.id === clean_(p.id)) : null;
    if (!name) throw new Error('צריך שם למתכון');
    const seen = {}, parts = (Array.isArray(p.parts) ? p.parts : []).map(x => ({ id: clean_(x.id), pct: num_(x.pct) }))
      .filter(x => x.pct > 0 && D.stock.some(r => r.id === x.id) && !seen[x.id] && (seen[x.id] = 1));
    if (!parts.length) throw new Error('צריך לפחות חומר אחד עם אחוז');
    const f = { name, parts: JSON.stringify(parts), note: String(p.note || '').trim().slice(0, 300) };
    if (rr) setRow_(D, 'rec', rr, f); else addRow_(D, 'rec', Object.assign({ id: randomToken_(10), createdAt: Date.now(), lastMade: '', lastKg: '' }, f));
  }
  else if (act === 'stockRecipeDelete' && p.id) { const rr = D.rec.find(x => x.id === clean_(p.id)); if (rr) delRow_(D, 'rec', rr); }
  else if (act === 'stockBatch' && p.id) {
    const rr = D.rec.find(x => x.id === clean_(p.id)), kg = num_(p.kg);
    if (!rr) throw new Error('המתכון לא נמצא');
    if (!(kg > 0)) throw new Error('צריך כמות להכנה');
    const touched = [];
    recParts_(rr).forEach(x => {
      const r = D.stock.find(y => y.id === x.id); if (!r) return;
      setRow_(D, 'stock', r, { qty: Math.max(0, num_(num_(r.qty) - recNeed_(r, kg, x.pct))), updatedAt: Date.now() });
      touched.push(r);
    });
    setRow_(D, 'rec', rr, { lastMade: Date.now(), lastKg: kg });
    stockCheck_(D, touched);
  }
  else if (act === 'stockMail') {
    const list = stockOrderList_(D);
    if (!list) throw new Error('אין כרגע מה להזמין');
    notify_(D, 'מלאי: רשימת הזמנה', 'צריך להזמין:\n' + list, 'למלאי');
  }
}

/* ===================== teachers (מורים) =====================
 * כל מורה: שם, טלפון (לא חובה) והשיעורים הקבועים שלו (Teachers.slots, רשימת slot ids מופרדת בפסיק).
 * לשיעור יכולים להיות כמה מורים. מחליף חד-פעמי לשיעור מסוים נשמר ב-Subs (lessonKey → teacherId)
 * ובא במקום המורים הקבועים של אותו שיעור בלבד.
 */
const TEACHERS_SEED = [ // נכנס פעם אחת, כשגיליון Teachers נוצר. אחר כך משנים מעמוד הניהול.
  { name: 'תאיר', slots: ['sun-am', 'wed-pm'] },
  { name: 'דורון נעמה גלפר', slots: ['sun-pm', 'tue-pm', 'wed-am'] },
];
function seedTeachers_() {
  if (sh_('Teachers').getLastRow() > 1) return;
  TEACHERS_SEED.forEach(t => append_('Teachers', { id: randomToken_(10), name: t.name, phone: '', slots: t.slots.join(','), createdAt: Date.now() }));
}
function tchSlots_(t) { return String(t.slots || '').split(',').filter(id => slotById_(id)); }
function tchPub_(t) { return { id: t.id, name: t.name, phone: t.phone, slots: tchSlots_(t) }; }
/** דף מורה (?m=<מזהה המורה>): צפייה בלבד בכל הסדנאות. בלי טלפונים של נרשמים ובלי שום פעולה. */
function teacherState(id) { return teacherState_(load_(), clean_(id)); }
function teacherState_(D, id) {
  const t = id && D.tch.find(x => x.id === id);
  if (!t) return { state: 'tinvalid' };
  const workshops = D.ws.slice().sort(wsSort_).filter(w => !wsEnded_(w) || w.date >= addDays_(ilNow_().date, -14)).map(w => Object.assign(wsPub_(D, w, ''), {
    status: w.status, signups: D.wss.filter(x => x.wsId === w.id && x.status !== 'no').map(x => ({ name: x.name, status: x.status })) }));
  return { state: 'teacher', name: t.name, workshops };
}
function tchNames_(list) { return list.map(t => t.name).join(' ו'); }
function regularTeachers_(D, slotId) { return D.tch.filter(t => tchSlots_(t).indexOf(slotId) >= 0); }
/** מי מלמד בשיעור הזה: המחליף אם יש, אחרת המורים הקבועים. */
function teachersOf_(D, key) {
  const sub = D.sub.find(x => x.lessonKey === key), t = sub && D.tch.find(x => x.id === sub.teacherId);
  if (t) return [t];
  const L = lesson_(key); return L.s ? regularTeachers_(D, L.s.id) : [];
}
function teacherNames_(D, key) { return tchNames_(teachersOf_(D, key)); }
function teacherAction_(D, act, p) {
  const t = p.id ? D.tch.find(x => x.id === clean_(p.id)) : null;
  if (act === 'tchSave') {
    const name = String(p.name || '').trim().slice(0, 40), phone = String(p.phone || '').trim().slice(0, 20);
    if (!name) throw new Error('צריך שם למורה');
    if (D.tch.some(x => x !== t && x.name === name)) throw new Error('כבר יש מורה בשם הזה');
    if (t) setRow_(D, 'tch', t, { name, phone });
    else addRow_(D, 'tch', { id: randomToken_(10), name, phone, slots: (Array.isArray(p.slots) ? p.slots : []).filter(id => activeSlot_(id)).join(','), createdAt: Date.now() });
  }
  else if (act === 'tchSlot' && t && activeSlot_(p.slot)) {
    const cur = tchSlots_(t).filter(id => id !== p.slot);
    if (p.on) cur.push(p.slot);
    setRow_(D, 'tch', t, { slots: ALL_SLOTS.map(s => s.id).filter(id => cur.indexOf(id) >= 0).join(',') });
  }
  else if (act === 'tchDelete' && t) {
    D.sub.filter(x => x.teacherId === t.id).sort((a, b) => b._row - a._row).forEach(x => delRow_(D, 'sub', x));
    delRow_(D, 'tch', t);
  }
  else if (act === 'tchSub' && p.key && lesson_(p.key).s) { // מחליף לשיעור אחד. teacherId ריק = חוזרים למורה הקבוע
    const ex = D.sub.find(x => x.lessonKey === p.key), tid = clean_(p.teacherId);
    if (tid && !D.tch.some(x => x.id === tid)) throw new Error('המורה לא נמצא');
    if (ex && tid) setRow_(D, 'sub', ex, { teacherId: tid, createdAt: Date.now() });
    else if (ex) delRow_(D, 'sub', ex);
    else if (tid) addRow_(D, 'sub', { lessonKey: p.key, teacherId: tid, createdAt: Date.now() });
  }
}

/** מעדכן את כתובת האפליקציה לקישורים חדשים */
function setAppUrl() { setSetting_('APP_URL', 'https://talpens.github.io/dng/site/'); console.log('APP_URL: ' + settings_().APP_URL); }

/* ===================== payments (תשלומים חודשיים דרך Morning) =====================
 * טל בוחר חודש. לכל שיעור קבוע נספרים התאריכים שלו בחודש, בלי שיעורים שבוטלו (אפשר לתקן ביד).
 * לכל תלמיד/ה: מספר השיעורים שלו/ה בחודש × מחיר לשיעור (Settings.LESSON_PRICE, כולל מע"מ).
 * "יצירת קישורים" פותח ב-Morning (לשעבר חשבונית ירוקה) דף תשלום אישי לכל תלמיד/ה, עם הסכום כבר בפנים.
 * אחרי תשלום Morning מוציא חשבונית מס/קבלה ושולח הודעה ל-doPost, והשורה מסומנת "שילם".
 * מפתחות ה-API נשמרים רק ב-Script Properties (MORNING_ID / MORNING_SECRET), לא בקוד ולא בגיליון.
 */
const MONTHS_HE = ['ינואר', 'פברואר', 'מרץ', 'אפריל', 'מאי', 'יוני', 'יולי', 'אוגוסט', 'ספטמבר', 'אוקטובר', 'נובמבר', 'דצמבר'];
let PAY_MSG_ = '', PAY_PAID_ = null, PAY_IMPORT_ = null;
function lessonPrice_(D) { return num_(D.set.LESSON_PRICE) || 180; }
function monthLabel_(m) { return MONTHS_HE[+m.slice(5, 7) - 1] + ' ' + m.slice(0, 4); }
function defMonth_() { const n = ilNow_(); return +n.date.slice(8) >= 20 ? addDays_(n.date.slice(0, 8) + '28', 7).slice(0, 7) : n.date.slice(0, 7); }
function validMonth_(m) { return /^\d{4}-(0[1-9]|1[0-2])$/.test(String(m || '')) ? m : defMonth_(); }
/** כל התאריכים של שיעור קבוע בחודש, עם מפתח השיעור וסימון אם בוטל. */
function monthLessons_(D, m, slotId) {
  const s = slotById_(slotId), out = []; if (!s) return out;
  for (let wk = weekOf_(m + '-01'); wk.slice(0, 7) <= m; wk = addDays_(wk, 7)) {
    const key = wk + '_' + s.id, date = lesson_(key).date;
    if (date.slice(0, 7) !== m || (s.start && wk < s.start)) continue;
    out.push({ date, key, cancelled: cancelled_(D, key) });
  }
  return out;
}
function stuMonthCount_(D, m, st) { return monthLessons_(D, m, st.slot).filter(l => !l.cancelled && st.since <= l.date).length; }
function payPub_(r) { return r ? { id: r.id, lessons: +r.lessons || 0, amount: num_(r.amount), status: r.status, url: r.url, paidAt: +r.paidAt || 0 } : null; }
function payState_(D, month) {
  const m = validMonth_(month), mp = mProps_(), msg = PAY_MSG_; PAY_MSG_ = '';
  const slots = SLOTS.map(s => { const L = monthLessons_(D, m, s.id); return { id: s.id, dates: L.map(l => ({ date: l.date, cancelled: l.cancelled })), count: L.filter(l => !l.cancelled).length }; });
  const seen = {}, students = D.stu.filter(s => s.status === 'approved').map(s => {
    seen[s.token] = 1;
    return { token: s.token, name: s.name, phone: s.phone, slot: s.slot, lessons: stuMonthCount_(D, m, s), pay: payPub_(D.pay.find(r => r.month === m && r.token === s.token)) };
  });
  D.pay.filter(r => r.month === m && !seen[r.token]).forEach(r => students.push({ token: r.token, name: r.name, phone: r.phone, slot: r.slot, lessons: +r.lessons || 0, gone: true, pay: payPub_(r) }));
  students.sort((a, b) => (a.slot === b.slot ? 0 : SLOTS.findIndex(x => x.id === a.slot) - SLOTS.findIndex(x => x.id === b.slot)) || a.name.localeCompare(b.name, 'he'));
  const paid = PAY_PAID_, imp = PAY_IMPORT_; PAY_PAID_ = null; PAY_IMPORT_ = null;
  const groups = slots.map(s => {
    const g = D.grp.find(r => r.month === m && r.slot === s.id);
    return Object.assign({}, s, { members: D.stu.filter(x => x.status === 'approved' && x.slot === s.id).map(x => x.name).sort((a, b) => a.localeCompare(b, 'he')),
      link: g ? { lessons: +g.lessons || 0, price: num_(g.price), url: g.url, desc: g.desc, createdAt: +g.createdAt || 0 } : null, paid: paid ? (paid[s.id] || []) : null });
  });
  const combos = D.grp.filter(r => r.month === m && String(r.slot).indexOf('combo:') === 0).map(r => {
    const st = D.stu.find(x => x.token === String(r.slot).slice(6));
    return { token: String(r.slot).slice(6), name: st ? st.name : String(r.desc).split(' – ')[0], phone: st ? st.phone : '', lessons: +r.lessons || 0, price: num_(r.price), url: r.url, desc: r.desc, paid: paid ? (paid[r.slot] || []) : null };
  });
  return { month: m, label: monthLabel_(m), price: lessonPrice_(D), slots, groups, combos, imp, students, connected: !!(mp.id && mp.secret), sandbox: mp.sandbox, msg };
}
function payAction_(D, act, p) {
  const r = p.id ? D.pay.find(x => x.id === clean_(p.id)) : null;
  if (act === 'payPrice') {
    const v = num_(p.price); if (!(v > 0)) throw new Error('צריך מחיר לשיעור');
    setSetting_('LESSON_PRICE', String(v)); D.set.LESSON_PRICE = String(v); D._dirty = true;
  }
  else if (act === 'payKeys') {
    const id = String(p.keyId || '').trim(), secret = String(p.secret || '').trim();
    if (!id || !secret) throw new Error('צריך גם מזהה (ID) וגם סוד (Secret)');
    const props = PropertiesService.getScriptProperties(), old = mProps_();
    props.setProperties({ MORNING_ID: id, MORNING_SECRET: secret, MORNING_SANDBOX: p.sandbox ? '1' : '' });
    props.deleteProperty('MORNING_PLUGIN'); mTokenClear_();
    try { mPlugin_(); }
    catch (e) { // המפתח לא עובד – חוזרים למה שהיה
      if (old.id) props.setProperties({ MORNING_ID: old.id, MORNING_SECRET: old.secret, MORNING_SANDBOX: old.sandbox ? '1' : '' });
      else { props.deleteProperty('MORNING_ID'); props.deleteProperty('MORNING_SECRET'); }
      mTokenClear_(); throw e;
    }
    D._dirty = true;
  }
  else if (act === 'payKeysClear') {
    const props = PropertiesService.getScriptProperties();
    ['MORNING_ID', 'MORNING_SECRET', 'MORNING_SANDBOX', 'MORNING_PLUGIN'].forEach(k => props.deleteProperty(k)); mTokenClear_(); D._dirty = true;
  }
  else if (act === 'payCreate') {
    const m = validMonth_(p.month), price = lessonPrice_(D), list = Array.isArray(p.rows) ? p.rows : [];
    if (!mProps_().id) throw new Error('קודם מחברים את Morning (מפתח API)');
    let made = 0, skip = 0; const errs = [];
    list.forEach(x => {
      const st = D.stu.find(s => s.token === clean_(x.token) && s.status === 'approved'), n = Math.max(0, Math.min(10, Math.floor(+x.lessons || 0)));
      if (!st || !n) return;
      const ex = D.pay.find(y => y.month === m && y.token === st.token), amount = n * price;
      if (ex && (ex.status === 'paid' || (ex.url && +ex.lessons === n && num_(ex.amount) === amount))) { skip++; return; }
      const id = ex ? ex.id : randomToken_(12);
      try {
        const url = mCreateLink_(D, m, st, n, price, id);
        const f = { month: m, token: st.token, name: st.name, phone: st.phone, slot: st.slot, lessons: n, amount, status: 'open', url, docId: '', createdAt: Date.now(), paidAt: '' };
        if (ex) setRow_(D, 'pay', ex, f); else addRow_(D, 'pay', Object.assign({ id }, f));
        made++;
      } catch (e) { errs.push(st.name + ': ' + String(e.message || e).replace(/^Error:\s*/, '')); }
      Utilities.sleep(300); // Morning מגביל לכ-3 בקשות בשנייה
    });
    PAY_MSG_ = (made ? 'נוצרו ' + made + ' קישורים' : 'לא נוצרו קישורים חדשים') + (skip ? ' · ' + skip + ' כבר היו' : '') + (errs.length ? '\nשגיאות:\n' + errs.join('\n') : '');
  }
  else if (act === 'payGroupCreate') { // קישור קבוע אחד לכל קבוצה (כל חברי הקבוצה משלמים באותו קישור)
    const m = validMonth_(p.month), price = lessonPrice_(D), counts = p.counts || {};
    if (!mProps_().id) throw new Error('קודם מחברים את Morning (מפתח API)');
    let made = 0, skip = 0; const errs = [];
    SLOTS.forEach(s => {
      const n = Math.max(0, Math.min(10, Math.floor(+counts[s.id] || 0))); if (!n) return;
      const ex = D.grp.find(r => r.month === m && r.slot === s.id), amount = n * price;
      if (ex && ex.url && +ex.lessons === n && num_(ex.price) === amount) { skip++; return; }
      const desc = slotName_(s.id) + ' ' + MONTHS_HE[+m.slice(5, 7) - 1] + ' – ' + n + ' שיעורים';
      try {
        const L = mCreateGroupLink_(desc, amount);
        const f = { month: m, slot: s.id, lessons: n, price: amount, linkId: L.id, url: L.url, desc, createdAt: Date.now() };
        if (ex) setRow_(D, 'grp', ex, f); else addRow_(D, 'grp', f);
        made++;
      } catch (e) { errs.push(slotName_(s.id) + ': ' + String(e.message || e).replace(/^Error:\s*/, '')); }
      Utilities.sleep(300);
    });
    PAY_MSG_ = (made ? 'נוצרו ' + made + ' קישורים לקבוצות' : 'לא נוצרו קישורים חדשים') + (skip ? ' · ' + skip + ' כבר היו' : '') + (errs.length ? '\nשגיאות:\n' + errs.join('\n') : '');
  }
  else if (act === 'payComboCreate') { // קישור אחד לתלמיד/ה שבשתי קבוצות: סכום השיעורים של שתיהן
    const m = validMonth_(p.month), price = lessonPrice_(D), st = D.stu.find(x => x.token === clean_(p.token) && x.status === 'approved');
    const sl = (Array.isArray(p.slots) ? p.slots : []).slice(0, 2), ns = (Array.isArray(p.counts) ? p.counts : []).slice(0, 2).map(v => Math.max(0, Math.min(10, Math.floor(+v || 0))));
    if (!mProps_().id) throw new Error('קודם מחברים את Morning (מפתח API)');
    if (!st) throw new Error('צריך לבחור תלמיד/ה');
    if (sl.length !== 2 || !slotById_(sl[0]) || !slotById_(sl[1]) || sl[0] === sl[1]) throw new Error('צריך לבחור שתי קבוצות שונות');
    if (!ns[0] || !ns[1]) throw new Error('צריך לפחות שיעור אחד בכל קבוצה');
    const n = ns[0] + ns[1], amount = n * price, key = 'combo:' + st.token;
    const desc = st.name + ' – ' + slotName_(sl[0]) + ' + ' + slotName_(sl[1]) + ' ' + MONTHS_HE[+m.slice(5, 7) - 1] + ' – ' + n + ' שיעורים';
    const ex = D.grp.find(r => r.month === m && r.slot === key);
    if (ex && ex.url && +ex.lessons === n && num_(ex.price) === amount && ex.desc === desc) PAY_MSG_ = 'כבר יש קישור משולב עם אותם נתונים';
    else {
      const L = mCreateGroupLink_(desc, amount), f = { month: m, slot: key, lessons: n, price: amount, linkId: L.id, url: L.url, desc, createdAt: Date.now() };
      if (ex) setRow_(D, 'grp', ex, f); else addRow_(D, 'grp', f);
      PAY_MSG_ = 'נוצר קישור משולב ל' + st.name + ': ' + n + ' שיעורים, ' + amount + ' ₪';
    }
  }
  else if (act === 'payGroupCheck') { // מי שילם: חשבוניות ב-Morning עם התיאור של קישור הקבוצה
    const m = validMonth_(p.month), G = D.grp.filter(r => r.month === m && r.desc);
    if (!G.length) throw new Error('עוד אין קישורים לחודש הזה');
    const from = Utilities.formatDate(new Date(Math.min.apply(null, G.map(r => +r.createdAt || Date.now())) - 864e5), TZ, 'yyyy-MM-dd'), to = addDays_(ilNow_().date, 1);
    const docs = [];
    for (let pg = 1; pg <= 10; pg++) {
      const d = mFetch_('post', '/documents/search', { fromDate: from, toDate: to, page: pg, pageSize: 100 });
      (d.items || []).forEach(x => docs.push(x));
      if (!d.pages || pg >= d.pages) break;
    }
    PAY_PAID_ = {};
    G.forEach(g => {
      PAY_PAID_[g.slot] = docs.filter(x => x.description === g.desc || (x.income || []).some(i => i.description === g.desc))
        .map(x => ({ name: (x.client || {}).name || '?', amount: num_(x.amount), date: x.documentDate || '' }));
    });
    PAY_MSG_ = 'נבדק מול Morning (' + docs.length + ' חשבוניות מאז שנוצרו הקישורים)';
  }
  else if (act === 'payImport') { // מי ששילם בחודש מסוים ב-Morning → תלמידים בקבוצות. apply=false: רק תצוגה מקדימה
    const m = /^\d{4}-\d{2}$/.test(p.from || '') ? p.from : addDays_(ilNow_().date.slice(0, 8) + '01', -1).slice(0, 7);
    const last = addDays_(addDays_(m + '-28', 7).slice(0, 8) + '01', -1), docs = [];
    for (let pg = 1; pg <= 10; pg++) {
      const d = mFetch_('post', '/documents/search', { fromDate: m + '-01', toDate: last, page: pg, pageSize: 100 });
      (d.items || []).forEach(x => docs.push(x));
      if (!d.pages || pg >= d.pages) break;
    }
    const digits = x => { let d = String(x || '').replace(/\D/g, ''); if (d.indexOf('972') === 0) d = '0' + d.slice(3); return d; };
    const norm = x => String(x || '').trim().replace(/\s+/g, ' ');
    const slotOf = t => { // "אוקטובר שלישי ערב", "השתלמות מקצועית ראשון ערב"... שני ערב עבר לרביעי ערב
      for (const sl of SLOTS) if (t.indexOf(sl.day + ' ' + sl.part) >= 0) return sl.id;
      return t.indexOf('שני ערב') >= 0 && activeSlot_('wed-pm') ? 'wed-pm' : '';
    };
    const people = {}, order = [];
    docs.filter(x => +x.type === 320 || +x.type === 400).forEach(x => {
      const c = x.client || {}, name = norm(c.name), phone = norm(c.phone), t = String(x.description || '') + ' ' + (x.income || []).map(i => i.description).join(' ');
      if (!name) return;
      const k = digits(phone) || name, P0 = people[k] || (order.push(k), people[k] = { name, phone, slot: '', desc: norm(x.description) });
      if (!P0.slot) P0.slot = slotOf(t); // אותו אדם יכול להופיע פעם בלי קבוצה ופעם עם קבוצה
      if (!P0.phone && phone) P0.phone = phone;
    });
    const add = [], skip = [];
    order.forEach(k => {
      const a = people[k];
      const ex = D.stu.find(s0 => s0.status !== 'removed' && ((digits(a.phone) && digits(s0.phone) === digits(a.phone)) || norm(s0.name) === a.name));
      if (ex) skip.push({ name: a.name, why: 'כבר באפליקציה (' + slotName_(ex.slot) + ')' });
      else if (!a.slot && activeSlot_((p.pick || {})[a.name])) add.push({ name: a.name, phone: a.phone, slot: p.pick[a.name] }); // טל בחר קבוצה ביד
      else if (!a.slot) skip.push({ name: a.name, why: 'לא ברור לאיזו קבוצה: ' + a.desc.slice(0, 50), unclear: true });
      else add.push({ name: a.name, phone: a.phone, slot: a.slot });
    });
    PAY_IMPORT_ = { month: m, label: monthLabel_(m), add, skip, done: false };
    if (p.apply) {
      add.forEach(a => {
        const token = randomToken_(16);
        addRow_(D, 'inv', { token, label: a.name, createdAt: Date.now(), slot: a.slot });
        addRow_(D, 'stu', { token, name: a.name.slice(0, 40), phone: a.phone.slice(0, 20), slot: a.slot, status: 'approved', since: weekStart_(0), bonus: '0', requestedAt: Date.now(), note: 'יובא מ-Morning (' + monthLabel_(m) + ')' });
      });
      PAY_IMPORT_.done = true; PAY_MSG_ = 'נוספו ' + add.length + ' תלמידים לקבוצות';
    }
  }
  else if (act === 'payMark' && r) setRow_(D, 'pay', r, p.paid ? { status: 'paid', paidAt: Date.now() } : { status: 'open', paidAt: '' });
  else if (act === 'payDelete' && r) { if (r.status === 'paid') throw new Error('אי אפשר למחוק תשלום ששולם'); delRow_(D, 'pay', r); }
}

/* ---- Morning API ---- */
function mProps_() {
  const p = PropertiesService.getScriptProperties().getProperties();
  return { id: p.MORNING_ID || '', secret: p.MORNING_SECRET || '', sandbox: p.MORNING_SANDBOX === '1', plugin: p.MORNING_PLUGIN || '', hook: p.MORNING_HOOK || '' };
}
function mBase_(mp) { return mp.sandbox ? 'https://sandbox.d.greeninvoice.co.il/api/v1' : 'https://api.greeninvoice.co.il/api/v1'; }
function mTokenClear_() { try { CacheService.getScriptCache().remove('mtok'); } catch (e) {} }
function mJson_(res) { try { return JSON.parse(res.getContentText() || '{}'); } catch (e) { return {}; } }
function mToken_() {
  const c = CacheService.getScriptCache(), hit = c.get('mtok'); if (hit) return hit;
  const mp = mProps_(); if (!mp.id || !mp.secret) throw new Error('Morning לא מחובר');
  let tok = ''; const diag = [];
  const short = r => r.getResponseCode() + ' ' + r.getContentText().replace(/\s+/g, ' ').slice(0, 160);
  // הדרך החדשה של Morning (JSON ואז טופס), ואם לא עובדת – הדרך הוותיקה של חשבונית ירוקה
  const idp = mp.sandbox ? 'https://api.sandbox.morning.dev/idp/v1/oauth/token' : 'https://api.morning.co/idp/v1/oauth/token';
  const tries = [
    () => UrlFetchApp.fetch(idp, { method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify({ grant_type: 'client_credentials', client_id: mp.id, client_secret: mp.secret }) }),
    () => UrlFetchApp.fetch(idp, { method: 'post', muteHttpExceptions: true, payload: { grant_type: 'client_credentials', client_id: mp.id, client_secret: mp.secret } }),
    () => UrlFetchApp.fetch(mBase_(mp) + '/account/token', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, payload: JSON.stringify({ id: mp.id, secret: mp.secret }) }),
  ];
  for (let i = 0; i < tries.length && !tok; i++) {
    try {
      const r = tries[i](), d = mJson_(r);
      tok = (r.getResponseCode() < 300 && (d.accessToken || d.access_token || d.token)) || (r.getResponseCode() < 300 && (r.getHeaders() || {})['X-Authorization-Bearer']) || '';
      if (!tok) diag.push((i + 1) + ': ' + short(r));
    } catch (e) { diag.push((i + 1) + ': ' + String(e).slice(0, 120)); }
  }
  if (!tok) {
    console.log('morning token failed (' + (mp.sandbox ? 'sandbox' : 'production') + ', id length ' + mp.id.length + ', secret length ' + mp.secret.length + '): ' + diag.join(' | '));
    throw new Error('Morning לא קיבל את המפתח. לבדוק שה-ID וה-Secret לא הוחלפו ביניהם' + (mp.sandbox ? ', ושזה באמת מפתח של חשבון ניסיון' : ', ושזה מפתח של החשבון האמיתי (לא Sandbox)') + '. פרטים: ' + diag.join(' | ').slice(0, 300));
  }
  c.put('mtok', tok, 20 * 60);
  return tok;
}
function mFetch_(method, path, body, retry) {
  const mp = mProps_();
  const o = { method, muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + mToken_() } };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  const r = UrlFetchApp.fetch(mBase_(mp) + path, o), code = r.getResponseCode(), d = mJson_(r);
  if (code === 401 && !retry) { mTokenClear_(); return mFetch_(method, path, body, true); }
  if (code >= 300 || d.success === false || (d.errorCode && +d.errorCode !== 0)) {
    console.log('morning ' + method + ' ' + path + ' → ' + code + ' ' + r.getContentText().slice(0, 500));
    throw new Error('Morning: ' + (d.errorMessage || d.message || 'שגיאה ' + code));
  }
  return d;
}
/** מזהה הסליקה המחוברת ב-Morning (נשמר אחרי הפעם הראשונה). */
function mPlugin_() {
  const mp = mProps_(); if (mp.plugin) return mp.plugin;
  const d = mFetch_('get', '/documents/info?type=320'), pl = (d.paymentPlugins || [])[0];
  if (!pl || !pl.id) throw new Error('המפתח עובד, אבל לא נמצאה סליקה מחוברת ב-Morning. צריך לחבר סליקה (אשראי) בחשבון Morning');
  PropertiesService.getScriptProperties().setProperty('MORNING_PLUGIN', pl.id);
  return pl.id;
}
function mHook_() {
  const mp = mProps_(); if (mp.hook) return mp.hook;
  const h = randomToken_(24); PropertiesService.getScriptProperties().setProperty('MORNING_HOOK', h); return h;
}
/** יוצר ב-Morning דף תשלום לתלמיד/ה. מחזיר את הקישור. */
function mCreateLink_(D, m, st, n, price, payId) {
  const url = ScriptApp.getService().getUrl(), label = monthLabel_(m);
  const dates = monthLessons_(D, m, st.slot).filter(l => !l.cancelled && st.since <= l.date).map(l => fmtD_(l.date)).join(', ');
  const body = {
    description: 'שיעורי קרמיקה – ' + label, type: 320, lang: 'he', currency: 'ILS', vatType: 1,
    amount: n * price, maxPayments: 1, pluginId: mPlugin_(), group: 100,
    client: { name: st.name, phone: st.phone || undefined },
    income: [{ description: 'שיעור קרמיקה – ' + slotName_(st.slot) + ' – ' + label, quantity: n, price, currency: 'ILS', vatType: 1 }],
    remarks: n + ' שיעורים' + (dates ? ': ' + dates : ''), custom: payId,
  };
  if (url) body.notifyUrl = url + '?pay=' + mHook_();
  const d = mFetch_('post', '/payments/form', body);
  if (!d.url) throw new Error('Morning לא החזיר קישור');
  return d.url;
}
/** קישור תשלום קבוע ב-Morning (כמו "קישור לתשלום" באתר): כמה אנשים יכולים לשלם בו. מחזיר { id, url }. */
function mCreateGroupLink_(desc, price, company) {
  // Morning דורש סוג מסמך (320 = חשבונית מס/קבלה, כמו כל המסמכים בחשבון) ותוסף סליקה (אשראי, סוג 12200).
  // לא ידוע בדיוק באיזו צורה הוא מצפה לשדות האלה, אז מנסים כמה צורות בסדר, ועוברות הלאה רק על שגיאות של סוג מסמך/תוסף.
  let full = null; try { full = (mFetch_('get', '/documents/info?type=320').paymentPlugins || [])[0] || null; } catch (e) { console.log('documents/info failed: ' + e.message); }
  const pid = full ? full.id : '';
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const mk = v => {
    const data = { description: desc, documentType: 320, documentVatType: 0, notify: true, addClient: false, maxPayments: 1, maxQuantity: 1, themeId: 1002,
      openAmount: false, showSearchEngines: false, enablePredefinedPaymentAmounts: false, predefinedPaymentAmounts: [], requireTaxId: !!company };
    if (v.date) data.date = today;
    if (v.plugins === 'none') data.plugins = [];
    else if (v.plugins === 'full' && full) data.plugins = [full];
    else if (v.plugins === 'typed' && pid) data.plugins = [{ id: pid, type: 12200 }];
    else if (v.plugins === 'idonly' && pid) data.plugins = [{ id: pid }];
    const body = { type: 0, price, currency: 'ILS', description: desc, themeId: 1002, active: true, showSearchEngines: false, documentType: 320, data };
    if (v.date) body.date = today;
    if (v.top === 'plugins' && full) body.plugins = [full];
    return body;
  };
  // ניסיון אחרון: תאריך הפקה (date) + אובייקט התוסף המלא כפי ש-Morning מחזיר אותו, בכמה מקומות.
  const tries = [{ date: 1, plugins: 'full' }, { date: 1, plugins: 'none' }, { date: 1, plugins: 'typed' }, { date: 1, plugins: 'none', top: 'plugins' }, { plugins: 'full' }, { plugins: 'none', top: 'plugins' }];
  let d = null, err = null;
  for (let i = 0; i < tries.length && !d; i++) {
    try { d = mFetch_('post', '/payments/links', mk(tries[i])); }
    catch (e) { err = e; const m = String(e.message || e); if (m.indexOf('סוג מסמך') < 0 && m.indexOf('תוסף') < 0) throw e; console.log('payments/links variant ' + i + ' rejected: ' + m); }
  }
  if (!d) throw err;
  const url = d.shortUrl || (d.data || {}).shortUrl || d.url;
  if (!url) { console.log('payments/links response: ' + JSON.stringify(d).slice(0, 800)); throw new Error('Morning לא החזיר קישור'); }
  return { id: d.id || '', url };
}
/** Morning שולח לכאן הודעה אחרי תשלום (notifyUrl). מסמנים את התשלום כ"שולם". */
function doPost(e) {
  const out = s => ContentService.createTextOutput(s);
  try {
    const P = Object.assign({}, (e && e.parameter) || {});
    if (e && e.postData && /json/.test(e.postData.type || '')) { try { Object.assign(P, JSON.parse(e.postData.contents)); } catch (x) {} }
    const hook = mProps_().hook;
    if (!hook || clean_(P.pay) !== hook) return out('no');
    const ref = clean_(P.external_data || P.custom || P.externalData);
    console.log('morning notify: ref=' + ref + ' doc=' + (P.id || '') + ' keys=' + Object.keys(P).join(','));
    if (P.id) { try { mFetch_('get', '/documents/' + encodeURIComponent(P.id)); } catch (x) { console.log('notify doc check failed: ' + x); return out('bad doc'); } }
    withLock_(() => {
      const D = load_(true), r = D.pay.find(x => x.id === ref);
      if (!r || r.status === 'paid') return;
      setRow_(D, 'pay', r, { status: 'paid', paidAt: Date.now(), docId: String(P.id || '').slice(0, 64) });
      saveCache_(D);
      notify_(D, 'תשלום התקבל: ' + r.name, r.name + ' שילם/ה ' + num_(r.amount) + ' ₪ על ' + r.lessons + ' שיעורים ב' + monthLabel_(r.month) + '.', 'לתשלומים');
    });
    return out('ok');
  } catch (err) { console.log('doPost failed: ' + err); return out('error'); }
}
/** להריץ פעם אחת מהעורך אחרי העדכון, כדי לאשר ל-Google שהאפליקציה פונה ל-Morning. */
function authorize() { UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true }); return 'ok'; }
