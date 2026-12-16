/**
 * 圖書館座位預約 —— 後端（Google 試算表 + Apps Script）
 *
 * 使用方式請看同資料夾的「設定教學.md」。
 * 試算表會有 4 個分頁（執行一次 setup() 會自動建立）：
 *   預約   ：所有預約紀錄（老師看名單就看這裡）
 *   自習日 ：哪幾天開放自習（名稱、開始日期、結束日期）——老師可以直接改
 *   休館日 ：自習日期間內臨時休館的日子（例如國定假日）
 *   名單   ：（選用）全校學生的學號＋姓名。有填的話，只有名單內的人能預約
 */

const TZ = 'Asia/Taipei';
const OPEN = '17:50', CLOSE = '20:30', STEP = 10;      // 可預約時間區間，每 10 分鐘一格
const SEAT_PREFIXES = 'ABCDEF', SEATS_PER_TABLE = 10;   // A01–F10，共 60 席
const SHEET_BOOK = '預約', SHEET_PERIOD = '自習日', SHEET_CLOSED = '休館日', SHEET_ROSTER = '名單';
const HEAD = ['登記時間', '日期', '開始', '結束', '座位', '班級', '學號', '姓名', '狀態', '取消時間', '取消碼'];
const C = {at: 0, date: 1, start: 2, end: 3, seat: 4, cls: 5, sid: 6, name: 7, status: 8, cancelAt: 9, code: 10};
const BOOK_DEADLINE = '17:00';                           // 預約截止：該自習日的「前一天」這個時間之後就不能預約
const CANCEL_DEADLINE = '23:59';                         // 取消截止：該自習日的「前一天」這個時間之後學生就不能自己取消
const MAX_CANCEL_FAILS = 5, FAIL_WINDOW_SEC = 600;   // 取消碼連續輸錯 5 次，鎖定 10 分鐘
const OK = '有效', CANCELLED = '已取消';

// ---------- 第一次使用：執行一次這個函式 ----------
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const book = sheet_(ss, SHEET_BOOK);
  book.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#d9f2e6');
  book.getRange(2, 1, 2000, HEAD.length).setNumberFormat('@');          // 全部當純文字，避免日期、時間被自動轉換
  book.setFrozenRows(1);

  const per = sheet_(ss, SHEET_PERIOD);
  if (per.getLastRow() < 1) {
    per.getRange(1, 1, 1, 3).setValues([['名稱', '開始日期', '結束日期']]).setFontWeight('bold').setBackground('#ffe4ec');
    per.getRange(2, 1, 200, 3).setNumberFormat('@');
    per.getRange(2, 1, 2, 3).setValues([
      ['自習日 1/11–1/14', '2027-01-11', '2027-01-14'],
      ['自習日 1/18–1/19', '2027-01-18', '2027-01-19'],
    ]);
    per.getRange(1, 5).setValue('← 日期格式：2027-01-11。新增一列就是多一段自習日；只開放週一～週五。');
  }
  const cl = sheet_(ss, SHEET_CLOSED);
  if (cl.getLastRow() < 1) {
    cl.getRange(1, 1, 1, 2).setValues([['日期', '說明']]).setFontWeight('bold').setBackground('#ffe4ec');
    cl.getRange(2, 1, 200, 2).setNumberFormat('@');
    cl.getRange(1, 4).setValue('← 自習日期間內要臨時休館的日子（例如國定假日），日期格式：2027-01-13');
  }
  const ro = sheet_(ss, SHEET_ROSTER);
  if (ro.getLastRow() < 1) {
    ro.getRange(1, 1, 1, 2).setValues([['學號', '姓名']]).setFontWeight('bold').setBackground('#e6e0fb');
    ro.getRange(2, 1, 3000, 2).setNumberFormat('@');
    ro.getRange(1, 4).setValue('← 選用：貼上全校學號＋姓名。這一頁有資料時，只有名單內的人能預約；留空＝不檢查。');
  }
}
function sheet_(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }

// ---------- 網頁進入點 ----------
function doGet(e) { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out_({ok: false, error: '資料格式錯誤'}); }
  return handle_(p);
}
function ensureSetup_() {           // 分頁不存在就自動建立（不必手動執行 setup）
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) fail_('這個 Apps Script 沒有綁定試算表：請從試算表的「擴充功能 → Apps Script」開啟並貼上程式');
  if ([SHEET_BOOK, SHEET_PERIOD, SHEET_CLOSED, SHEET_ROSTER].some(n => !ss.getSheetByName(n))) setup();
}
function status_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return {ok: true, service: '圖書館座位預約後端運作中', version: 'v5-取消截止', file: ss.getName(), tabs: ss.getSheets().map(x => x.getName()), periods: periods_().length, bookDeadline: '前一天 ' + BOOK_DEADLINE, cancelDeadline: '前一天 ' + CANCEL_DEADLINE};
}
function handle_(p) {
  try {
    ensureSetup_();
    switch (p.action) {
      case undefined: case '': case 'status': return out_(status_());
      case 'config': return out_(config_());
      case 'list':   return out_(list_(p));
      case 'book':   return out_(book_(p));
      case 'mine':   return out_(mine_(p));
      case 'cancel': return out_(cancel_(p));
      default: return out_({ok: false, error: '未知的操作'});
    }
  } catch (err) {
    return out_({ok: false, error: (err && err.userMessage) || '系統忙碌或發生錯誤，請稍後再試'});
  }
}
function out_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function fail_(msg) { const e = new Error(msg); e.userMessage = msg; throw e; }

// ---------- 小工具 ----------
const toMin_ = t => { const a = String(t).split(':'); return Number(a[0]) * 60 + Number(a[1]); };
const mask_ = n => n.length <= 1 ? n : n[0] + '○'.repeat(Math.max(1, n.length - 2)) + (n.length > 2 ? n[n.length - 1] : '');
const overlap_ = (a, b) => toMin_(a.start) < toMin_(b.end) && toMin_(b.start) < toMin_(a.end);
function txt_(v, fmt) {            // 儲存格內容轉文字（萬一被轉成日期／時間也能處理）
  if (v instanceof Date) return Utilities.formatDate(v, TZ, fmt);
  return String(v == null ? '' : v).trim();
}
function weekday_(dateStr) { const a = dateStr.split('-').map(Number); return new Date(Date.UTC(a[0], a[1] - 1, a[2])).getUTCDay(); }
function prevDay_(dateStr) {       // 前一天（日曆上的前一天，例如週一的前一天是週日）
  const a = dateStr.split('-').map(Number);
  return Utilities.formatDate(new Date(Date.UTC(a[0], a[1] - 1, a[2] - 1, 12)), 'UTC', 'yyyy-MM-dd');
}
function deadlinePassed_(dateStr) {
  const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  return now >= prevDay_(dateStr) + ' ' + BOOK_DEADLINE;
}
function cancelClosed_(dateStr) {
  const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  return now > prevDay_(dateStr) + ' ' + CANCEL_DEADLINE;
}
function validSeat_(id) {
  const m = /^([A-Z])(\d{2})$/.exec(id);
  return !!m && SEAT_PREFIXES.indexOf(m[1]) >= 0 && Number(m[2]) >= 1 && Number(m[2]) <= SEATS_PER_TABLE;
}
const SAFE_TEXT = /^[^<>&"'`=\\\u0000-\u001f]{1,20}$/;      // 班級、學號、姓名：1–20 字，不含特殊符號

// ---------- 讀取設定 ----------
function readRows_(name, cols, fmts) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues()
    .map(r => r.map((v, i) => txt_(v, fmts[i])));
}
function normDate_(v) {            // 接受 2027-01-11、2027/1/11、2027年1月11日 等寫法，統一成 2027-01-11
  const t = String(v == null ? '' : v).replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
  const m = /(\d{4})\D+(\d{1,2})\D+(\d{1,2})/.exec(t);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
function periods_() {
  return readRows_(SHEET_PERIOD, 3, ['@', 'yyyy-MM-dd', 'yyyy-MM-dd'])
    .map(r => ({name: r[0], from: normDate_(r[1]), to: normDate_(r[2])}))
    .filter(p => p.from && p.to)
    .map(p => ({name: p.name || (p.from + ' ～ ' + p.to), from: p.from, to: p.to}));
}
function closed_() {
  return readRows_(SHEET_CLOSED, 1, ['yyyy-MM-dd']).map(r => normDate_(r[0])).filter(v => v);
}
function config_() {
  const res = {ok: true, periods: periods_(), closed: closed_(), open: OPEN, close: CLOSE};
  if (!res.periods.length) {       // 讀不到自習日時，附上檢查資訊，方便找原因
    const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(SHEET_PERIOD);
    res.debug = {file: ss.getName(), tabs: ss.getSheets().map(x => x.getName()),
                 periodRows: sh ? Math.max(0, sh.getLastRow() - 1) : -1};
  }
  return res;
}
function isOpenDate_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return false;
  const w = weekday_(date);
  if (w === 0 || w === 6) return false;
  if (closed_().indexOf(date) >= 0) return false;
  return periods_().some(p => date >= p.from && date <= p.to);
}

// ---------- 預約資料 ----------
function bookings_() {                       // 全部紀錄（含已取消），附上所在列號
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_BOOK);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues().map((r, i) => ({
    row: i + 2, at: txt_(r[C.at], 'yyyy-MM-dd HH:mm:ss'), date: txt_(r[C.date], 'yyyy-MM-dd'),
    start: txt_(r[C.start], 'HH:mm'), end: txt_(r[C.end], 'HH:mm'), seat: txt_(r[C.seat], '@'),
    cls: txt_(r[C.cls], '@'), sid: txt_(r[C.sid], '@'), name: txt_(r[C.name], '@'), status: txt_(r[C.status], '@'), code: txt_(r[C.code], '@'),
  })).filter(b => b.date);
}
const active_ = list => list.filter(b => b.status === OK);
const mine_flag_ = (b, sid, name) => !!sid && !!name && b.sid === sid && b.name === name;

// 看某一天的預約（只回傳公開資訊：座位、時間、班級、遮罩後的姓名；不回傳學號）
function list_(p) {
  const date = String(p.date || '');
  const sid = String(p.sid || '').trim(), name = String(p.name || '').trim();
  const rows = active_(bookings_()).filter(b => b.date === date)
    .map(b => ({seat: b.seat, start: b.start, end: b.end, cls: b.cls, name: mask_(b.name), mine: mine_flag_(b, sid, name)}));
  return {ok: true, bookings: rows};
}
function mine_(p) {
  const sid = String(p.sid || '').trim(), name = String(p.name || '').trim();
  if (!sid || !name) fail_('請輸入學號和姓名');
  const rows = active_(bookings_()).filter(b => mine_flag_(b, sid, name))
    .sort((a, b) => (a.date + a.start).localeCompare(b.date + b.start))
    .map(b => ({date: b.date, start: b.start, end: b.end, seat: b.seat, cls: b.cls}));
  return {ok: true, bookings: rows};
}

function book_(p) {
  const cls = String(p.cls || '').trim(), sid = String(p.sid || '').trim(), name = String(p.name || '').trim();
  const date = String(p.date || ''), start = String(p.start || ''), end = String(p.end || ''), seat = String(p.seat || '');
  if (!SAFE_TEXT.test(cls) || !SAFE_TEXT.test(sid) || !SAFE_TEXT.test(name)) fail_('班級、學號、姓名請填 1–20 個字，且不要有特殊符號');
  if (!validSeat_(seat)) fail_('座位編號不正確');
  if (!isOpenDate_(date)) fail_('這一天不開放預約（只有自習日的週一～週五可以預約）');
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), nowMin = toMin_(Utilities.formatDate(new Date(), TZ, 'HH:mm'));
  if (date < today) fail_('不能預約已經過去的日子');
  if (date === today && nowMin >= toMin_(CLOSE)) fail_('今天的開放時間已經結束');
  if (deadlinePassed_(date)) fail_('這一天的預約已經截止（前一天 ' + BOOK_DEADLINE + ' 截止），如需協助請洽圖書館老師');
  if (!/^\d{2}:\d{2}$/.test(start) || !/^\d{2}:\d{2}$/.test(end)) fail_('時間格式不正確');
  const s = toMin_(start), e = toMin_(end), o = toMin_(OPEN), c = toMin_(CLOSE);
  if (s < o || e > c) fail_('預約時間只能在 ' + OPEN + '–' + CLOSE + ' 之間');
  if (e <= s) fail_('結束時間要晚於開始時間');
  if ((s - o) % STEP !== 0 || (e - o) % STEP !== 0) fail_('時間請以 10 分鐘為單位');

  const roster = readRows_(SHEET_ROSTER, 2, ['@', '@']).filter(r => r[0]);
  if (roster.length && !roster.some(r => r[0] === sid && r[1] === name)) fail_('名單中找不到這組學號與姓名，請確認是否填寫正確');

  let result;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) fail_('現在預約的人很多，請再按一次確認預約');
  try {
    const all = bookings_();
    const nb = {start: start, end: end};
    if (all.some(b => b.sid === sid && b.name !== name)) fail_('這個學號已登記為其他姓名，請確認學號與姓名是否正確');
    const day = active_(all).filter(b => b.date === date);
    if (day.some(b => b.seat === seat && overlap_(b, nb))) fail_(seat + ' 在這段時間已被預約，請換一個時間或座位');
    const dup = day.find(b => b.sid === sid && overlap_(b, nb));
    if (dup) fail_('你在這段時間已預約了 ' + dup.seat + '（' + dup.start + '–' + dup.end + '），請先取消再預約');
    const at = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_BOOK);
    const row = sh.getLastRow() + 1;
    const code = ('000' + Math.floor(Math.random() * 10000)).slice(-4);       // 4 位數取消碼，只在預約成功時告訴學生一次
    const hc = sh.getRange(1, C.code + 1);
    if (!hc.getValue()) hc.setValue('取消碼').setFontWeight('bold').setBackground('#d9f2e6');      // 舊試算表補上表頭
    sh.getRange(row, 1, 1, HEAD.length).setNumberFormat('@').setValues([[at, date, start, end, seat, cls, sid, name, OK, '', code]]);
    SpreadsheetApp.flush();
    result = {ok: true, code: code};
  } finally { lock.releaseLock(); }
  return result;
}

function cancel_(p) {
  const sid = String(p.sid || '').trim(), name = String(p.name || '').trim(), code = String(p.code || '').trim();
  const date = String(p.date || ''), start = String(p.start || ''), seat = String(p.seat || '');
  if (!sid || !name) fail_('請輸入學號和姓名');
  if (!/^\d{4}$/.test(code)) fail_('請輸入 4 位數的取消碼');
  if (/^\d{4}-\d{2}-\d{2}$/.test(date) && cancelClosed_(date)) fail_('這一天的取消已經截止（前一天 ' + CANCEL_DEADLINE + ' 截止），如需取消請洽圖書館老師');
  const cache = CacheService.getScriptCache(), key = 'cancelfail_' + sid;
  const fails = Number(cache.get(key) || 0);
  if (fails >= MAX_CANCEL_FAILS) fail_('輸入錯誤太多次，請 10 分鐘後再試，或洽圖書館老師協助取消');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) fail_('現在系統忙碌，請再按一次');
  try {
    const b = active_(bookings_()).find(x => x.date === date && x.start === start && x.seat === seat && mine_flag_(x, sid, name));
    if (!b || !b.code || b.code !== code) {
      cache.put(key, String(fails + 1), FAIL_WINDOW_SEC);
      fail_(b && !b.code ? '這筆預約沒有取消碼，請洽圖書館老師協助取消' : '學號、姓名或取消碼不正確，或這筆預約已經取消');
    }
    cache.remove(key);
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_BOOK);
    sh.getRange(b.row, C.status + 1, 1, 2).setValues([[CANCELLED, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')]]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return {ok: true};
}
