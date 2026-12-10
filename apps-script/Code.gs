/**
 * 知識王閱讀思維訓練室｜雲端進度後端（Google Apps Script）
 * 部署：擴充功能 → Apps Script → 貼上本檔 → 改第 8 行密碼
 *      → 部署 → 新增部署作業 → 網頁應用程式（執行身分：我；存取：所有人）
 */

// ★ 教師密碼：請改成 10 字以上、英數混合（維持 change-me 時一律無法登入）
const PASSWORD = 'change-me';

// 第一冊 key＝班級|座號；第二～六冊 key＝#書籍代碼|班級|座號（同一個工作表，互不覆蓋）
const DATA_SHEET = '雲端進度';
const VIEW_SHEET = '老師看';
const CHUNK = 45000, MAX_CHUNKS = 40, FIRST = 7; // 第 7 欄起放 JSON 分段

function doGet() { return out({ ok: true, app: 'pw1', note: '這是後端網址，請把它填進 config.js' }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'bad json' }); }
  const fn = ACT[b.action];
  if (!fn) return out({ ok: false, error: 'unknown action' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return out(fn(b)); }
  catch (err) { return out({ ok: false, error: String(err) }); }
  finally { lock.releaseLock(); }
}

const ACT = {
  // 學生進入：讀取這個班級座號的進度；姓名不符時不給看
  load(b) {
    const id = ident(b); if (id.error) return id;
    const sh = sheet(), row = findRow(sh, id.key);
    if (!row) return { ok: true, v: 2, data: null };
    if (rowName(sh, row) !== id.name) return { ok: false, v: 2, error: 'name' };
    return { ok: true, v: 2, data: readData(sh, row) };
  },

  // 自動存檔：姓名要相符；雲端版本比較新時不覆蓋，回傳雲端版本
  save(b) {
    const id = ident(b); if (id.error) return id;
    const d = b.data || {};
    if (d.name !== id.name || String(d.cls) !== id.cls || String(d.seat) !== id.seat) return { ok: false, v: 2, error: 'mismatch' };
    if (id.book && d.book !== id.book) return { ok: false, v: 2, error: 'mismatch' };
    const sh = sheet();
    let row = findRow(sh, id.key);
    if (row) {
      if (rowName(sh, row) !== id.name) return { ok: false, v: 2, error: 'name' };
      const storedUpd = Number(sh.getRange(row, 5).getValue()) || 0;
      if (storedUpd > (Number(d.upd) || 0)) return { ok: false, v: 2, stale: true, data: readData(sh, row) };
    } else {
      row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 4).setValues([[safe(id.key), safe(id.cls), Number(id.seat), safe(id.name)]]);
    }
    writeData(sh, row, d);
    if (!id.book) updateView(id, d);
    return { ok: true, v: 2, upd: d.upd };
  },

  // 老師：讀取全部學生
  tlist(b) {
    const t = tauth(b); if (t) return t;
    const sh = sheet(), last = sh.getLastRow(), list = [];
    for (let r = 2; r <= last; r++) {
      const key = unsafe(sh.getRange(r, 1).getValue());
      if (key && key.charAt(0) !== '#') list.push({ key: key, data: readData(sh, r) });  // 只回傳第一冊
    }
    return { ok: true, students: list };
  },

  // 老師：刪除一位學生的紀錄（打錯座號、冒名、測試）
  tdelete(b) {
    const t = tauth(b); if (t) return t;
    const key = String(b.key || '');
    const sh = sheet(), row = findRow(sh, key);
    if (row) sh.deleteRow(row);
    const v = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VIEW_SHEET);
    if (v) { const r2 = findRow(v, key); if (r2) v.deleteRow(r2); }
    return { ok: true };
  }
};

/* ---------- 工具 ---------- */
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function now() { return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm'); }
function safe(s) { s = String(s == null ? '' : s); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function unsafe(s) { return String(s == null ? '' : s).replace(/^'/, ''); }
function ident(b) {
  const cls = String(b.cls || '').trim(), seat = String(b.seat || '').trim(), name = String(b.name || '').trim();
  if (!cls || cls.length > 10) return { ok: false, error: '班級不正確' };
  if (!/^\d{1,2}$/.test(seat) || +seat < 1 || +seat > 60) return { ok: false, error: '座號要 1～60' };
  if (!name || name.length > 20) return { ok: false, error: '姓名不正確' };
  const book = String(b.book || '');
  if (book && !/^[a-z]{2}$/.test(book)) return { ok: false, error: '書籍代碼不正確' };
  // 第一冊沿用原本的 key；第二～六冊加上書籍代碼，資料互不影響
  return { cls: cls, seat: String(+seat), name: name, book: book, key: (book ? '#' + book + '|' : '') + cls + '|' + (+seat) };
}
function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(DATA_SHEET);
  if (!sh) { sh = ss.insertSheet(DATA_SHEET); sh.appendRow(['key', '班級', '座號', '姓名', 'upd', '更新時間', '資料（程式用，請勿修改）']); sh.setFrozenRows(1); }
  return sh;
}
function findRow(sh, key) {
  const last = sh.getLastRow(); if (last < 2) return 0;
  const v = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (unsafe(v[i][0]) === key) return i + 2;
  return 0;
}
function rowName(sh, row) { return unsafe(sh.getRange(row, 4).getValue()); }
function writeData(sh, row, d) {
  const json = JSON.stringify(d), parts = [];
  for (let i = 0; i < json.length; i += CHUNK) parts.push('~' + json.slice(i, i + CHUNK));
  if (parts.length > MAX_CHUNKS) throw new Error('資料太大');
  const width = Math.max(parts.length, sh.getLastColumn() - FIRST + 1, 1);
  const rowVals = parts.concat(new Array(width - parts.length).fill(''));
  sh.getRange(row, 5, 1, 2).setValues([[Number(d.upd) || Date.now(), now()]]);
  sh.getRange(row, FIRST, 1, width).setValues([rowVals]);
}
function readData(sh, row) {
  const last = sh.getLastColumn(); if (last < FIRST) return null;
  const v = sh.getRange(row, FIRST, 1, last - FIRST + 1).getValues()[0];
  const json = v.filter(String).map(function (x) { return String(x).replace(/^~/, ''); }).join('');
  if (!json) return null;
  try { return JSON.parse(json); } catch (e) { return null; }
}
function updateView(id, d) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(VIEW_SHEET);
  const head = ['key', '班級', '座號', '姓名', '最後更新', '完成站數', '1 故事理解', '2 人物分析', '3 思想探索', '4 生活情境', '5 閱讀轉化', '6 閱讀成果', '時間線事件數', '核心思想', '心得字數'];
  if (!sh) { sh = ss.insertSheet(VIEW_SHEET); sh.appendRow(head); sh.setFrozenRows(1); }
  const done = d.done || {};
  const t = function (k) { return done[k] ? Utilities.formatDate(new Date(done[k]), 'Asia/Taipei', 'MM/dd HH:mm') : ''; };
  const vals = [safe(id.key), safe(id.cls), Number(id.seat), safe(id.name), now(), Object.keys(done).length, t(1), t(2), t(3), t(4), t(5), t(6),
    ((d.s1 || {}).events || []).length, safe(String((d.s3 || {}).core || '').slice(0, 200)),
    String((d.s6 || {}).whole || '').replace(/\s/g, '').length];
  const row = findRow(sh, id.key) || sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, vals.length).setValues([vals]);
}
function locked(key) { return Number(CacheService.getScriptCache().get('f:' + key) || 0) >= 5; }
function fail(key) { const c = CacheService.getScriptCache(); c.put('f:' + key, String(Number(c.get('f:' + key) || 0) + 1), 600); }
function tauth(b) {
  if (locked('teacher')) return { ok: false, error: 'locked' };
  if (PASSWORD === 'change-me' || String(b.password || '') !== PASSWORD) { fail('teacher'); return { ok: false, error: 'password' }; }
  CacheService.getScriptCache().remove('f:teacher');
  return null;
}
