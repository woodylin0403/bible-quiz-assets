/**
 * 聖誕節 報到・神蹟／願望牆・抽獎 —— Google Apps Script 後端
 *
 * 資料都存在這份 Google 試算表的三個工作表：
 *   參加者   ：姓名 | 報到時間 | 分享內容 | 臨時加入 | 類型（神蹟／願望） | 不抽獎（同工打 v，不會被抽到）
 *   禮物     ：禮物 | 數量 | 提供者 | 現場新增
 *   中獎紀錄 ：時間 | 姓名 | 禮物 | 批次 | 參加者列 | 禮物列 | ID
 *
 * 網址用法（部署成「網頁應用程式」之後）：
 *   .../exec              報到頁（QR Code 指向這裡）
 *   .../exec?page=screen  投影幕：神蹟／願望牆 + 抽獎
 *   .../exec?page=admin   管理後台
 *   .../exec?page=qr      可列印的 QR Code 海報
 */

// 選填：如果你另外做了短網址，填在這裡，QR Code 就會用它。留空則用本程式的網址。
const CHECKIN_URL = '';

// 選填：自訂抽獎音樂與歡呼音效（必須是 https:// 開頭、可以直接播放的 mp3 網址）。
// 留空就使用網頁內建的合成音樂（懸疑鼓聲＋雪橇鈴、號角、歡呼、掌聲），不需要任何檔案。
const RAFFLE_MUSIC_URL = '';
const CHEER_SOUND_URL = '';

const SHEET_PEOPLE = '參加者';
const SHEET_GIFTS = '禮物';
const SHEET_WINNERS = '中獎紀錄';
const SHEET_ROLES = '身分';   // 選填：姓名 | 身分（基督徒／新朋友／慕道友…），用來做出席統計

const HEADERS = {};
HEADERS[SHEET_PEOPLE] = ['姓名', '報到時間', '分享內容', '臨時加入', '類型', '不抽獎'];
// 舊版的欄位名稱，執行 setup() 時會自動改成新的
const OLD_HEADERS = { '聖誕祝福': '分享內容', '祝福對象': '類型' };
HEADERS[SHEET_GIFTS] = ['禮物', '數量', '提供者', '現場新增'];
HEADERS[SHEET_WINNERS] = ['時間', '姓名', '禮物', '批次', '參加者列', '禮物列', 'ID'];
HEADERS[SHEET_ROLES] = ['姓名', '身分'];

function doGet() {
  ensureSetup_();
  // 把網址直接放進網頁裡，手機打開時就少一次往返（人多時差很多）
  const app = ScriptApp.getService().getUrl();
  const boot = { app: app, checkin: CHECKIN_URL || app, sheet: SpreadsheetApp.getActive().getUrl(), music: RAFFLE_MUSIC_URL, cheer: CHEER_SOUND_URL };
  const html = HtmlService.createHtmlOutputFromFile('Index').getContent()
    .replace('/*__BOOT__*/', function () { return 'window.__BOOT=' + JSON.stringify(boot).replace(/</g, '\\u003c') + ';'; });
  return HtmlService.createHtmlOutput(html)
    .setTitle('聖誕節・報到與抽獎')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 第一次請在編輯器手動執行一次（會要求授權），建立三個工作表。 */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      const h = HEADERS[name];
      sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#f6e3c8');
      sh.setFrozenRows(1);
      if (name === SHEET_PEOPLE) { sh.getRange('A:A').setNumberFormat('@'); sh.getRange('C:C').setNumberFormat('@'); sh.getRange('E:E').setNumberFormat('@'); sh.setColumnWidth(3, 420); }
      if (name === SHEET_GIFTS) { sh.getRange('A:A').setNumberFormat('@'); sh.getRange('C:C').setNumberFormat('@'); sh.setColumnWidth(1, 220); }
    } else {
      // 舊的工作表：補上新增的欄位標題（例如「不抽獎」），不動到資料
      const h = HEADERS[name];
      const cur = sh.getRange(1, 1, 1, h.length).getValues()[0];
      h.forEach(function (t, i) { const c = str_(cur[i]); if (!c || OLD_HEADERS[c] === t) sh.getRange(1, i + 1).setValue(t).setFontWeight('bold').setBackground('#f6e3c8'); });
    }
  });
  if (!PropertiesService.getScriptProperties().getProperty('v')) bump_();
}

/** 每 6 小時最多檢查一次工作表，不必每個人打開網頁都檢查。 */
function ensureSetup_() {
  const c = CacheService.getScriptCache();
  if (c.get('setup-ok')) return;
  setup();
  c.put('setup-ok', '1', 21600);
}

/** 有人直接改試算表時，讓投影幕知道要更新。 */
function onEdit() {
  try { bump_(); } catch (e) { /* 簡易觸發條件可能沒有權限，沒關係：投影幕每 30 秒也會整體重新整理 */ }
}

// ---------------------------------------------------------------- 小工具
function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }
function rows_(name) {
  const sh = sheet_(name);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEADERS[name].length).getValues();
}
function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function ms_(d) { if (d instanceof Date) return d.getTime(); if (!d) return 0; const t = new Date(d).getTime(); return isNaN(t) ? 1 : t; }
function yes_(v) { const s = str_(v).toLowerCase(); return s !== '' && s !== '否' && s !== 'false' && s !== 'no'; }
function clean_(s, max) { return str_(s).replace(/\s+/g, ' ').slice(0, max); }
/** 避免有人輸入 =公式 被試算表執行 */
function safe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
function getVersion_() { return Number(PropertiesService.getScriptProperties().getProperty('v') || 0); }
function bump_() { PropertiesService.getScriptProperties().setProperty('v', String(Date.now())); }
function shuffle_(a) { for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; } return a; }
function uid_() { return Utilities.getUuid().slice(0, 8); }

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const r = fn();
    SpreadsheetApp.flush();
    bump_();
    return r;
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- 大獎（紅包）設定
// mode: 'tease' = 只在螢幕顯示抽中機率，實際上不在獎池（第 1、2 次）
//       'pool'  = 放進一般獎池，可以被抽到（第 3 次）
//       'off'   = 不顯示
const JACKPOT_GIFT_ID = 1;   // 試算表第 1 列是標題，不會和真的禮物撞號
const JACKPOT_DEFAULT = { mode: 'tease', name: '🧧 $500 大紅包', base: 10, step: 1 };
function jackpot_() {
  let c = {};
  try { c = JSON.parse(PropertiesService.getScriptProperties().getProperty('jackpot') || '{}') || {}; } catch (e) { c = {}; }
  const o = {};
  Object.keys(JACKPOT_DEFAULT).forEach(function (k) { o[k] = c[k] === undefined || c[k] === '' ? JACKPOT_DEFAULT[k] : c[k]; });
  if (['tease', 'pool', 'off'].indexOf(o.mode) < 0) o.mode = 'tease';
  o.name = clean_(o.name, 40) || JACKPOT_DEFAULT.name;
  o.base = Math.max(0, Math.min(99, Number(o.base) || 0));
  o.step = Math.max(0, Math.min(20, Number(o.step) || 0));
  return o;
}

function readState_() {
  const roles = {};
  if (sheet_(SHEET_ROLES)) rows_(SHEET_ROLES).forEach(function (r) { const n = str_(r[0]); if (n && str_(r[1])) roles[n] = str_(r[1]); });
  const people = [];
  rows_(SHEET_PEOPLE).forEach(function (r, i) {
    const name = str_(r[0]);
    if (!name) return;
    const t = ms_(r[1]);
    people.push({ id: i + 2, name: name, checkedIn: t > 0, time: t, thanks: str_(r[2]), walkin: yes_(r[3]), to: str_(r[4]), noDraw: yes_(r[5]), role: roles[name] || '' });
  });

  const winners = [];
  rows_(SHEET_WINNERS).forEach(function (r) {
    const name = str_(r[1]);
    if (!name) return;
    winners.push({ id: str_(r[6]), time: ms_(r[0]), name: name, gift: str_(r[2]), batch: str_(r[3]), personId: Number(r[4]) || 0, giftId: Number(r[5]) || 0 });
  });

  const used = {};
  winners.forEach(function (w) { used[w.giftId] = (used[w.giftId] || 0) + 1; });
  const jp = jackpot_();
  const gifts = [];
  rows_(SHEET_GIFTS).forEach(function (r, i) {
    const name = str_(r[0]);
    if (!name || name === jp.name) return;   // 大獎只由「大獎設定」控制，試算表裡同名的列一律忽略
    const id = i + 2;
    let qty = parseInt(r[1], 10);
    if (!(qty >= 1)) qty = 1;
    gifts.push({ id: id, name: name, qty: qty, giver: str_(r[2]), onsite: yes_(r[3]), remaining: Math.max(0, qty - (used[id] || 0)) });
  });

  if (jp.mode === 'pool') gifts.push({ id: JACKPOT_GIFT_ID, name: jp.name, qty: 1, giver: '', onsite: false, jackpot: true, remaining: Math.max(0, 1 - (used[JACKPOT_GIFT_ID] || 0)) });

  return { version: getVersion_(), people: people, gifts: gifts, winners: winners, jackpot: jp };
}

function eligible_(st, excludeIds) {
  const won = {};
  st.winners.forEach(function (w) { if (w.personId) won['#' + w.personId] = 1; else won['n' + w.name] = 1; });
  (excludeIds || []).forEach(function (id) { won['#' + id] = 1; });
  return st.people.filter(function (p) { return p.checkedIn && !p.noDraw && !won['#' + p.id] && !won['n' + p.name]; });
}

function winnerRow_(w) {
  return [new Date(), safe_(w.name), safe_(w.gift), w.batch, w.personId, w.giftId, w.id];
}

// ---------------------------------------------------------------- 給網頁呼叫的 API
function apiAppUrl() {
  const app = ScriptApp.getService().getUrl();
  return { app: app, checkin: CHECKIN_URL || app, sheet: SpreadsheetApp.getActive().getUrl(), music: RAFFLE_MUSIC_URL, cheer: CHEER_SOUND_URL };
}

function apiState() { return readState_(); }

/** 版本沒變就回傳 null，省流量 */
function apiPoll(v) {
  if (v && Number(v) === getVersion_()) return null;
  return readState_();
}

/** 報到頁用的輕量名單（只讀「參加者」一張表，並快取），人多時比 apiState 快很多。 */
function apiRoster() {
  const v = getVersion_();
  const cache = CacheService.getScriptCache(), key = 'roster:' + v;
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const people = [];
  rows_(SHEET_PEOPLE).forEach(function (r, i) {
    const name = str_(r[0]);
    if (!name) return;
    const t = ms_(r[1]);
    people.push({ id: i + 2, name: name, checkedIn: t > 0, time: t, walkin: yes_(r[3]), to: str_(r[4]) });
  });
  const out = { version: v, people: people };
  try { cache.put(key, JSON.stringify(out), 60); } catch (e) { /* 太大放不進快取也沒關係 */ }
  return out;
}

/**
 * 報到。token 是手機端每次送出產生的代號：網路不穩自動重送時，不會重複報到。
 * - 從名單點名字（personId 對得上）：直接寫自己那一列，不用排隊。
 * - 臨時加入：排隊處理；同名但已經報到的是「另一個人」，會新增一列，不會蓋掉別人的分享。
 */
function apiCheckIn(personId, name, thanks, to, token) {
  name = clean_(name, 40);
  thanks = clean_(thanks, 200);
  to = clean_(to, 30);
  token = clean_(token, 40);
  if (!name) throw new Error('請輸入姓名');
  if (thanks.length < 2) throw new Error('請寫下你的分享');
  const cache = CacheService.getScriptCache();
  if (token) { const done = cache.get('ci:' + token); if (done) return JSON.parse(done); }
  personId = Number(personId) || 0;
  const sh = sheet_(SHEET_PEOPLE);
  let res = null;

  if (personId >= 2 && personId <= sh.getLastRow()) {
    const cur = sh.getRange(personId, 1, 1, 5).getValues()[0];
    if (str_(cur[0]) === name) {
      sh.getRange(personId, 2, 1, 4).setValues([[cur[1] || new Date(), safe_(thanks), cur[3], safe_(to)]]);
      SpreadsheetApp.flush();
      bump_();
      res = { id: personId, name: name, thanks: thanks, to: to };
    }
  }

  if (!res) res = withLock_(function () {
    const n = sh.getLastRow() - 1;
    const vals = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
    let row = 0;
    for (let i = 0; i < vals.length; i++) {
      if (str_(vals[i][0]) !== name) continue;
      // 從名單點進來（只是列號變了）→ 就是他本人；臨時加入 → 只認還沒報到的同名列
      if (personId || !ms_(vals[i][1])) { row = i + 2; break; }
    }
    const now = new Date();
    if (row) {
      const t = vals[row - 2][1];
      sh.getRange(row, 2, 1, 2).setValues([[t || now, safe_(thanks)]]);
      sh.getRange(row, 5).setValue(safe_(to));
    } else {
      sh.appendRow([safe_(name), now, safe_(thanks), '是', safe_(to)]);
      row = sh.getLastRow();
    }
    return { id: row, name: name, thanks: thanks, to: to };
  });

  if (token) try { cache.put('ci:' + token, JSON.stringify(res), 900); } catch (e) {}
  return res;
}

function apiAddGift(name, qty, giver) {
  name = clean_(name, 60);
  giver = clean_(giver, 40);
  qty = Math.min(99, Math.max(1, parseInt(qty, 10) || 1));
  if (!name) throw new Error('請輸入禮物名稱');
  return withLock_(function () {
    sheet_(SHEET_GIFTS).appendRow([safe_(name), qty, safe_(giver), '是']);
    return { name: name, qty: qty, giver: giver };
  });
}

/** 一次抽出 count 位。giftId = 0 表示從所有剩餘禮物中隨機分配。 */
function apiDraw(giftId, count) {
  giftId = Number(giftId) || 0;
  return withLock_(function () {
    const st = readState_();
    const pool = shuffle_(eligible_(st));
    const units = [];
    st.gifts.forEach(function (g) {
      if (!giftId || g.id === giftId) for (let k = 0; k < g.remaining; k++) units.push(g);
    });
    if (!giftId) shuffle_(units);
    const n = Math.min(Math.max(1, parseInt(count, 10) || 1), pool.length, units.length);
    const batch = uid_();
    const out = [];
    for (let i = 0; i < n; i++) {
      out.push({ id: Utilities.getUuid(), time: Date.now(), name: pool[i].name, personId: pool[i].id, gift: units[i].name, giftId: units[i].id, batch: batch });
    }
    if (out.length) {
      const sh = sheet_(SHEET_WINNERS);
      sh.getRange(sh.getLastRow() + 1, 1, out.length, 7).setValues(out.map(winnerRow_));
    }
    return { winners: out };
  });
}

function deleteWinner_(winnerId) {
  const sh = sheet_(SHEET_WINNERS);
  const vals = rows_(SHEET_WINNERS);
  for (let i = 0; i < vals.length; i++) {
    if (str_(vals[i][6]) === winnerId) {
      const w = { id: winnerId, name: str_(vals[i][1]), gift: str_(vals[i][2]), batch: str_(vals[i][3]), personId: Number(vals[i][4]) || 0, giftId: Number(vals[i][5]) || 0 };
      sh.deleteRow(i + 2);
      return w;
    }
  }
  throw new Error('找不到這筆中獎紀錄（可能已被取消）');
}

/** 中獎者不在場：取消這筆，同一份禮物立刻再抽一位（不會抽到剛剛那位）。 */
function apiRedraw(winnerId) {
  return withLock_(function () {
    const old = deleteWinner_(str_(winnerId));
    const st = readState_();
    const pool = eligible_(st, [old.personId]).filter(function (p) { return p.name !== old.name; });
    let w = null;
    if (pool.length) {
      const p = pool[Math.floor(Math.random() * pool.length)];
      w = { id: Utilities.getUuid(), time: Date.now(), name: p.name, personId: p.id, gift: old.gift, giftId: old.giftId, batch: old.batch };
      const sh = sheet_(SHEET_WINNERS);
      sh.getRange(sh.getLastRow() + 1, 1, 1, 7).setValues([winnerRow_(w)]);
    }
    return { removed: old, winner: w };
  });
}

/** 取消一筆中獎（禮物回到獎池）。 */
function apiUndoWinner(winnerId) {
  return withLock_(function () { return deleteWinner_(str_(winnerId)); });
}

/** 後台切換某人「不抽獎」（同工）。 */
function apiSetNoDraw(personId, name, flag) {
  return withLock_(function () {
    const sh = sheet_(SHEET_PEOPLE);
    personId = Number(personId) || 0;
    if (!(personId >= 2 && personId <= sh.getLastRow() && str_(sh.getRange(personId, 1).getValue()) === str_(name))) throw new Error('找不到這個人，請重新整理後台');
    sh.getRange(personId, 6).setValue(flag ? 'v' : '');
    return true;
  });
}

/** 後台儲存大獎設定。 */
function apiSetJackpot(cfg) {
  cfg = cfg || {};
  return withLock_(function () {
    const o = { mode: str_(cfg.mode), name: clean_(cfg.name, 40), base: Number(cfg.base), step: Number(cfg.step) };
    PropertiesService.getScriptProperties().setProperty('jackpot', JSON.stringify(o));
    return jackpot_();
  });
}

/** 彩排完清空：清掉報到與分享、刪除臨時加入的人與現場新增的禮物、清空中獎紀錄。原始名單與禮物會保留。 */
function apiReset(confirmText) {
  if (confirmText !== '重設') throw new Error('請輸入「重設」兩個字確認');
  return withLock_(function () {
    const ps = sheet_(SHEET_PEOPLE);
    const pv = rows_(SHEET_PEOPLE);
    for (let i = pv.length - 1; i >= 0; i--) if (yes_(pv[i][3])) ps.deleteRow(i + 2);
    if (ps.getLastRow() > 1) { ps.getRange(2, 2, ps.getLastRow() - 1, 2).clearContent(); ps.getRange(2, 5, ps.getLastRow() - 1, 1).clearContent(); }

    const gs = sheet_(SHEET_GIFTS);
    const gv = rows_(SHEET_GIFTS);
    for (let j = gv.length - 1; j >= 0; j--) if (yes_(gv[j][3])) gs.deleteRow(j + 2);

    const ws = sheet_(SHEET_WINNERS);
    if (ws.getLastRow() > 1) ws.getRange(2, 1, ws.getLastRow() - 1, 7).clearContent();
    return true;
  });
}

/** 在編輯器裡也可以直接執行這個來重設（不用輸入確認字）。 */
function resetForRehearsal() { return apiReset('重設'); }
