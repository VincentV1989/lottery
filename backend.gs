/**
 * 摸彩即時登錄＋查詢系統 — 後端 API（Google Apps Script）
 * 前端網頁：https://vincentv1989.github.io/lottery/
 * 工作人員登錄：https://vincentv1989.github.io/lottery/?admin
 * 資料存在「2026聯合感恩餐會｜摸彩系統」試算表；管理密碼在試算表「設定」分頁
 *
 *  改了這份程式碼：部署 → 管理部署作業 → 編輯 → 版本選「新版本」→ 部署（網址不變）
 */

var SHEET_WIN = '得獎名單';
var SHEET_SET = '設定';
var TZ = 'Asia/Taipei';

/* ───────── 安裝 ───────── */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss && props.getProperty('SSID')) ss = SpreadsheetApp.openById(props.getProperty('SSID'));
  if (!ss) ss = SpreadsheetApp.create('2026聯合感恩餐會｜摸彩系統');
  props.setProperty('SSID', ss.getId());
  Logger.log('試算表網址：' + ss.getUrl());

  var w = ss.getSheetByName(SHEET_WIN) || ss.insertSheet(SHEET_WIN, 0);
  if (w.getLastRow() === 0) {
    w.getRange(1, 1, 1, 5).setValues([['摸彩號碼', '梯次', '獎項', '登錄時間', '編號']]).setFontWeight('bold');
    w.setFrozenRows(1);
    w.setColumnWidth(1, 120); w.setColumnWidth(3, 180); w.setColumnWidth(4, 170);
  }
  w.getRange('A:E').setNumberFormat('@');

  var s = ss.getSheetByName(SHEET_SET);
  if (!s) {
    s = ss.insertSheet(SHEET_SET);
    s.getRange(1, 1, 4, 2).setValues([
      ['項目', '內容'],
      ['活動名稱', '2026聯合感恩餐會'],
      ['管理密碼', '1234'],
      ['領獎說明', '請攜帶摸彩券至服務台領獎']
    ]);
    s.getRange('1:1').setFontWeight('bold');
    s.setColumnWidth(1, 120); s.setColumnWidth(2, 360);
  }
  ['工作表1', 'Sheet1'].forEach(function (n) {
    var d = ss.getSheetByName(n);
    if (d && d.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(d);
  });
  CacheService.getScriptCache().removeAll(['winners', 'settings']);
  SpreadsheetApp.flush();
}

/* ───────── API 入口 ───────── */
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 公開查詢：?action=public　/　?action=query&no=0123
function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.action === 'public') return json_({ ok: true, data: getPublic() });
    if (p.action === 'query') return json_({ ok: true, data: queryNumber(p.no) });
    return json_({ ok: true, data: { msg: '摸彩 API 運作中' } });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

// 工作人員：POST {action:'login'|'add'|'delete', pin, ...}
function doPost(e) {
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (b.action === 'login') return json_({ ok: true, data: adminLogin(b.pin) });
    if (b.action === 'add') return json_({ ok: true, data: addWinners(b.pin, b.batch, b.prize, b.numbers) });
    if (b.action === 'delete') return json_({ ok: true, data: deleteEntry(b.pin, b.id) });
    return json_({ ok: false, error: '未知的動作' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

/* ───────── 共用 ───────── */
function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SSID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function getSettings_() {
  var c = CacheService.getScriptCache();
  var hit = c.get('settings');
  if (hit) return JSON.parse(hit);
  var out = { title: '摸彩查詢', pin: '', note: '' };
  var s = ss_().getSheetByName(SHEET_SET);
  if (s) s.getDataRange().getDisplayValues().forEach(function (r) {
    var k = String(r[0]).trim(), v = String(r[1]).trim();
    if (k === '活動名稱') out.title = v;
    else if (k === '管理密碼') out.pin = v;
    else if (k === '領獎說明') out.note = v;
  });
  c.put('settings', JSON.stringify(out), 60);
  return out;
}

function half_(v) {
  return String(v == null ? '' : v).replace(/[\uFF01-\uFF5E]/g, function (ch) {
    return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
  }).replace(/\u3000/g, ' ');
}

/** 比對用：全形轉半形、去空白、大寫、純數字去掉前導 0（0012 = 12） */
function norm_(v) {
  var s = half_(v).replace(/\s+/g, '').toUpperCase();
  if (/^\d+$/.test(s)) s = s.replace(/^0+(?=\d)/, '');
  return s;
}

function readWinners_() {
  var c = CacheService.getScriptCache();
  var hit = c.get('winners');
  if (hit) return JSON.parse(hit);
  var w = ss_().getSheetByName(SHEET_WIN);
  var n = w ? w.getLastRow() : 0;
  var rows = n < 2 ? [] : w.getRange(2, 1, n - 1, 5).getDisplayValues();
  var list = rows.filter(function (r) { return String(r[0]).trim() !== ''; }).map(function (r) {
    return { no: String(r[0]).trim(), batch: String(r[1]).trim(), prize: String(r[2]).trim(),
             time: String(r[3]).trim(), id: String(r[4]).trim() };
  });
  try { c.put('winners', JSON.stringify(list), 20); } catch (err) { /* 太大就不快取 */ }
  return list;
}

function lastBatch_(list) {
  var m = 0;
  list.forEach(function (x) { var b = parseInt(x.batch, 10); if (b > m) m = b; });
  return m;
}

function lastTime_(list) {
  return list.length ? list[list.length - 1].time.slice(-8, -3) : '';
}

/* ───────── 來賓查詢 ───────── */
function getPublic() {
  var s = getSettings_();
  var list = readWinners_();
  var groups = {}, order = [];
  list.forEach(function (x) {
    var b = x.batch || '-';
    if (!groups[b]) { groups[b] = []; order.push(b); }
    groups[b].push({ no: x.no, prize: x.prize });
  });
  order.sort(function (a, b) { return (parseInt(b, 10) || 0) - (parseInt(a, 10) || 0); });
  return {
    title: s.title, note: s.note, total: list.length,
    lastBatch: lastBatch_(list), updated: lastTime_(list),
    batches: order.map(function (b) { return { batch: b, items: groups[b] }; })
  };
}

function queryNumber(raw) {
  var key = norm_(raw);
  if (!key) throw new Error('請輸入摸彩號碼');
  var s = getSettings_();
  var list = readWinners_();
  var hits = list.filter(function (x) { return norm_(x.no) === key; }).map(function (x) {
    return { no: x.no, batch: x.batch, prize: x.prize };
  });
  return { input: half_(raw).trim(), hits: hits, note: s.note, title: s.title,
           total: list.length, lastBatch: lastBatch_(list), updated: lastTime_(list) };
}

/* ───────── 工作人員 ───────── */
function checkPin_(pin) {
  var p = getSettings_().pin;
  if (!p || String(pin == null ? '' : pin).trim() !== p) throw new Error('管理密碼錯誤');
}

function adminState_() {
  var list = readWinners_();
  var lb = lastBatch_(list);
  return { total: list.length, lastBatch: lb, nextBatch: lb + 1,
           recent: list.slice(-60).reverse(), title: getSettings_().title };
}

function adminLogin(pin) {
  checkPin_(pin);
  return adminState_();
}

function addWinners(pin, batch, prize, numbers) {
  checkPin_(pin);
  var tokens = (numbers || []).map(function (t) { return half_(t).trim(); }).filter(String);
  if (!tokens.length) throw new Error('沒有要登錄的號碼');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cache = CacheService.getScriptCache();
    cache.remove('winners');
    var list = readWinners_();
    var b = String(batch == null ? '' : batch).trim() || String(lastBatch_(list) + 1);
    var existing = {};
    list.forEach(function (x) { existing[norm_(x.no)] = x.batch; });
    var now = Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm:ss');
    var added = [], dup = [], rows = [];
    tokens.forEach(function (t) {
      var k = norm_(t);
      if (existing[k] !== undefined) { dup.push(t + '（第' + existing[k] + '梯已登錄）'); return; }
      existing[k] = b;
      added.push(t);
      rows.push([t, b, String(prize || '').trim(), now, Utilities.getUuid().slice(0, 8)]);
    });
    if (rows.length) {
      var w = ss_().getSheetByName(SHEET_WIN);
      w.getRange(w.getLastRow() + 1, 1, rows.length, 5).setNumberFormat('@').setValues(rows);
      SpreadsheetApp.flush();
    }
    cache.remove('winners');
    var st = adminState_();
    st.added = added; st.dup = dup; st.batch = b;
    return st;
  } finally {
    lock.releaseLock();
  }
}

function deleteEntry(pin, id) {
  checkPin_(pin);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var w = ss_().getSheetByName(SHEET_WIN);
    var n = w.getLastRow();
    if (n >= 2) {
      var ids = w.getRange(2, 5, n - 1, 1).getDisplayValues();
      for (var i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]).trim() === String(id)) { w.deleteRow(i + 2); break; }
      }
      SpreadsheetApp.flush();
    }
    CacheService.getScriptCache().remove('winners');
    return adminState_();
  } finally {
    lock.releaseLock();
  }
}
