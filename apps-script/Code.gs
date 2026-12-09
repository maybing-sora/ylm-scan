/**
 * 棲蘭明池 點收盤點工具 — Google Apps Script 後端
 *
 * 放在「棲蘭明池 點收盤點資料」試算表的 擴充功能 → Apps Script。
 * 第一次使用：執行 setup()，再「部署 → 新增部署作業 → 網頁應用程式」
 *   執行身分：我；存取權：所有人。把網址交給 Claude 寫進網頁設定。
 *
 * 商品主檔直接讀取「728_棲蘭明池進貨料號表 + 廠商資料」試算表，不另外維護。
 */

var MASTER_SPREADSHEET_ID = '1xNHE6pyM5dWmG6YcsrTlRUW0IMPwgSTO2qMsHYGSUBg';

var TABS = {
  settings: '設定',
  sessions: '作業單',
  scans: '掃描紀錄',
  ledger: '異動明細',
  counts: '盤點紀錄',
  issues: '異常回報',
  sales: 'POS銷售',
  stock: '庫存彙總',
  receipts: '驗收對帳',
  docs: '單據',
  log: '操作紀錄',
  issueSum: '異常彙總',
  variances: '盤差對帳',
  samples: '樣品點收',
  notify: '通知設定',
  notifyQueue: '通知佇列'
};

var HEADERS = {
  sessions: ['單號', '類型', '作業日期', '進貨單日期', '地點', '目的地', '廠商', '備註', '建立人', '建立時間', '狀態', '確認人', '確認時間', '更新時間', '收貨人', '收貨時間', '範圍', '模式'],
  scans: ['紀錄鍵', '單號', '區域', '人員', '裝置', '產品編號', '數量', '更新時間'],
  ledger: ['單號', '作業日期', '類型', '地點', '產品編號', '品名', '廠商', '數量', '人員', '寫入時間'],
  counts: ['單號', '盤點日期', '地點', '產品編號', '品名', '帳面數', '實盤數', '差異', '確認人', '確認時間', '上次盤點', '進貨', '調入', '調出', '退貨', 'POS銷售', '原因', '盤點人', '複盤數', '複盤人'],
  variances: ['單號', '盤點日期', '地點', '廠商', '產品編號', '品名', '產品別', '帳面數', '實盤數', '差異', '進貨單價', '差異金額', '處理方式', '原因', '盤點人', '複盤人', '結案人', '結案時間'],
  receipts: ['單號', '驗收日期', '進貨單日期', '廠商', '產品編號', '品名', '產品別', '進貨單數量', '實收數量', '差異', '進貨單價', '應付金額', '異常', '照片', '驗收人', '確認入帳人', '確認時間'],
  docs: ['單號', '類型', '檔名', '網址', '檔案ID', '建立時間'],
  log: ['時間', '操作人', '動作', '單號', '內容', '裝置'],
  issueSum: ['單號', '廠商', '產品編號', '廠商條碼', '品名', '問題', '說明', '照片', '回報人', '最後回報時間', '處理狀態'],
  issues: ['編號', '回報時間', '單號', '地點', '廠商', '產品編號', '品名', '異常類型', '數量', '說明', '回報人', '處理狀態', '處理備註', '更新時間', '照片'],
  sales: ['銷售日期', '地點', '產品編號或條碼', '數量', '備註'],
  stock: ['地點', '產品編號', '品名', '廠商', '帳面數'],
  samples: ['單號', '點收日期', '地點', '品牌', '廠商', '產品編號', '品名', '樣品件數', '點收人', '確認時間'],
  notify: ['啟用', '事件', '收件人（多個用逗號分隔）', '寄送方式', '說明'],
  notifyQueue: ['時間', '事件', '主旨', '內容']
};

// 通知事件：在「通知設定」分頁勾選啟用、填收件人才會寄；寄送方式可選「即時」或「每日彙整」（每天 18:00）
var NOTIFY_EVENTS_ = [
  ['驗收入帳', '每日彙整', '驗收單確認入帳，附驗收單 PDF 連結與差異摘要'],
  ['回報異常', '即時', '現場回報破損、送錯、缺中文標示等問題（不含自動標示）'],
  ['自動標示未到貨', '即時', '驗收入帳時有品項沒點到或數量不符，自動建立異常'],
  ['驗收單逾期未入帳', '每日彙整', '驗收單建立超過 2 天還沒確認入帳'],
  ['調撥在途未收貨', '每日彙整', '調撥出貨超過 3 天，目的地還沒確認收貨'],
  ['盤點結案', '即時', '盤點或期初點收確認入帳，附盤差摘要與盤差單 PDF'],
  ['退貨入帳', '每日彙整', '退貨單確認入帳，附退貨單 PDF'],
  ['工具執行錯誤', '即時', '工具發生非預期的錯誤（操作錯誤不會寄）']
];

var TYPE_LABEL = { receive: '驗收', transfer: '調撥', return: '退貨', count: '盤點' };

/* ============ setup ============ */

function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(function (k) { sheet_(k); });
  var st = ss.getSheetByName(TABS.settings) || ss.insertSheet(TABS.settings, 0);
  if (!st.getRange('A1').getValue()) {
    var pin = String(Math.floor(100000 + Math.random() * 900000));
    st.getRange('A1:B3').setValues([
      ['存取密碼', pin],
      ['說明', '現場人員第一次開啟網頁時輸入這組密碼。改密碼後，大家要重新輸入。'],
      ['', '']
    ]);
    st.getRange('A4').setValue('地點（一列一個，可自行增減）');
    var locs = ['CY', '明池倉', '神木園', '棲蘭餐廳', '明池湖', '棲蘭山莊大廳', '明池餐廳', '蔣公行館'];
    st.getRange(5, 1, locs.length, 1).setValues(locs.map(function (l) { return [l]; }));
    st.getRange('A1:A4').setFontWeight('bold');
    st.setColumnWidth(1, 220); st.setColumnWidth(2, 420);
  }
  try { setupNotifications(); } catch (e) {}
  var def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  // 讀一次料號表，觸發授權並確認可以讀到
  var n = loadProducts_().length;
  var msg = '設定完成。存取密碼：' + st.getRange('B1').getValue() + '；已讀到 ' + n + ' 個商品。下一步：部署 → 新增部署作業 → 網頁應用程式。';
  st.getRange('A3:B3').setValues([['設定結果', msg]]);
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('點收盤點')
    .addItem('重新計算庫存彙總', 'refreshStockSheet')
    .addItem('重新整理異常彙總', 'rebuildIssueSummary')
    .addItem('初始設定（只需一次）', 'setup')
    .addToUi();
}

/* ============ web entry ============ */

function doGet(e) {
  var p = (e && e.parameter) || {};
  return run_(p.pin, function () {
    switch (p.a) {
      case 'boot': return boot_();
      case 'session': return getSession_(p.id);
      case 'stock': return { stock: stockFor_(p.loc) };
      case 'stockView': return stockView_(p.loc);
      case 'issues': return { issues: listIssues_() };
      case 'ping': return { ok: true };
      default: throw new Error('未知的動作');
    }
  });
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: '資料格式錯誤' }); }
  return run_(body.pin, function () {
    // 每個會改資料的動作都要有操作人，並寫進「操作紀錄」
    var who = String(body.by || body.person || '').trim();
    if (body.a !== 'savePhoto' && !who) throw new Error('請先填寫操作人姓名');
    CURRENT_ = { who: who, device: body.device || '' };
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      switch (body.a) {
        case 'saveSession': return saveSession_(body.session);
        case 'saveSheet': return saveSheet_(body);
        case 'saveIssue': return saveIssue_(body.issue);
        case 'savePhoto': return savePhoto_(body);
        case 'finalize': return finalize_(body.id, who, body.reasons || {}, { onlyCounted: !!body.onlyCounted });
        case 'reopen': return reopen_(body.id);
        case 'deleteSession': return deleteSession_(body.id);
        case 'refreshReceipt': return refreshReceipt_(body.id);
        case 'receiveTransfer': return receiveTransfer_(body.id, body.counts || {}, who);
        default: throw new Error('未知的動作');
      }
    } finally { lock.releaseLock(); }
  });
}

var CURRENT_ = { who: '', device: '' };
function log_(action, id, detail) {
  try {
    sheet_('log').appendRow([nowIso_(), CURRENT_.who || '', action, id || '', detail || '', CURRENT_.device || '']);
  } catch (e) {}
}

function run_(pin, fn) {
  try {
    if (String(pin || '') !== String(getPin_())) return json_({ ok: false, error: '密碼錯誤', code: 'pin' });
    var r = fn() || {};
    r.ok = true;
    return json_(r);
  } catch (err) {
    var msg = String(err && err.message || err);
    if (unexpectedError_(err)) { try { notify_('工具執行錯誤', '工具發生錯誤', ['錯誤：' + msg, '操作人：' + (CURRENT_.who || ''), '裝置：' + (CURRENT_.device || ''), '時間：' + nowIso_()]); } catch (e) {} }
    return json_({ ok: false, error: msg });
  }
}

// 操作上的提醒（例如沒填原因）用 Error 丟出，訊息是中文；程式或 Google 服務的錯誤才通知
function unexpectedError_(err) {
  if (!err) return false;
  if (err.name && err.name !== 'Error') return true; // TypeError、RangeError 等
  return /Exception|Service|Exceeded|quota|timed out|timeout|Cannot|undefined|null|serv/i.test(String(err.message || err));
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ============ helpers ============ */

function sheet_(key) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(TABS[key]);
  if (!sh) {
    sh = ss.insertSheet(TABS[key]);
    sh.getRange(1, 1, 1, HEADERS[key].length).setValues([HEADERS[key]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (key === 'scans' || key === 'ledger' || key === 'counts' || key === 'issues' || key === 'sales' || key === 'stock' || key === 'variances') {
      var col = HEADERS[key].indexOf(key === 'sales' ? '產品編號或條碼' : '產品編號') + 1;
      if (col > 0) sh.getRange(2, col, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    }
  }
  return sh;
}

function rows_(key) {
  var sh = sheet_(key);
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, HEADERS[key].length).getValues();
}

function obj_(key, row) {
  var o = {};
  HEADERS[key].forEach(function (h, i) { o[h] = row[i] instanceof Date ? iso_(row[i]) : row[i]; });
  return o;
}

function iso_(d) { return Utilities.formatDate(d, 'Asia/Taipei', "yyyy-MM-dd'T'HH:mm:ss"); }
function day_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd');
  return String(v || '').slice(0, 10);
}
function nowIso_() { return iso_(new Date()); }

function getPin_() {
  var st = SpreadsheetApp.getActive().getSheetByName(TABS.settings);
  return st ? st.getRange('B1').getValue() : '';
}

function getLocations_() {
  var st = SpreadsheetApp.getActive().getSheetByName(TABS.settings);
  if (!st || st.getLastRow() < 5) return [];
  return st.getRange(5, 1, st.getLastRow() - 4, 1).getValues()
    .map(function (r) { return String(r[0]).trim(); }).filter(String);
}

/* ============ 商品主檔（讀料號表） ============ */

var PRODUCTS_MEMO_ = null;
function loadProducts_() {
  if (PRODUCTS_MEMO_) return PRODUCTS_MEMO_;
  var ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
  var out = [], seen = {};
  ss.getSheets().forEach(function (sh) {
    var vals = sh.getDataRange().getDisplayValues();
    // 找標題列：同一列裡要有一格以「產品編號」開頭、一格以「產品條碼」開頭
    // （不能用整列文字比對，料號表第一列的說明文字也提到這兩個詞）
    var starts = function (row, name) { return row.some(function (x) { return String(x).trim().indexOf(name) === 0; }); };
    var hi = -1;
    for (var i = 0; i < Math.min(vals.length, 15); i++) {
      if (starts(vals[i], '產品編號') && starts(vals[i], '產品條碼')) { hi = i; break; }
    }
    if (hi < 0) return;
    var H = vals[hi];
    var col = function (name) { for (var j = 0; j < H.length; j++) if (String(H[j]).trim().indexOf(name) === 0) return j; return -1; };
    var c = { code: col('產品編號'), brand: col('品牌名稱'), loc: col('商品銷售點'), type: col('產品別'), cat: col('產品類別'),
      name: col('規格說明'), unit: col('單位'), price: col('商品定價'), cost: col('進貨金額'), vendor: col('供應商'), bar: col('產品條碼'), qty: col('數量') };
    for (var r = 0; r < vals.length; r++) {
      if (r === hi) continue;
      var code = String(vals[r][c.code] || '').trim();
      if (!/^\d{8,20}$/.test(code) || seen[code]) continue;
      seen[code] = true;
      var g = function (k) { return c[k] >= 0 ? String(vals[r][c[k]] || '').trim() : ''; };
      out.push({
        c: code, b: g('brand'), loc: g('loc'), t: g('type'), cat: g('cat'), n: g('name'), u: g('unit'),
        p: Number(g('price').replace(/[$,]/g, '')) || null, v: g('vendor'), bc: g('bar'),
        q: Number(g('qty').replace(/,/g, '')) || 0,
        pc: Number(g('cost').replace(/[$,]/g, '')) || 0  // 進貨單價：只在試算表與驗收單使用，不送到手機
      });
    }
  });
  PRODUCTS_MEMO_ = out;
  return out;
}

/* ============ boot / 讀取 ============ */

function boot_() {
  var tinIds = transferInIds_();
  var sessions = rows_('sessions').map(function (r) { return sessionObj_(r, tinIds); })
    .sort(function (a, b) { return String(b['建立時間']).localeCompare(String(a['建立時間'])); })
    .slice(0, 150);
  var products = loadProducts_().map(function (p) { var o = {}; for (var k in p) if (k !== 'pc') o[k] = p[k]; return o; });
  return { products: products, locations: getLocations_(), sessions: sessions, received: receivedTotals_() };
}

// 已確認驗收的累計實收（依產品編號），用來算「還沒到的數量」
function receivedTotals_(excludeId) {
  var m = {};
  rows_('ledger').forEach(function (r) {
    if (excludeId && String(r[0]) === String(excludeId)) return;
    if (r[2] === '驗收') m[String(r[4])] = (m[String(r[4])] || 0) + Number(r[7] || 0);
  });
  return m;
}

// 調撥單有沒有收貨：有「收貨時間」，或舊版直接寫了調撥入的單
function transferInIds_() {
  var m = {};
  rows_('ledger').forEach(function (r) { if (r[2] === '調撥入') m[String(r[0])] = 1; });
  return m;
}
function sessionObj_(r, tinIds) {
  var o = obj_('sessions', r);
  if (o['類型'] === '調撥' && o['狀態'] === '已確認' && !o['收貨時間'] && tinIds[String(o['單號'])]) {
    o['收貨人'] = o['收貨人'] || '（入帳時直接加到目的地）'; o['收貨時間'] = o['確認時間'];
  }
  return o;
}

// 一張單的數量：各區域加總；盤點的「複盤」區域會取代第一次的數量（同品項取最後一次複盤）
function sessionTotals_(id) {
  var first = {}, people = {}, rc = {}, rcBy = {}, rcAt = {}, smp = {}, smpBy = {};
  rows_('scans').forEach(function (r) {
    if (String(r[1]) !== String(id)) return;
    var c = String(r[5]);
    if (c.charAt(0) === '?') return; // 未知條碼不入帳
    var q = Number(r[6] || 0), at = r[7] instanceof Date ? iso_(r[7]) : String(r[7]);
    if (String(r[2]) === '樣品') { smp[c] = (smp[c] || 0) + q; if (q) smpBy[c] = String(r[3] || ''); return; } // 期初點收的樣品：不算庫存
    if (String(r[2]) === '複盤' || String(r[2]) === '更正') {
      if (!(c in rcAt) || at >= rcAt[c]) { rc[c] = q; rcBy[c] = String(r[3] || ''); rcAt[c] = at; }
      return;
    }
    first[c] = (first[c] || 0) + q;
    people[c] = people[c] || {};
    people[c][String(r[3] || '未具名') + '（' + String(r[2] || '') + '）'] = 1;
  });
  var totals = {};
  Object.keys(first).forEach(function (c) { if (first[c]) totals[c] = first[c]; });
  Object.keys(rc).forEach(function (c) { if (rc[c]) totals[c] = rc[c]; else delete totals[c]; });
  var ppl = {};
  Object.keys(people).forEach(function (c) { ppl[c] = Object.keys(people[c]).join('、'); });
  return { totals: totals, first: first, recount: rc, recountBy: rcBy, people: ppl, samples: smp, samplesBy: smpBy };
}

// 作業單的範圍：驗收補寄單＝產品編號（逗號分隔），盤點＝品牌（頓號分隔）；空白＝全部
function scopeList_(s) {
  return String(s['範圍'] || '').split(/[,、\n]/).map(function (x) { return x.trim(); }).filter(String);
}
function inCountScope_(s, P) {
  var brands = scopeList_(s);
  if (!brands.length) return function () { return true; };
  var set = {}; brands.forEach(function (b) { set[b] = 1; });
  return function (c) { return !!(P[c] && set[P[c].b]); };
}

// 料號表各店「○○ 陳列數量」分頁：期初點收時當作預計數量參考
function loadPlans_() {
  var out = {}, locs = getLocations_();
  try {
    SpreadsheetApp.openById(MASTER_SPREADSHEET_ID).getSheets().forEach(function (sh) {
      var name = sh.getName();
      if (name.indexOf('陳列數量') < 0) return;
      var loc = null;
      locs.forEach(function (l) { if (!loc && l && name.indexOf(l) >= 0) loc = l; });
      if (!loc) return;
      var vals = sh.getDataRange().getDisplayValues(), H = vals[0] || [], ci = -1, qi = -1;
      H.forEach(function (h, j) { h = String(h).trim(); if (ci < 0 && h.indexOf('產品編號') === 0) ci = j; if (h.indexOf('陳列數量') === 0) qi = j; });
      if (ci < 0 || qi < 0) return;
      var m = out[loc] = out[loc] || {};
      for (var r = 1; r < vals.length; r++) {
        var c = String(vals[r][ci] || '').trim(), q = Number(String(vals[r][qi] || '').replace(/,/g, '')) || 0;
        if (/^\d{8,20}$/.test(c) && q) m[c] = (m[c] || 0) + q;
      }
    });
  } catch (e) {}
  return out;
}

function getSession_(id) {
  var s = null, tinIds = transferInIds_();
  rows_('sessions').forEach(function (r) { if (String(r[0]) === String(id)) s = sessionObj_(r, tinIds); });
  if (!s) throw new Error('找不到這張單');
  var sheets = {};
  rows_('scans').forEach(function (r) {
    if (String(r[1]) !== String(id)) return;
    var k = String(r[0]);
    if (!sheets[k]) sheets[k] = { zone: r[2], person: r[3], device: r[4], counts: {}, updatedAt: r[7] instanceof Date ? iso_(r[7]) : r[7] };
    sheets[k].counts[String(r[5])] = Number(r[6] || 0);
  });
  var issues = listIssues_().filter(function (x) { return String(x['單號']) === String(id); });
  var out = { session: s, sheets: sheets, issues: issues };
  if (s['類型'] === '盤點') {
    var bd = breakdown_(s['地點'], id), P0 = {};
    loadProducts_().forEach(function (p) { P0[p.c] = p; });
    var ok = inCountScope_(s, P0);
    out.breakdown = {}; out.lastCount = bd.lastCount; out.book = {};
    Object.keys(bd.items).forEach(function (c) { if (!ok(c)) return; out.breakdown[c] = bd.items[c]; if (bd.items[c].exp) out.book[c] = bd.items[c].exp; });
    if (s['模式'] === '期初') {
      out.plan = {};
      var pl = loadPlans_()[s['地點']] || {};
      Object.keys(pl).forEach(function (c) { if (ok(c)) out.plan[c] = pl[c]; });
    }
  } else if (s['類型'] === '調撥' || s['類型'] === '退貨') {
    // 出貨地點的帳面數（不含這張單），用來提醒「數量超過帳面」
    var b2 = breakdown_(s['地點'], id).items;
    out.book = {};
    Object.keys(b2).forEach(function (c) { if (b2[c].exp) out.book[c] = b2[c].exp; });
    if (s['類型'] === '調撥') {
      out.received = {};
      rows_('ledger').forEach(function (r) { if (String(r[0]) === String(id) && r[2] === '調撥入') out.received[String(r[4])] = (out.received[String(r[4])] || 0) + Number(r[7] || 0); });
    }
  }
  var d = docFor_(id); if (d) out.doc = d;
  return out;
}

function listIssues_() {
  return rows_('issues').map(function (r) { return obj_('issues', r); })
    .sort(function (a, b) { return String(b['回報時間']).localeCompare(String(a['回報時間'])); });
}

/* ============ 寫入 ============ */

function saveSession_(s) {
  if (!s || !s.id) throw new Error('缺少單號');
  var sh = sheet_('sessions'), data = rows_('sessions');
  var idx = -1;
  for (var i = 0; i < data.length; i++) if (String(data[i][0]) === String(s.id)) { idx = i; break; }
  if (idx >= 0 && data[idx][10] === '已確認') throw new Error('這張單已確認入帳，請先重新開啟');
  var row = [s.id, TYPE_LABEL[s.type] || s.type, s.date || '', s.poDate || '', s.location || '', s.to || '', s.vendor || '', s.memo || '',
    s.createdBy || '', s.createdAt || nowIso_(), idx >= 0 ? data[idx][10] : '進行中', idx >= 0 ? data[idx][11] : '', idx >= 0 ? data[idx][12] : '', nowIso_(),
    idx >= 0 ? data[idx][14] : '', idx >= 0 ? data[idx][15] : '',
    s.scope != null ? String(s.scope) : (idx >= 0 ? data[idx][16] : ''), s.mode != null ? String(s.mode) : (idx >= 0 ? data[idx][17] : '')];
  ensureHeader_('sessions');
  if (idx >= 0) sh.getRange(idx + 2, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  log_(idx >= 0 ? '修改作業單' : '建立作業單', s.id, [row[1], row[4], row[5] ? '→' + row[5] : '', row[6], row[2]].filter(String).join(' '));
  return {};
}

function saveSheet_(b) {
  if (!b.sessionId || !b.key) throw new Error('缺少紀錄鍵');
  if (!String(b.person || '').trim()) throw new Error('請先填寫操作人姓名');
  var st = sessionStatus_(b.sessionId);
  if (st === '已確認') throw new Error('這張單已確認入帳，掃描結果不會再變更');
  // 同一支手機、同一區域的紀錄整批覆蓋（只會覆蓋自己的紀錄）
  var t = nowIso_(), rows = [];
  Object.keys(b.counts || {}).forEach(function (code) {
    var q = Number(b.counts[code] || 0);
    if (q || b.zone === '複盤' || b.zone === '更正' || b.zone === '樣品') rows.push([b.key, b.sessionId, b.zone || '', b.person || '', b.device || '', code, q, t]);
  });
  if (b.zone === '更正') logFixes_(b);
  replaceRows_('scans', function (r) { return String(r[0]) !== String(b.key); }, rows, 6);
  return { saved: rows.length };
}

// 驗收「更正」：這次改了哪些品項，寫進操作紀錄（原本各人記的合計 → 更正後）
function logFixes_(b) {
  var prev = {}, orig = {}, P = {};
  rows_('scans').forEach(function (r) {
    if (String(r[1]) !== String(b.sessionId)) return;
    var c = String(r[5]);
    if (String(r[0]) === String(b.key)) prev[c] = Number(r[6] || 0);
    else if (String(r[2]) !== '更正' && String(r[2]) !== '複盤') orig[c] = (orig[c] || 0) + Number(r[6] || 0);
  });
  var changed = Object.keys(b.counts || {}).filter(function (c) { return Number(b.counts[c] || 0) !== (c in prev ? prev[c] : (orig[c] || 0)); });
  if (!changed.length) return;
  try { loadProducts_().forEach(function (p) { P[p.c] = p; }); } catch (e) {}
  log_('更正數量', b.sessionId, changed.map(function (c) {
    return ((P[c] || {}).n || c) + '：' + (orig[c] || 0) + ' → ' + Number(b.counts[c] || 0) + ' 件';
  }).join('；'));
}

// 保留 keep() 為真的列，再接上 newRows，整張表一次寫回（比逐列刪除快很多）
function replaceRows_(key, keep, newRows, textCol) {
  var sh = sheet_(key), w = HEADERS[key].length, old = rows_(key);
  var kept = old.filter(keep);
  if (kept.length === old.length && !newRows.length) return;
  var all = kept.concat(newRows);
  if (old.length) sh.getRange(2, 1, old.length, w).clearContent();
  if (all.length) {
    if (textCol) sh.getRange(2, textCol, all.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, all.length, w).setValues(all);
  }
}

function sessionStatus_(id) {
  var st = '';
  rows_('sessions').forEach(function (r) { if (String(r[0]) === String(id)) st = r[10]; });
  return st;
}

function saveIssue_(x) {
  ensureIssuePhotoHeader_();
  if (!x || !x.id) throw new Error('缺少異常編號');
  var sh = sheet_('issues'), data = rows_('issues'), idx = -1;
  for (var i = 0; i < data.length; i++) if (String(data[i][0]) === String(x.id)) { idx = i; break; }
  var old = idx >= 0 ? obj_('issues', data[idx]) : {};
  var row = [x.id, old['回報時間'] || x.reportedAt || nowIso_(), x.sessionId || old['單號'] || '', x.location || old['地點'] || '',
    x.vendor || old['廠商'] || '', x.code || old['產品編號'] || '', x.name || old['品名'] || '', x.kind || old['異常類型'] || '',
    x.qty != null ? x.qty : (old['數量'] || ''), x.note != null ? x.note : (old['說明'] || ''), x.person || old['回報人'] || '',
    x.status || old['處理狀態'] || '待處理', x.resolution != null ? x.resolution : (old['處理備註'] || ''), nowIso_(), x.photos != null ? x.photos : (old['照片'] || '')];
  if (idx >= 0) sh.getRange(idx + 2, 1, 1, row.length).setValues([row]);
  else { sh.appendRow(row); sh.getRange(sh.getLastRow(), 6).setNumberFormat('@').setValue(row[5]); }
  if (idx < 0) log_('回報異常', row[2], row[6] + '：' + row[7] + ' ' + row[8] + ' 件' + (row[9] ? '（' + row[9] + '）' : ''));
  if (idx < 0 && row[9] !== AUTO_NOTE_ && String(row[7]).indexOf('數量') !== 0) {
    try { notify_('回報異常', row[4] + '｜' + row[7] + '｜' + row[6], ['單號：' + row[2], '地點：' + row[3], '廠商：' + row[4], '品項：' + row[6] + '（' + row[5] + '）',
      '問題：' + row[7] + ' ' + row[8] + ' 件', row[9] ? '說明：' + row[9] : '', row[14] ? '照片：' + row[14] : '', '回報人：' + row[10]]); } catch (e) {}
  }
  else if (x.status && x.status !== old['處理狀態']) log_('異常' + (x.status === '已撤回' ? '撤回' : '狀態改為「' + x.status + '」'), row[2], row[6] + '：' + row[7]);
  refreshIssueSummary_();
  return {};
}

// 「異常彙總」：一個品項一列，只列目前有效的回報（同類型留最新、略過已撤回），和工具的異常清單一致
function refreshIssueSummary_() {
  var latest = {};
  rows_('issues').forEach(function (r) {
    var x = obj_('issues', r);
    if (!x['編號'] || x['處理狀態'] === '已撤回') return;
    var k = x['單號'] + '|' + x['產品編號'] + '|' + x['異常類型'];
    if (!latest[k] || String(x['回報時間']) > String(latest[k]['回報時間'])) latest[k] = x;
  });
  var bar = {};
  try { loadProducts_().forEach(function (p) { bar[p.c] = p.bc; }); } catch (e) {}
  var g = {};
  Object.keys(latest).forEach(function (k) {
    var x = latest[k], key = x['單號'] + '|' + x['產品編號'];
    var it = g[key] = g[key] || { sid: x['單號'], v: x['廠商'], c: String(x['產品編號']), n: x['品名'], kinds: [], notes: [], photos: [], who: [], time: '', st: {} };
    var q = x['數量'], kind = x['異常類型'];
    it.kinds.push(kind === '數量短少' ? '少 ' + q + ' 件' : kind === '數量超收' ? '多 ' + q + ' 件' : kind + ' ' + q + ' 件');
    if (x['說明'] && it.notes.indexOf(x['說明']) < 0) it.notes.push(x['說明']);
    String(x['照片'] || '').split(/\s+/).forEach(function (u) { if (u && it.photos.indexOf(u) < 0) it.photos.push(u); });
    if (x['回報人'] && it.who.indexOf(x['回報人']) < 0) it.who.push(x['回報人']);
    if (String(x['回報時間']) > it.time) it.time = String(x['回報時間']);
    it.st[x['處理狀態']] = 1;
  });
  var rows = Object.keys(g).map(function (k) { return g[k]; })
    .sort(function (a, b) { return (a.v + a.sid).localeCompare(b.v + b.sid) || a.c.localeCompare(b.c); })
    .map(function (it) {
      var st = Object.keys(it.st);
      return [it.sid, it.v, it.c, bar[it.c] || '', it.n, it.kinds.join('、'), it.notes.join('；'), it.photos.join(' '), it.who.join('、'),
        it.time.replace('T', ' ').slice(0, 16), st.length === 1 ? st[0] : '待處理'];
    });
  replaceRows_('issueSum', function () { return false; }, rows, 3);
}

/* ============ 異常照片 ============ */

// 舊版建立的「異常回報」分頁沒有「照片」欄，補上標題
function ensureIssuePhotoHeader_() {
  var sh = sheet_('issues'), col = HEADERS.issues.length;
  if (sh.getRange(1, col).getValue() !== '照片') sh.getRange(1, col).setValue('照片').setFontWeight('bold');
}

function photoFolder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('PHOTO_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var parent;
  try { parent = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents().next(); } catch (e) { parent = DriveApp.getRootFolder(); }
  var f = parent.createFolder('點收盤點_異常照片');
  props.setProperty('PHOTO_FOLDER_ID', f.getId());
  return f;
}

// 照片：手機先壓縮成 JPEG，以 base64 傳上來；同一個照片編號只存一次（重送不會重複）
function savePhoto_(b) {
  if (!b.photoId || !b.data) throw new Error('缺少照片');
  var folder = photoFolder_(), name = b.photoId + '.jpg';
  var it = folder.getFilesByName(name), file;
  if (it.hasNext()) file = it.next();
  else {
    var bytes = Utilities.base64Decode(String(b.data).replace(/^data:image\/\w+;base64,/, ''));
    file = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', name));
    if (b.desc) file.setDescription(String(b.desc).slice(0, 500));
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  }
  return { fileId: file.getId(), url: 'https://drive.google.com/file/d/' + file.getId() + '/view' };
}

// 新功能上線後，在編輯器執行一次：授權 Drive 與 Google 文件，補上新分頁與資料夾
// 每一步都會寫進執行紀錄（左側「執行項目」→ 點進去可以看到停在哪一步）
function authorizePhotos() {
  var step = function (name, fn) { var t0 = Date.now(); console.log('開始：' + name); var r = fn(); console.log('完成：' + name + '（' + (Date.now() - t0) + 'ms）'); return r; };
  step('異常回報照片欄', ensureIssuePhotoHeader_);
  step('盤點紀錄、作業單欄位', function () { ensureHeader_('counts'); ensureHeader_('sessions'); });
  step('新分頁', function () { ['receipts', 'docs', 'log', 'issueSum', 'variances', 'samples', 'notifyQueue'].forEach(function (k) { sheet_(k); }); });
  step('通知設定與每日彙整排程', setupNotifications);
  var f = step('照片資料夾', photoFolder_);
  var d = step('驗收單資料夾', docsFolder_);
  step('Google 文件授權', function () { var tmp = DocumentApp.create('授權測試（可刪除）'); DriveApp.getFileById(tmp.getId()).setTrashed(true); });
  var msg = '設定完成。照片資料夾：' + f.getUrl() + '；驗收單資料夾：' + d.getUrl() + '。接著執行 rebuildIssueSummary 整理異常彙總。';
  console.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// 重新整理「異常彙總」分頁（平常每次回報異常都會自動更新，這個只在需要時手動執行）
function rebuildIssueSummary() {
  var t0 = Date.now();
  refreshIssueSummary_();
  console.log('異常彙總已更新（' + (Date.now() - t0) + 'ms）');
}

/* ============ 入帳（確認完成） ============ */

function finalize_(id, person, reasons, opts) {
  opts = opts || {};
  var data = rows_('sessions'), idx = -1;
  for (var i = 0; i < data.length; i++) if (String(data[i][0]) === String(id)) { idx = i; break; }
  if (idx < 0) throw new Error('找不到這張單');
  var s = obj_('sessions', data[idx]);
  if (s['狀態'] === '已確認') return { already: true };

  var ST = sessionTotals_(id), totals = ST.totals;
  // 同一家廠商有更早、還沒入帳的驗收單：先處理那張，避免應收算錯、把整批標成未到貨
  if (s['類型'] === '驗收') {
    data.forEach(function (r) {
      var o = obj_('sessions', r);
      if (String(o['單號']) === String(id) || o['類型'] !== '驗收' || o['廠商'] !== s['廠商'] || o['狀態'] === '已確認') return;
      if (String(o['建立時間']) < String(s['建立時間']))
        throw new Error(s['廠商'] + ' 還有一張 ' + day_(o['作業日期']) + ' 的驗收單（' + o['單號'] + '）沒有確認入帳。請先把那張入帳（沒到的品項填 0），再入帳這張補寄單。');
    });
  }

  var P = {};
  loadProducts_().forEach(function (p) { P[p.c] = p; });
  var t = nowIso_(), date = day_(s['作業日期']) || t.slice(0, 10), out = [];
  var add = function (type, loc, code, q) {
    var p = P[code] || {};
    out.push([id, date, type, loc, code, p.n || '', p.v || '', q, person || '', t]);
  };
  var type = s['類型'];
  if (type === '驗收') Object.keys(totals).forEach(function (c) { add('驗收', s['地點'], c, totals[c]); });
  else if (type === '退貨') Object.keys(totals).forEach(function (c) { add('退貨', s['地點'], c, -totals[c]); });
  else if (type === '調撥') {
    if (!s['目的地']) throw new Error('調撥單缺少目的地');
    // 調撥分兩段：這裡只從出貨地點扣除，貨品「在途」，目的地收貨確認後才加到目的地
    Object.keys(totals).forEach(function (c) { add('調撥出', s['地點'], c, -totals[c]); });
  } else if (type === '盤點') {
    var opening = s['模式'] === '期初';
    if (opening && String(s['地點']) === 'CY') throw new Error('CY 不做期初點收，請改用一般盤點');
    var bd = breakdown_(s['地點'], id).items, inScope = inCountScope_(s, P);
    var codes = {};
    Object.keys(bd).forEach(function (c) { if (inScope(c)) codes[c] = 1; });
    Object.keys(totals).forEach(function (c) { if (inScope(c)) codes[c] = 1; });
    var cr = [], missing = [], vr = [];
    if (!opening) Object.keys(codes).forEach(function (c) {
      var x = bd[c] || { open: 0, recv: 0, tin: 0, tout: 0, ret: 0, sales: 0, exp: 0 };
      var b = Number(x.exp || 0), n = Number(totals[c] || 0), d = n - b;
      if (d && !String(reasons[c] || '').trim()) missing.push((P[c] || {}).n || c);
    });
    if (missing.length) throw new Error('還有 ' + missing.length + ' 個品項有差異但沒有填原因：' + missing.slice(0, 5).join('、') + (missing.length > 5 ? '…' : ''));
    Object.keys(codes).forEach(function (c) {
      var x = bd[c] || { open: 0, recv: 0, tin: 0, tout: 0, ret: 0, sales: 0, exp: 0 };
      var b = Number(x.exp || 0), n = Number(totals[c] || 0), d = n - b, p = P[c] || {};
      var why = opening ? '期初點收' : d ? String(reasons[c] || '').trim() : '', rcq = c in ST.recount ? ST.recount[c] : '', rcb = ST.recountBy[c] || '';
      if (b || n || x.open || x.recv || x.tin || x.tout || x.ret || x.sales)
        cr.push([id, date, s['地點'], c, p.n || '', b, n, d, person || '', t, x.open, x.recv, x.tin, x.tout, x.ret, x.sales, why, ST.people[c] || '', rcq, rcb]);
      if (d && opening) {
        // 期初點收：店內實際可販售數就是期初庫存，差額從 CY 帳上轉過來（樣品另記，不算庫存）
        add('期初', s['地點'], c, d); add('期初', 'CY', c, -d);
      } else if (d) {
        add('盤差', s['地點'], c, d);
        var cost = Number(p.pc || 0), consign = p.t === '寄售';
        var how = d > 0 ? '多出：待查明' : consign ? '寄售：依進貨單價付給廠商' : '買斷：認列存貨損失';
        vr.push([id, date, s['地點'], p.v || '', c, p.n || '', p.t || '', b, n, d, cost || '', cost ? cost * d : '', how, why, ST.people[c] || '', rcb, person || '', t]);
      }
    });
    if (cr.length) {
      ensureHeader_('counts');
      var csh = sheet_('counts'), cs = csh.getLastRow() + 1;
      csh.getRange(cs, 4, cr.length, 1).setNumberFormat('@');
      csh.getRange(cs, 1, cr.length, cr[0].length).setValues(cr);
    }
    if (opening) {
      var sr = [];
      Object.keys(ST.samples).forEach(function (c) {
        var q = ST.samples[c], p = P[c] || {};
        if (q && inScope(c)) sr.push([id, date, s['地點'], p.b || '', p.v || '', c, p.n || '', q, ST.samplesBy[c] || '', t]);
      });
      if (sr.length) {
        var ssh = sheet_('samples'), sstart = ssh.getLastRow() + 1;
        ssh.getRange(sstart, 6, sr.length, 1).setNumberFormat('@');
        ssh.getRange(sstart, 1, sr.length, sr[0].length).setValues(sr);
      }
    }
    if (vr.length) {
      ensureHeader_('variances');
      var vsh = sheet_('variances'), vs = vsh.getLastRow() + 1;
      vsh.getRange(vs, 5, vr.length, 1).setNumberFormat('@');
      vsh.getRange(vs, 1, vr.length, vr[0].length).setValues(vr);
    }
  }
  var receipt = null, autoN = 0;
  var scope = receiveScope_(s, totals, opts);
  if (type === '驗收') { autoN = autoQtyIssues_(id, s, totals, P, person, scope); receipt = receiptRows_(id, s, totals, P, person, t, scope); }
  if (out.length) {
    var lsh = sheet_('ledger'), ls = lsh.getLastRow() + 1;
    lsh.getRange(ls, 5, out.length, 1).setNumberFormat('@');
    lsh.getRange(ls, 1, out.length, out[0].length).setValues(out);
  }
  var sh = sheet_('sessions');
  sh.getRange(idx + 2, 11, 1, 4).setValues([['已確認', person || '', t, t]]);
  if (scope && opts.onlyCounted) {
    // 只入帳有點到的品項：記住範圍，之後重新產生驗收單時也照這個範圍
    ensureHeader_('sessions');
    sh.getRange(idx + 2, 17, 1, 2).setValues([[Object.keys(scope).join(','), s['模式'] || '只入帳已點']]);
  }
  var res = { written: out.length, autoIssues: autoN };
  if (type === '退貨' && out.length) {
    try { res.doc = makeReturnPdf_(id, s, totals, P, person, t); }
    catch (e) { res.docError = '退貨單 PDF 沒有產生：' + (e && e.message || e); }
  }
  if (type === '盤點' && vr.length) {
    try { res.doc = makeVariancePdf_(id, s, vr, person, t); }
    catch (e) { res.docError = '盤差單 PDF 沒有產生：' + (e && e.message || e); }
  }
  log_('確認入帳', id, type + ' ' + s['地點'] + (s['目的地'] ? '→' + s['目的地'] : '') + (s['廠商'] ? ' ' + s['廠商'] : '') + '，寫入 ' + out.length + ' 筆異動');
  if (receipt) {
    var rsh = sheet_('receipts'), rs = rsh.getLastRow() + 1;
    if (receipt.rows.length) {
      rsh.getRange(rs, 5, receipt.rows.length, 1).setNumberFormat('@');
      rsh.getRange(rs, 1, receipt.rows.length, receipt.rows[0].length).setValues(receipt.rows);
    }
    try { res.doc = makeReceiptPdf_(id, s, receipt, person, t); }
    catch (e) { res.docError = '驗收單 PDF 沒有產生：' + (e && e.message || e); }
  }
  try { notifyFinalize_(id, s, type, res, receipt, vr, person, P, totals); } catch (e) {}
  return res;
}

// 驗收的範圍：補寄單只看單上列的品項；「只入帳有點到的品項」只看有數量的品項；其餘＝這家廠商全部
function receiveScope_(s, totals, opts) {
  if (s['類型'] !== '驗收') return null;
  if (opts && opts.onlyCounted) { var m = {}; Object.keys(totals).forEach(function (c) { m[c] = 1; }); return m; }
  var list = scopeList_(s);
  if (!list.length) return null;
  var m2 = {}; list.forEach(function (c) { m2[c] = 1; }); return m2;
}

function reopen_(id) {
  var data = rows_('sessions'), idx = -1;
  for (var i = 0; i < data.length; i++) if (String(data[i][0]) === String(id)) { idx = i; break; }
  if (idx < 0) throw new Error('找不到這張單');
  replaceRows_('ledger', function (r) { return String(r[0]) !== String(id); }, [], 5);
  replaceRows_('counts', function (r) { return String(r[0]) !== String(id); }, [], 4);
  replaceRows_('receipts', function (r) { return String(r[0]) !== String(id); }, [], 5);
  replaceRows_('variances', function (r) { return String(r[0]) !== String(id); }, [], 5);
  rows_('docs').forEach(function (r) {
    if (String(r[0]) === String(id)) { try { DriveApp.getFileById(String(r[4])).setTrashed(true); } catch (e) {} }
  });
  replaceRows_('docs', function (r) { return String(r[0]) !== String(id); }, [], 0);
  ensureHeader_('sessions');
  sheet_('sessions').getRange(idx + 2, 11, 1, 6).setValues([['進行中', '', '', nowIso_(), '', '']]);
  withdrawAutoIssues_(id);
  log_('重新開啟', id, '撤回入帳、驗收單與自動標示的異常');
  return {};
}

// 刪除整張單（含掃描紀錄、異常回報）。已確認入帳的單要先重新開啟才能刪。
function deleteSession_(id) {
  var st = sessionStatus_(id);
  if (st === '已確認') throw new Error('這張單已確認入帳，請先重新開啟再刪除');
  replaceRows_('sessions', function (r) { return String(r[0]) !== String(id); }, [], 0);
  replaceRows_('scans', function (r) { return String(r[1]) !== String(id); }, [], 6);
  replaceRows_('issues', function (r) { return String(r[2]) !== String(id); }, [], 6);
  log_('刪除作業單', id, '連同掃描紀錄與異常回報');
  refreshIssueSummary_();
  return { deleted: id };
}

/* ============ 驗收對帳單 ============ */

var AUTO_NOTE_ = '確認入帳時自動標示';

// 確認入帳時：數量和進貨單不同、但沒人回報的品項，自動建立異常（沒掃到＝未到貨）
function autoQtyIssues_(id, s, totals, P, person, scope) {
  var before = receivedTotals_(), have = {};
  var n = 0, now = nowIso_();
  // 之前驗收單自動標示的「未到貨／短少」，這次補到齊了就自動結案
  listIssues_().forEach(function (x) {
    var c = String(x['產品編號']);
    if (String(x['單號']) === String(id) || x['說明'] !== AUTO_NOTE_ || x['處理狀態'] === '已撤回' || x['處理狀態'] === '已解決') return;
    if (x['異常類型'] !== '未到貨' && x['異常類型'] !== '數量短少') return;
    var p = P[c]; if (!p || !totals[c]) return;
    var ordered = Math.max(0, (p.q || 0) - (before[c] || 0));
    if (totals[c] >= ordered) saveIssue_({ id: x['編號'], status: '已解決', resolution: '已於 ' + id + ' 補到貨 ' + totals[c] + ' 件' });
  });
  // 已有數量類回報的品項不再重複標示：這張單有人回報的，或之前的單還沒結案的
  listIssues_().forEach(function (x) {
    var k = x['異常類型'], st = x['處理狀態'];
    if (k !== '數量短少' && k !== '數量超收' && k !== '未到貨') return;
    if (String(x['單號']) === String(id) ? st !== '已撤回' : (st === '待處理' || st === '已通知廠商')) have[String(x['產品編號'])] = 1;
  });
  Object.keys(P).forEach(function (c) {
    var p = P[c];
    if (p.v !== s['廠商'] || have[c] || (scope && !scope[c])) return;
    var ordered = Math.max(0, (p.q || 0) - (before[c] || 0)), got = totals[c] || 0;
    if (got === ordered) return;
    var kind = got === 0 ? '未到貨' : got < ordered ? '數量短少' : '數量超收';
    saveIssue_({ id: 'A' + id + '-' + c, sessionId: id, location: s['地點'], vendor: p.v, code: c, name: p.n, kind: kind,
      qty: Math.abs(ordered - got), note: AUTO_NOTE_, person: person || '', reportedAt: now, status: '待處理' });
    n++;
  });
  return n;
}

function withdrawAutoIssues_(id) {
  listIssues_().forEach(function (x) {
    if (String(x['單號']) === String(id) && x['說明'] === AUTO_NOTE_ && x['處理狀態'] === '待處理')
      saveIssue_({ id: x['編號'], status: '已撤回' });
  });
}

function ensureHeader_(key) {
  var sh = sheet_(key), H = HEADERS[key];
  var cur = sh.getRange(1, 1, 1, H.length).getValues()[0];
  for (var i = 0; i < H.length; i++) if (cur[i] !== H[i]) sh.getRange(1, i + 1).setValue(H[i]).setFontWeight('bold');
}

// 這張單目前有效的異常（同品項同類型只留最新、略過已撤回），依品項整理
function sessionIssues_(id) {
  var latest = {};
  listIssues_().forEach(function (x) {
    if (String(x['單號']) !== String(id) || x['處理狀態'] === '已撤回') return;
    var k = x['產品編號'] + '|' + x['異常類型'];
    if (!latest[k] || String(x['回報時間']) > String(latest[k]['回報時間'])) latest[k] = x;
  });
  var by = {};
  Object.keys(latest).forEach(function (k) {
    var x = latest[k], c = String(x['產品編號']);
    by[c] = by[c] || { text: [], photos: [], notes: [] };
    var kind = x['異常類型'], q = x['數量'];
    by[c].text.push((kind === '數量短少' ? '少 ' + q + ' 件' : kind === '數量超收' ? '多 ' + q + ' 件' : kind === '未到貨' ? '未到貨 ' + q + ' 件' : kind + ' ' + q + ' 件')
      + (x['處理狀態'] === '已解決' ? '（已解決）' : ''));
    if (x['說明'] && by[c].notes.indexOf(x['說明']) < 0) by[c].notes.push(x['說明']);
    String(x['照片'] || '').split(/\s+/).forEach(function (u) { if (u && by[c].photos.indexOf(u) < 0) by[c].photos.push(u); });
  });
  return by;
}

function receiptRows_(id, s, totals, P, person, t, scope) {
  var before = receivedTotals_(id), issues = sessionIssues_(id), vendor = s['廠商'];
  var who = {};
  rows_('scans').forEach(function (r) { if (String(r[1]) === String(id) && r[3]) who[r[3]] = 1; });
  var receivers = Object.keys(who).join('、') || s['建立人'] || person || '';
  var codes = [];
  Object.keys(P).forEach(function (c) {
    var p = P[c];
    if (p.v !== vendor || (scope && !scope[c] && !totals[c])) return;
    var ordered = Math.max(0, (p.q || 0) - (before[c] || 0));
    if (ordered || totals[c]) codes.push(c);
  });
  Object.keys(totals).forEach(function (c) { if (codes.indexOf(c) < 0) codes.push(c); });
  var rows = [], sum = { ordQty: 0, recQty: 0, ordAmt: 0, recAmt: 0, consignQty: 0, diffItems: 0 };
  codes.forEach(function (c) {
    var p = P[c] || { n: '（主檔無此品項）', t: '', q: 0, pc: 0 };
    var ordered = p.v === vendor ? Math.max(0, (p.q || 0) - (before[c] || 0)) : 0;
    var got = totals[c] || 0, diff = got - ordered, buyout = String(p.t).indexOf('買斷') >= 0;
    var iss = issues[c] || { text: [], photos: [], notes: [] };
    var issueText = iss.text.join('、') + (iss.notes.length ? '（' + iss.notes.join('；') + '）' : '');
    sum.ordQty += ordered; sum.recQty += got; if (diff) sum.diffItems++;
    if (buyout) { sum.ordAmt += ordered * p.pc; sum.recAmt += got * p.pc; } else sum.consignQty += got;
    rows.push([id, day_(s['作業日期']), day_(s['進貨單日期']), vendor, c, p.n, p.t || '', ordered, got, diff,
      p.pc || '', buyout ? got * p.pc : '寄售，月結', issueText, iss.photos.join(' '), receivers, person || '', t]);
  });
  return { rows: rows, sum: sum, receivers: receivers };
}

function docsFolder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('DOC_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var parent;
  try { parent = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents().next(); } catch (e) { parent = DriveApp.getRootFolder(); }
  var f = parent.createFolder('點收盤點_驗收單');
  props.setProperty('DOC_FOLDER_ID', f.getId());
  return f;
}

function docFor_(id) {
  var d = null;
  rows_('docs').forEach(function (r) { if (String(r[0]) === String(id)) d = { name: r[2], url: r[3] }; });
  return d;
}

var money_ = function (n) { var v = Math.round(Number(n) || 0); return (v < 0 ? '-$' : '$') + Math.abs(v).toLocaleString('en-US'); };

// 用 Google 文件排版，再轉成 PDF 存到「點收盤點_驗收單」資料夾
// 已入帳的驗收單：依最新的異常狀態重新產生驗收對帳與 PDF，不動庫存
function refreshReceipt_(id) {
  var s = null;
  rows_('sessions').forEach(function (r) { if (String(r[0]) === String(id)) s = obj_('sessions', r); });
  if (!s) throw new Error('找不到這張單');
  if (s['類型'] !== '驗收') throw new Error('只有驗收單有驗收單 PDF');
  if (s['狀態'] !== '已確認') throw new Error('這張單還沒確認入帳');
  var totals = sessionTotals_(id).totals;
  var P = {};
  loadProducts_().forEach(function (p) { P[p.c] = p; });
  var person = s['確認人'] || '', t = s['確認時間'] || nowIso_();
  var receipt = receiptRows_(id, s, totals, P, person, t, receiveScope_(s, totals, {}));
  replaceRows_('receipts', function (r) { return String(r[0]) !== String(id); }, receipt.rows, 5);
  rows_('docs').forEach(function (r) {
    if (String(r[0]) === String(id)) { try { DriveApp.getFileById(String(r[4])).setTrashed(true); } catch (e) {} }
  });
  replaceRows_('docs', function (r) { return String(r[0]) !== String(id); }, [], 0);
  var doc = makeReceiptPdf_(id, s, receipt, person, t, { by: CURRENT_.who, at: nowIso_() });
  log_('更新驗收單', id, '依最新異常狀態重新產生 PDF');
  return { doc: doc };
}

function makeReceiptPdf_(id, s, receipt, person, t, updated) {
  var vendor = s['廠商'], sum = receipt.sum, recDate = day_(s['作業日期']);
  var name = '驗收單_' + recDate.replace(/-/g, '') + '_' + vendor + '_' + id;
  var doc = DocumentApp.create(name), body = doc.getBody();
  body.setMarginTop(36).setMarginBottom(36).setMarginLeft(36).setMarginRight(36);
  body.appendParagraph('六福棲蘭明池 商品驗收單').setHeading(DocumentApp.ParagraphHeading.HEADING1).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  var info = body.appendTable([
    ['驗收單號', id, '廠商', vendor],
    ['驗收日期', recDate, '進貨單日期', day_(s['進貨單日期']) || '—'],
    ['驗收人', receipt.receivers, '驗收地點', s['地點'] || ''],
    ['確認入帳人', person || '', '確認入帳時間', String(t).replace('T', ' ').slice(0, 16)]
  ]);
  styleTable_(info, 10, false);
  var allMatch = sum.diffItems === 0;
  body.appendParagraph('驗收結論：' + (allMatch ? '實收數量與進貨單相符。' : '實收數量與進貨單不符，共 ' + sum.diffItems + ' 個品項有差異，請見下表。'))
    .setBold(true).setSpacingBefore(10);
  var head = ['產品編號', '品名', '產品別', '進貨單數量', '實收數量', '差異', '進貨單價', '應付金額', '異常'];
  var cells = [head].concat(receipt.rows.map(function (r) {
    return [r[4], r[5], r[6], String(r[7]), String(r[8]), r[9] > 0 ? '+' + r[9] : String(r[9]),
      r[10] === '' ? '' : money_(r[10]), typeof r[11] === 'number' ? money_(r[11]) : r[11], r[12] || ''];
  }));
  var items = body.appendTable(cells);
  styleTable_(items, 8, true);
  var tot = [['', '進貨單', '實收'], ['總數量（件）', String(sum.ordQty), String(sum.recQty)]];
  if (sum.ordAmt || sum.recAmt) tot.push(['買斷品金額（含稅）', money_(sum.ordAmt), money_(sum.recAmt)]);
  body.appendParagraph('').setSpacingBefore(4);
  styleTable_(body.appendTable(tot), 10, true);
  if (sum.recAmt) body.appendParagraph('買斷品應付金額（依實收數量）：' + money_(sum.recAmt)).setBold(true).setSpacingBefore(8);
  if (sum.consignQty) body.appendParagraph('寄售品 ' + sum.consignQty + ' 件：驗收時不付款，依每月銷售與廠商結算。').setSpacingBefore(4);
  var photos = receipt.rows.filter(function (r) { return r[13]; });
  if (photos.length) {
    body.appendParagraph('異常照片').setHeading(DocumentApp.ParagraphHeading.HEADING3);
    photos.forEach(function (r) {
      var para = body.appendParagraph(r[5] + '：');
      String(r[13]).split(' ').forEach(function (u, k) {
        var tx = para.appendText(' 照片' + (k + 1)); tx.setLinkUrl(u);
      });
    });
  }
  body.appendParagraph('本單由點收盤點工具於確認入帳時產生，驗收人與確認入帳人即為確認紀錄，不另簽名。'
    + (updated ? '異常狀態最後更新：' + String(updated.at).replace('T', ' ').slice(0, 16) + '（' + (updated.by || '') + '）。' : ''))
    .setFontSize(8).setForegroundColor('#666666').setSpacingBefore(12);
  doc.saveAndClose();
  var docFile = DriveApp.getFileById(doc.getId());
  var pdf = docsFolder_().createFile(docFile.getAs('application/pdf').setName(name + '.pdf'));
  docFile.setTrashed(true);
  var url = 'https://drive.google.com/file/d/' + pdf.getId() + '/view';
  sheet_('docs').appendRow([id, '驗收單', name + '.pdf', url, pdf.getId(), nowIso_()]);
  return { name: name + '.pdf', url: url };
}

/* ============ 調撥收貨 ============ */

// 目的地收貨確認：依實收數量加到目的地；和出貨數不同的品項記在操作紀錄，並回傳差異
function receiveTransfer_(id, counts, who) {
  var data = rows_('sessions'), idx = -1;
  for (var i = 0; i < data.length; i++) if (String(data[i][0]) === String(id)) { idx = i; break; }
  if (idx < 0) throw new Error('找不到這張單');
  var s = sessionObj_(data[idx], transferInIds_());
  if (s['類型'] !== '調撥') throw new Error('只有調撥單需要收貨確認');
  if (s['狀態'] !== '已確認') throw new Error('出貨地點還沒確認出貨');
  if (s['收貨時間']) throw new Error('這張調撥單已經收貨確認過了');
  var shipped = sessionTotals_(id).totals, P = {};
  loadProducts_().forEach(function (p) { P[p.c] = p; });
  var t = nowIso_(), date = t.slice(0, 10), out = [], diffs = [];
  var codes = {};
  Object.keys(shipped).forEach(function (c) { codes[c] = 1; });
  Object.keys(counts).forEach(function (c) { codes[c] = 1; });
  Object.keys(codes).forEach(function (c) {
    var got = Math.max(0, Math.round(Number(counts[c] != null ? counts[c] : shipped[c]) || 0)), sent = shipped[c] || 0, p = P[c] || {};
    if (got) out.push([id, date, '調撥入', s['目的地'], c, p.n || '', p.v || '', got, who, t]);
    if (got !== sent) diffs.push((p.n || c) + ' 出貨 ' + sent + '、收到 ' + got);
  });
  if (out.length) {
    var lsh = sheet_('ledger'), ls = lsh.getLastRow() + 1;
    lsh.getRange(ls, 5, out.length, 1).setNumberFormat('@');
    lsh.getRange(ls, 1, out.length, out[0].length).setValues(out);
  }
  ensureHeader_('sessions');
  sheet_('sessions').getRange(idx + 2, 14, 1, 3).setValues([[t, who, t]]);
  log_('調撥收貨', id, s['地點'] + '→' + s['目的地'] + '，' + (diffs.length ? '數量不符：' + diffs.join('；') : '數量相符'));
  return { received: out.length, diffs: diffs };
}

/* ============ 庫存查詢 ============ */

function stockView_(loc) {
  if (!loc) throw new Error('請選地點');
  var bd = breakdown_(loc), salesLast = '';
  rows_('sales').forEach(function (r) { if (String(r[1]).trim() === String(loc)) { var d = day_(r[0]); if (d > salesLast) salesLast = d; } });
  var tinIds = transferInIds_(), pending = [], transit = [];
  rows_('sessions').forEach(function (r) {
    var o = sessionObj_(r, tinIds);
    if (o['地點'] !== loc && o['目的地'] !== loc) return;
    if (o['狀態'] !== '已確認') pending.push({ id: o['單號'], type: o['類型'], date: day_(o['作業日期']), from: o['地點'], to: o['目的地'] });
    else if (o['類型'] === '調撥' && !o['收貨時間']) transit.push({ id: o['單號'], from: o['地點'], to: o['目的地'], date: day_(o['作業日期']), items: sessionTotals_(o['單號']).totals });
  });
  return { items: bd.items, lastCount: bd.lastCount, salesLast: salesLast, pending: pending, transit: transit };
}

/* ============ 退貨單 ============ */

function makeReturnPdf_(id, s, totals, P, person, t) {
  var d = day_(s['作業日期']), vendor = s['廠商'] || '';
  var name = '退貨單_' + d.replace(/-/g, '') + '_' + vendor + '_' + id;
  var book = breakdown_(s['地點'], id).items, people = {};
  rows_('scans').forEach(function (r) { if (String(r[1]) === String(id) && Number(r[6])) people[String(r[3] || '')] = 1; });
  var codes = Object.keys(totals).sort(), qty = 0, buyAmt = 0, conQty = 0;
  var cells = [['產品編號', '品名', '產品別', '帳面', '退貨數量', '進貨單價', '金額']];
  codes.forEach(function (c) {
    var p = P[c] || {}, q = totals[c], cost = Number(p.pc || 0), b = (book[c] || {}).exp || 0;
    qty += q; if (p.t === '買斷') buyAmt += cost * q; else conQty += q;
    cells.push([c, p.n || '', p.t || '', String(b), String(q), cost ? money_(cost) : '', cost ? money_(cost * q) : '']);
  });
  var doc = DocumentApp.create(name), body = doc.getBody();
  body.setMarginTop(36).setMarginBottom(36).setMarginLeft(36).setMarginRight(36);
  body.appendParagraph('六福棲蘭明池 商品退貨單').setHeading(DocumentApp.ParagraphHeading.HEADING1).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  styleTable_(body.appendTable([
    ['退貨單號', id, '廠商', vendor],
    ['退貨日期', d, '退貨地點', s['地點'] || ''],
    ['退貨人', Object.keys(people).join('、') || '—', '品項／件數', codes.length + ' 項／' + qty + ' 件'],
    ['確認人', person || '', '確認時間', String(t).replace('T', ' ').slice(0, 16)]
  ]), 10, false);
  if (s['備註']) body.appendParagraph('備註：' + s['備註']).setSpacingBefore(6);
  styleTable_(body.appendTable(cells), 8, true);
  if (buyAmt) body.appendParagraph('買斷品退貨金額（依進貨單價）：' + money_(buyAmt)).setBold(true).setSpacingBefore(8);
  if (conQty) body.appendParagraph('寄售品退回 ' + conQty + ' 件：不計金額，自寄售庫存扣除。').setSpacingBefore(4);
  body.appendParagraph('本單由點收盤點工具於退貨確認時產生。退貨人與確認人即為確認紀錄，不另簽名。')
    .setFontSize(8).setForegroundColor('#666666').setSpacingBefore(12);
  doc.saveAndClose();
  var docFile = DriveApp.getFileById(doc.getId());
  var pdf = docsFolder_().createFile(docFile.getAs('application/pdf').setName(name + '.pdf'));
  docFile.setTrashed(true);
  var url = 'https://drive.google.com/file/d/' + pdf.getId() + '/view';
  sheet_('docs').appendRow([id, '退貨單', name + '.pdf', url, pdf.getId(), nowIso_()]);
  return { name: name + '.pdf', url: url };
}

/* ============ 盤差單 ============ */

function makeVariancePdf_(id, s, vr, person, t) {
  var cd = day_(s['作業日期']);
  var name = '盤差單_' + cd.replace(/-/g, '') + '_' + s['地點'] + '_' + id;
  var doc = DocumentApp.create(name), body = doc.getBody();
  body.setMarginTop(36).setMarginBottom(36).setMarginLeft(36).setMarginRight(36);
  body.appendParagraph('六福棲蘭明池 盤點差異單').setHeading(DocumentApp.ParagraphHeading.HEADING1).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  var counters = {}, recounters = {};
  vr.forEach(function (r) { String(r[14] || '').split('、').forEach(function (x) { if (x) counters[x] = 1; }); if (r[15]) recounters[r[15]] = 1; });
  styleTable_(body.appendTable([
    ['盤點單號', id, '盤點地點', s['地點'] || ''],
    ['盤點日期', cd, '差異品項', vr.length + ' 項'],
    ['盤點人（區域）', Object.keys(counters).join('、') || '—', '複盤人', Object.keys(recounters).join('、') || '—'],
    ['結案人', person || '', '結案時間', String(t).replace('T', ' ').slice(0, 16)]
  ]), 10, false);
  var head = ['產品編號', '品名', '廠商', '產品別', '帳面', '實盤', '差異', '進貨單價', '差異金額', '原因', '盤點人'];
  var cells = [head].concat(vr.map(function (r) {
    return [r[4], r[5], r[3], r[6], String(r[7]), String(r[8]), r[9] > 0 ? '+' + r[9] : String(r[9]),
      r[10] === '' ? '' : money_(r[10]), r[11] === '' ? '' : money_(r[11]), r[13], r[14] + (r[15] ? '；複盤 ' + r[15] : '')];
  }));
  styleTable_(body.appendTable(cells), 8, true);
  // 小計：寄售短少依廠商（付給廠商）、買斷短少（存貨損失）、多出（待查明）
  var byVendor = {}, loss = 0, lossQty = 0, over = 0;
  vr.forEach(function (r) {
    var d = Number(r[9]), amt = Number(r[11] || 0);
    if (d > 0) { over += d; return; }
    if (r[6] === '寄售') { var v = r[3] || '（無廠商）'; byVendor[v] = byVendor[v] || { q: 0, a: 0 }; byVendor[v].q += -d; byVendor[v].a += -amt; }
    else { loss += -amt; lossQty += -d; }
  });
  var vk = Object.keys(byVendor);
  if (vk.length) {
    body.appendParagraph('寄售品盤損：依進貨單價付給廠商').setHeading(DocumentApp.ParagraphHeading.HEADING3);
    styleTable_(body.appendTable([['廠商', '短少件數', '應付金額']].concat(vk.map(function (v) { return [v, String(byVendor[v].q), money_(byVendor[v].a)]; }))), 9, true);
  }
  if (lossQty) body.appendParagraph('買斷品盤損：短少 ' + lossQty + ' 件，存貨損失 ' + money_(loss) + '（會計科目待財務確認）。').setBold(true).setSpacingBefore(8);
  if (over) body.appendParagraph('盤盈（多出）' + over + ' 件：不計金額，查明原因後再處理。').setSpacingBefore(4);
  body.appendParagraph('本單由點收盤點工具於盤點結案時產生。盤點人、複盤人與結案人即為確認紀錄，不另簽名。')
    .setFontSize(8).setForegroundColor('#666666').setSpacingBefore(12);
  doc.saveAndClose();
  var docFile = DriveApp.getFileById(doc.getId());
  var pdf = docsFolder_().createFile(docFile.getAs('application/pdf').setName(name + '.pdf'));
  docFile.setTrashed(true);
  var url = 'https://drive.google.com/file/d/' + pdf.getId() + '/view';
  sheet_('docs').appendRow([id, '盤差單', name + '.pdf', url, pdf.getId(), nowIso_()]);
  return { name: name + '.pdf', url: url };
}

/* ============ 通知信 ============ */

// 建立「通知設定」分頁（已存在就只補缺少的事件，不動你填的內容）與每天 18:00 的彙整排程
function setupNotifications() {
  var sh = sheet_('notify');
  var have = {};
  rows_('notify').forEach(function (r) { have[String(r[1])] = 1; });
  NOTIFY_EVENTS_.forEach(function (e) {
    if (have[e[0]]) return;
    sh.appendRow([false, e[0], '', e[1], e[2]]);
  });
  var n = sh.getLastRow();
  if (n > 1) {
    try { sh.getRange(2, 1, n - 1, 1).insertCheckboxes(); } catch (e) {}
    try {
      var rule = SpreadsheetApp.newDataValidation().requireValueInList(['即時', '每日彙整'], true).build();
      sh.getRange(2, 4, n - 1, 1).setDataValidation(rule);
    } catch (e) {}
  }
  try { sh.setColumnWidth(2, 140); sh.setColumnWidth(3, 320); sh.setColumnWidth(5, 380); } catch (e) {}
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyDigest') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(18).inTimezone('Asia/Taipei').create();
  try { MailApp.getRemainingDailyQuota(); } catch (e) {}
  return '通知設定完成：到「通知設定」分頁勾選啟用、填收件人。';
}

function notifyRules_() {
  var m = {};
  rows_('notify').forEach(function (r) {
    var on = r[0] === true || String(r[0]).toUpperCase() === 'TRUE';
    var to = String(r[2] || '').split(/[,，;；\s]+/).map(function (x) { return x.trim(); }).filter(function (x) { return x.indexOf('@') > 0; });
    m[String(r[1])] = { on: on && to.length > 0, to: to.join(','), mode: String(r[3] || '即時') };
  });
  return m;
}

// 依設定寄信：沒勾啟用或沒填收件人就不寄；「每日彙整」先放進佇列，18:00 一起寄
function notify_(event, subject, lines) {
  var rule = notifyRules_()[event];
  if (!rule || !rule.on) return false;
  var body = lines.filter(function (x) { return x !== '' && x != null; }).join('\n');
  if (rule.mode === '每日彙整') { sheet_('notifyQueue').appendRow([nowIso_(), event, subject, body]); return true; }
  MailApp.sendEmail({ to: rule.to, subject: '[棲蘭明池點收盤點] ' + event + '：' + subject, body: body + '\n\n— 點收盤點工具自動通知。要調整通知，請到試算表「通知設定」分頁。' });
  return true;
}

// 每天 18:00：寄出佇列裡的「每日彙整」通知，並檢查逾期未入帳的驗收單、在途太久的調撥
function dailyDigest() {
  var rules = notifyRules_(), now = new Date(), items = {};
  var push = function (ev, subject, body) { (items[ev] = items[ev] || []).push('■ ' + subject + (body ? '\n' + body : '')); };
  rows_('notifyQueue').forEach(function (r) { push(String(r[1]), String(r[2]), String(r[3])); });
  var age = function (v) { var d = v instanceof Date ? v : new Date(String(v).replace(' ', 'T') + '+08:00'); return isNaN(d) ? 0 : (now - d) / 864e5; };
  var tinIds = transferInIds_();
  rows_('sessions').forEach(function (r) {
    var o = sessionObj_(r, tinIds);
    if (o['類型'] === '驗收' && o['狀態'] !== '已確認' && age(o['建立時間']) >= 2)
      push('驗收單逾期未入帳', o['廠商'] + ' ' + day_(o['作業日期']) + '（' + o['單號'] + '）', '建立人：' + o['建立人'] + '，已 ' + Math.floor(age(o['建立時間'])) + ' 天沒有確認入帳');
    if (o['類型'] === '調撥' && o['狀態'] === '已確認' && !o['收貨時間'] && age(o['確認時間']) >= 3)
      push('調撥在途未收貨', o['地點'] + ' → ' + o['目的地'] + '（' + o['單號'] + '）', '出貨：' + String(o['確認時間']).replace('T', ' ').slice(0, 16) + '，目的地還沒確認收貨');
  });
  var sent = 0;
  Object.keys(items).forEach(function (ev) {
    var rule = rules[ev];
    if (!rule || !rule.on) return;
    MailApp.sendEmail({ to: rule.to, subject: '[棲蘭明池點收盤點] 每日彙整｜' + ev + '（' + items[ev].length + ' 筆）',
      body: items[ev].join('\n\n') + '\n\n— 點收盤點工具每日 18:00 彙整。要調整通知，請到試算表「通知設定」分頁。' });
    sent++;
  });
  var q = sheet_('notifyQueue');
  if (q.getLastRow() > 1) q.getRange(2, 1, q.getLastRow() - 1, HEADERS.notifyQueue.length).clearContent();
  return sent;
}

function notifyFinalize_(id, s, type, res, receipt, vr, person, P, totals) {
  var head = ['單號：' + id, '地點：' + s['地點'] + (s['目的地'] ? ' → ' + s['目的地'] : ''), s['廠商'] ? '廠商：' + s['廠商'] : '', '確認人：' + (person || ''), res.doc ? 'PDF：' + res.doc.url : ''];
  if (type === '驗收') {
    var diffs = (receipt ? receipt.rows : []).filter(function (r) { return r[9]; }).map(function (r) { return '・' + r[5] + '：應收 ' + r[7] + '、實收 ' + r[8]; });
    notify_('驗收入帳', s['廠商'] + ' ' + day_(s['作業日期']), head.concat(['實收 ' + (receipt ? receipt.sum.recQty : 0) + ' 件' + (diffs.length ? '，' + diffs.length + ' 項數量不符：' : '，數量全部相符')], diffs.slice(0, 30)));
    if (res.autoIssues) notify_('自動標示未到貨', s['廠商'] + ' ' + res.autoIssues + ' 項', head.concat(['確認入帳時有 ' + res.autoIssues + ' 項數量和進貨單不同，已自動建立異常：'], diffs.slice(0, 30), ['請到工具的「異常清單」確認是真的沒到，還是漏點。']));
  } else if (type === '盤點') {
    var lines = (vr || []).map(function (r) { return '・' + r[5] + '：帳面 ' + r[7] + '、實盤 ' + r[8] + '（' + r[13] + '）'; });
    notify_('盤點結案', s['地點'] + (s['模式'] === '期初' ? ' 期初點收' : '') + (scopeList_(s).length ? '（' + scopeList_(s).join('、') + '）' : ''),
      head.concat([lines.length ? lines.length + ' 項有差異：' : '沒有差異'], lines.slice(0, 40)));
  } else if (type === '退貨') {
    var n = 0; Object.keys(totals).forEach(function (c) { n += totals[c]; });
    notify_('退貨入帳', s['廠商'] + ' ' + n + ' 件', head);
  }
}

function styleTable_(tb, size, header) {
  tb.setBorderColor('#999999');
  for (var r = 0; r < tb.getNumRows(); r++) {
    var row = tb.getRow(r);
    for (var c = 0; c < row.getNumCells(); c++) {
      var cell = row.getCell(c);
      cell.setPaddingTop(3).setPaddingBottom(3).setPaddingLeft(4).setPaddingRight(4);
      cell.editAsText().setFontSize(size);
      if (header && r === 0) { cell.setBackgroundColor('#e8ebe5'); cell.editAsText().setBold(true); }
    }
  }
}

// 盤點拆解：上次盤點之後，這個地點每個品項的進出
// 應有 = 上次盤點 + 進貨 + 調入 − 調出 − 退貨 − POS 銷售
function breakdown_(loc, excludeId) {
  // 每個品項各自以「最後一次盤點到它」的時間為起點（支援只盤部分品牌的輪流盤點）
  var last = null, lastBy = {};
  rows_('counts').forEach(function (r) {
    if (String(r[2]) !== String(loc) || String(r[0]) === String(excludeId)) return;
    var ct = r[9] instanceof Date ? iso_(r[9]) : String(r[9]), c = String(r[3]), it = { id: String(r[0]), time: ct, date: day_(r[1]) };
    if (!last || ct > last.time) last = it;
    if (!lastBy[c] || ct > lastBy[c].time) lastBy[c] = it;
  });
  var m = {};
  var get = function (c) { return m[c] = m[c] || { open: 0, recv: 0, tin: 0, tout: 0, ret: 0, sales: 0, exp: 0 }; };
  rows_('ledger').forEach(function (r) {
    if (String(r[3]) !== String(loc) || String(r[0]) === String(excludeId)) return;
    var c = String(r[4]), q = Number(r[7] || 0), wt = r[9] instanceof Date ? iso_(r[9]) : String(r[9]), x = get(c), lc = lastBy[c];
    if (lc && wt <= lc.time) { x.open += q; return; }
    var ty = r[2];
    if (ty === '驗收') x.recv += q; else if (ty === '調撥入') x.tin += q; else if (ty === '調撥出') x.tout += -q;
    else if (ty === '退貨') x.ret += -q; else x.open += q; // 盤差等其他調整
  });
  var sales = rows_('sales');
  if (sales.length) {
    var byBar = {}, byCode = {};
    loadProducts_().forEach(function (p) { byCode[p.c] = p.c; if (p.bc) byBar[p.bc] = p.c; });
    sales.forEach(function (r) {
      if (String(r[1]).trim() !== String(loc)) return;
      var k = String(r[2]).trim(), c = byCode[k] || byBar[k] || byBar[k.replace(/^0+/, '')] || k, q = Number(r[3] || 0), x = get(c);
      if (lastBy[c] && day_(r[0]) <= lastBy[c].date) x.open -= q; else x.sales += q;
    });
  }
  Object.keys(m).forEach(function (c) { var x = m[c]; x.exp = x.open + x.recv + x.tin - x.tout - x.ret - x.sales; });
  return { items: m, lastCount: last };
}

/* ============ 庫存 ============ */

// 帳面數 = 異動明細加總 − POS 銷售
function stockAll_() {
  var m = {};
  var put = function (loc, code, q) {
    if (!loc || !code) return;
    m[loc] = m[loc] || {};
    m[loc][code] = (m[loc][code] || 0) + q;
  };
  rows_('ledger').forEach(function (r) { put(String(r[3]), String(r[4]), Number(r[7] || 0)); });
  var sales = rows_('sales');
  if (sales.length) {
    var byBar = {}, byCode = {};
    loadProducts_().forEach(function (p) { byCode[p.c] = p.c; if (p.bc) byBar[p.bc] = p.c; });
    sales.forEach(function (r) {
      var k = String(r[2]).trim();
      var code = byCode[k] || byBar[k] || byBar[k.replace(/^0+/, '')] || k;
      put(String(r[1]).trim(), code, -Number(r[3] || 0));
    });
  }
  return m;
}

function stockFor_(loc) {
  var all = stockAll_()[loc] || {}, out = {};
  Object.keys(all).forEach(function (c) { if (all[c]) out[c] = all[c]; });
  return out;
}

function refreshStockSheet() {
  var all = stockAll_(), P = {};
  loadProducts_().forEach(function (p) { P[p.c] = p; });
  var rows = [];
  Object.keys(all).sort().forEach(function (loc) {
    Object.keys(all[loc]).sort().forEach(function (c) {
      var q = all[loc][c];
      if (q) rows.push([loc, c, (P[c] || {}).n || '', (P[c] || {}).v || '', q]);
    });
  });
  var tinIds = transferInIds_();
  rows_('sessions').forEach(function (r) {
    var o = sessionObj_(r, tinIds);
    if (o['類型'] !== '調撥' || o['狀態'] !== '已確認' || o['收貨時間']) return;
    var tt = sessionTotals_(o['單號']).totals;
    Object.keys(tt).forEach(function (c) { rows.push(['在途（' + o['地點'] + '→' + o['目的地'] + '，' + o['單號'] + '）', c, (P[c] || {}).n || '', (P[c] || {}).v || '', tt[c]]); });
  });
  var sh = sheet_('stock');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.stock.length).clearContent();
  if (rows.length) {
    sh.getRange(2, 2, rows.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
  sh.getRange(1, 7).setValue('更新時間：' + nowIso_());
}
