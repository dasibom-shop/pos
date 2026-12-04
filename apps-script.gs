/**
 * 다시봄 POS — 구글 시트 동기화 백엔드 (Google Apps Script)
 * =====================================================================
 *  쓰는 법 (약 5분)
 *  1. Google 스프레드시트를 새로 만들고 이름을 "다시봄 POS" 로 정합니다.
 *  2. 메뉴에서 [확장 프로그램] → [Apps Script] 를 엽니다.
 *  3. 이 파일 내용 전체를 Code.gs 에 붙여넣고 저장합니다.
 *  4. [배포] → [새 배포] → 유형: 웹 앱
 *       - 설명: 다시봄 POS
 *       - 다음 사용자로 실행: 나
 *       - 액세스 권한: 모든 사용자(Anyone)      ← 폰·태블릿에서 접속하려면 필수
 *  5. 배포 후 나오는 "웹 앱 URL"(.../exec)을 POS 관리자 → 동기화 화면에 붙여넣습니다.
 *
 *  시트는 처음 요청이 들어올 때 Products / Orders / Inventory / StockLogs / SyncLog
 *  다섯 개가 자동 생성됩니다.
 *  (스프레드시트에 붙이지 않고 독립 스크립트로 만들었다면, 첫 실행 시 시트를 새로 만들어
 *   그 ID를 스크립트 속성에 저장합니다.)
 *
 *  ■ 읽기(GET) 액션
 *   ?action=ping        연결 확인 + 시트별 건수
 *   ?action=products    품목
 *   ?action=orders      주문 (since=타임스탬프 로 그 이후만)
 *   ?action=inventory   지점별 재고 + 입출고 이력
 *   ?action=all         품목·주문·재고·이력을 한 번에 (POS 모니터링 새로고침용)
 *
 *  ■ 쓰기(POST) 액션 (text/plain + JSON 본문)
 *   products.save / products.replace, orders.push / order.upsert, order.status, order.delete,
 *   stock.push (재고 + 이력), inventory.save, stock.logs.push
 *
 *  ■ 지점 키 (접근 제어 · 2026-12-04)
 *   모든 요청에 key 파라미터가 필요합니다.  주소 끝에 붙여 씁니다.
 *     https://script.google.com/macros/s/…/exec?key=지점키
 *   · admin 키 : 전 지점 + 매입가(cost 계열) + 시트 ID 까지 전부 (예전과 똑같이 동작)
 *   · 지점 키   : 그 지점 주문·재고·이력만, 품목은 매입가·원가 계열을 빼고,
 *                 품목 저장(products.save/replace)은 할 수 없음
 *   · 키가 없거나 틀리면 데이터 대신 { ok:false, code:'unauthorized' } 만 돌려줍니다.
 *   · ping 은 키 없이도 되지만 그때는 건수·지점 정보를 내주지 않습니다.
 *
 *   키 값은 아래 CONFIG.ADMIN_KEY · CONFIG.BRANCH_KEYS 에 넣습니다.
 *   **이 값이 들어 있는 파일은 공개 저장소(GitHub)에 절대 올리지 마세요.**
 *   두 칸을 비워 두면 ① 스크립트 속성 KEYS_JSON ② 없으면 자동 생성 순서로 동작하고,
 *   편집기에서 showKeys() 를 실행하면 현재 키를 볼 수 있습니다.
 *
 *  ■ 주의
 *  - Products 시트에는 매입가(회원가)가 들어 있습니다. 이 시트는 절대 공유하지 마세요.
 *  - 액세스 권한이 "모든 사용자"이므로 URL과 키는 비밀번호처럼 다루세요.
 *    키가 새어 나가면 아래 지점 키 값을 바꾸고 [배포 → 배포 관리 → 새 버전] 으로 올리면
 *    기존 /exec URL 그대로 키만 교체됩니다(그 지점 폰의 주소만 새 키로 바꾸면 됩니다).
 * =====================================================================
 */

var CONFIG = {
  // 특정 스프레드시트에 고정하려면 ID를 넣으세요. 비워 두면 활성 시트(또는 자동 생성)를 씁니다.
  SPREADSHEET_ID: '',
  PRODUCTS_SHEET: 'Products',
  ORDERS_SHEET: 'Orders',
  INVENTORY_SHEET: 'Inventory',
  STOCK_SHEET: 'StockLogs',
  LOG_SHEET: 'SyncLog',
  MAX_ORDERS: 20000,
  MAX_STOCK_LOGS: 50000,

  // ── 지점 키 (비밀값) ─────────────────────────────────────────────────
  //  이 배포본에만 있는 값입니다. 공개 저장소(GitHub)·공유 문서에 올리지 마세요.
  //  비워 두면 스크립트 속성 KEYS_JSON → 자동 생성 순서로 동작합니다(편집기 showKeys()).
  ADMIN_KEY: '',
  BRANCH_KEYS: {
    'b-main': '',
    'b-dongtan': '',
    'b-cheoin': '',
    'b-hwaseong1': '',
    'b-online': ''
  }
};

var APP_NAME = 'dashibom-pos';
var APP_VERSION = '1.1.0';
/* 키를 자동 생성할 때 쓰는 지점 목록 (CONFIG.BRANCH_KEYS 가 비어 있을 때만) */
var BRANCH_IDS = ['b-main', 'b-dongtan', 'b-cheoin', 'b-hwaseong1', 'b-online'];
var KEYS_PROP = 'KEYS_JSON';
/* 지점 키 응답에서 지우는 매입가·원가 계열 필드 */
var COST_FIELDS = ['cost', 'costExample', 'costTotal', 'costItems'];

var PRODUCT_HEADERS = [
  'id', 'name', 'category', 'summary', 'points', 'ingredients', 'usage', 'caution',
  'image', 'price', 'cost', 'costExample', 'pv', 'stock', 'visible', 'soldout',
  'sort', 'updatedAt'
];

var ORDER_HEADERS = [
  'id', 'no', 'ts', 'datetime', 'branchId', 'branch', 'channel', 'payment',
  'customerName', 'customerPhone', 'address', 'memo',
  'itemsJson', 'itemsSummary', 'qty', 'subtotal',
  'discountType', 'discountValue', 'discountAmount', 'total',
  'costTotal', 'costItemsJson', 'status', 'statusUpdatedAt',
  'device', 'manager', 'updatedAt', 'syncedAt'
];

/* Inventory: 지점×품목 한 줄. key = branchId|productId */
var INVENTORY_HEADERS = [
  'key', 'branchId', 'branch', 'productId', 'name', 'qty', 'safetyQty', 'updatedAt'
];

/* StockLogs: 입출고 이력 한 줄 */
var STOCK_HEADERS = [
  'id', 'at', 'datetime', 'branchId', 'branch', 'productId', 'name', 'type',
  'qty', 'before', 'after', 'memo', 'orderId', 'orderNo', 'device', 'manager', 'syncedAt'
];

/* ============================ 진입점 ============================ */

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var action = p.action || 'all';
    var auth = auth_(p.key);

    /* 키를 넣었는데 틀리면 ping 이라도 데이터를 내주지 않는다. */
    if (auth.provided && auth.role === 'none') return deny_('unauthorized');
    if (action === 'ping' && auth.role === 'none') {
      /* 키 없는 ping 은 연결 확인만 — 건수·지점·시트 ID 는 내주지 않는다. */
      return json_({ ok: true, app: APP_NAME, version: APP_VERSION, serverTime: new Date().toISOString(), needKey: true });
    }
    if (auth.role === 'none') return deny_('unauthorized');

    var out = { ok: true, app: APP_NAME, version: APP_VERSION, serverTime: new Date().toISOString() };

    if (action === 'ping') {
      out.counts = countsFor_(auth);
    } else if (action === 'products') {
      out.products = productsFor_(auth);
    } else if (action === 'orders') {
      out.orders = ordersFor_(auth, p.since);
    } else if (action === 'inventory' || action === 'stock') {
      out.inventory = inventoryFor_(auth);
      out.stockLogs = stockLogsFor_(auth, p.since);
      out.counts = countsFor_(auth);
    } else if (action === 'all') {
      out.products = productsFor_(auth);
      out.orders = ordersFor_(auth, p.since);
      out.inventory = inventoryFor_(auth);
      out.stockLogs = stockLogsFor_(auth, p.since);
      out.counts = countsFor_(auth);
    } else {
      throw new Error('알 수 없는 action: ' + action);
    }
    return json_(out);
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    var body = parseBody_(e);
    var p = (e && e.parameter) || {};
    var action = body.action;
    // 키는 주소(?key=) 또는 본문(key) 어느 쪽에 있어도 된다.
    var auth = auth_(body.key || p.key);
    if (auth.role === 'none') return deny_('unauthorized');
    var result;

    if (action === 'products.save' || action === 'products.replace') {
      /* 품목·매입가는 전 지점 공통 → admin 키만 */
      if (auth.role !== 'admin') return deny_('forbidden');
      result = saveProducts_(body.products || [], action === 'products.replace');
    } else if (action === 'orders.push' || action === 'order.upsert') {
      var list = body.orders || (body.order ? [body.order] : []);
      var kept = filterOwnOrders_(list, auth);
      result = saveOrders_(kept.list);
      if (kept.skipped) result.skippedOther = kept.skipped;
    } else if (action === 'order.status') {
      if (!orderOwned_(body.id, auth)) return deny_('forbidden');
      result = updateOrderStatus_(body.id, body.status, body.updatedAt);
    } else if (action === 'order.delete') {
      if (!orderOwned_(body.id, auth)) return deny_('forbidden');
      result = deleteOrder_(body.id);
    } else if (action === 'stock.push' || action === 'inventory.save' || action === 'stock.logs.push') {
      var invRows = filterOwnRows_(body.inventory || [], auth);
      var logRows = filterOwnRows_(body.logs || body.stockLogs || [], auth);
      var invRes = invRows.list.length ? saveInventory_(invRows.list) : { created: 0, updated: 0 };
      var logRes = logRows.list.length ? saveStockLogs_(logRows.list, auth.role === 'admin' ? '' : auth.branchId) : { created: 0, updated: 0 };
      var invTotal = auth.role === 'admin'
        ? (invRes.total != null ? invRes.total : readInventory_().length)
        : countInventory_(auth.branchId);
      var logTotal = auth.role === 'admin'
        ? (logRes.total != null ? logRes.total : readStockLogs_().length)
        : countStockLogs_(auth.branchId);
      result = {
        inventory: invTotal,
        inventoryCreated: invRes.created || 0,
        inventoryUpdated: invRes.updated || 0,
        stockLogs: logTotal,
        logsCreated: logRes.created || 0,
        logsUpdated: logRes.updated || 0
      };
      if (invRows.skipped + logRows.skipped) result.skippedOther = invRows.skipped + logRows.skipped;
    } else {
      throw new Error('알 수 없는 action: ' + action);
    }
    result.ok = true;
    result.serverTime = new Date().toISOString();
    return json_(result);
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) { /* noop */ }
  }
}

/** CORS 프리플라이트 대응(Apps Script는 OPTIONS를 직접 처리하지 않지만, 호출되면 빈 응답) */
function doOptions() {
  return ContentService.createTextOutput('').setMimeType(ContentService.MimeType.TEXT);
}

/** 시트를 미리 만들어 두고 싶을 때 편집기에서 한 번 실행 */
function setup() {
  ensureProducts_();
  ensureOrders_();
  ensureInventory_();
  ensureStockLogs_();
  ensureLog_();
  log_('setup', '시트 초기화');
  return 'Products / Orders / Inventory / StockLogs / SyncLog 시트를 준비했습니다.';
}

/** 브라우저에서 URL을 열었을 때 동작 확인용 (배포 후 주소창에 ?action=ping) */
function testConnection() {
  return counts_();
}

/* ============================ 지점 키 (접근 제어) ============================ */

/**
 * 키 저장 순서
 *   ① CONFIG.ADMIN_KEY · CONFIG.BRANCH_KEYS  ← 이 배포본에만 넣는 값 (공개 저장소 업로드 금지)
 *   ② 스크립트 속성 KEYS_JSON  = {"admin":"…","branches":{"b-dongtan":"…"}}
 *   ③ 위 둘이 비어 있으면 자동 생성해 스크립트 속성에 저장 (SyncLog 에 기록)
 */
function keys_() {
  var c = CONFIG || {};
  var bids = Object.keys((c && c.BRANCH_KEYS) || {});
  if (c.ADMIN_KEY && bids.length) {
    var fixed = { admin: String(c.ADMIN_KEY), branches: {} };
    bids.forEach(function (bid) { fixed.branches[bid] = String(c.BRANCH_KEYS[bid]); });
    return fixed;
  }

  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty(KEYS_PROP);
  if (raw) {
    try {
      var o = JSON.parse(raw);
      if (o && o.admin && o.branches && Object.keys(o.branches).length) {
        return { admin: String(o.admin), branches: o.branches };
      }
    } catch (e) { /* 깨진 값이면 아래에서 다시 만든다 */ }
  }

  var store = { admin: newKey_(), branches: {} };
  BRANCH_IDS.forEach(function (bid) { store.branches[bid] = newKey_(); });
  props.setProperty(KEYS_PROP, JSON.stringify(store));
  log_('keys.generate', 'CONFIG 키가 비어 있어 자동 생성 — 편집기에서 showKeys() 로 확인');
  return store;
}

function newKey_() {
  var uuid = '';
  try { uuid = String(Utilities.getUuid() || ''); } catch (e) { uuid = ''; }
  var hex = uuid.replace(/[^0-9a-fA-F]/g, '').toLowerCase();
  while (hex.length < 32) hex += Math.floor(Math.random() * 16).toString(16);
  return 'dbk_' + hex.slice(0, 32);
}

/** 길이까지 맞춰 비교(값이 빨리 새지 않게) */
function keyEquals_(a, b) {
  var x = String(a == null ? '' : a), y = String(b == null ? '' : b);
  if (!x || x.length !== y.length) return false;
  var diff = 0;
  for (var i = 0; i < x.length; i++) diff |= (x.charCodeAt(i) ^ y.charCodeAt(i));
  return diff === 0;
}

/** key → { role:'admin'|'branch'|'none', branchId, provided } */
function auth_(rawKey) {
  var k = String(rawKey == null ? '' : rawKey).trim();
  if (!k) return { role: 'none', branchId: '', provided: false };
  var store = keys_();
  if (store.admin && keyEquals_(k, store.admin)) return { role: 'admin', branchId: '', provided: true };
  var branches = store.branches || {};
  var ids = Object.keys(branches);
  for (var i = 0; i < ids.length; i++) {
    if (branches[ids[i]] && keyEquals_(k, branches[ids[i]])) {
      return { role: 'branch', branchId: String(ids[i]), provided: true };
    }
  }
  return { role: 'none', branchId: '', provided: true };
}

/** 거부 응답 — 데이터는 한 줄도 싣지 않는다 */
function deny_(code) {
  return json_({ ok: false, code: code || 'unauthorized' });
}

/* ---- 권한별 읽기 ---- */

function stripCostFields_(o) {
  var out = {};
  for (var k in o) { if (o.hasOwnProperty(k) && COST_FIELDS.indexOf(k) < 0) out[k] = o[k]; }
  return out;
}

function productsFor_(auth) {
  var list = readProducts_();
  if (auth.role === 'admin') return list;
  return list.map(stripCostFields_);
}

function ordersFor_(auth, since) {
  var list = readOrders_(since);
  if (auth.role === 'admin') return list;
  var own = String(auth.branchId || '');
  return list.filter(function (o) { return String(o.branchId || '') === own; }).map(stripCostFields_);
}

function inventoryFor_(auth) {
  var list = readInventory_();
  if (auth.role === 'admin') return list;
  var own = String(auth.branchId || '');
  return list.filter(function (r) { return String(r.branchId || '') === own; });
}

function stockLogsFor_(auth, since) {
  var list = readStockLogs_(since);
  if (auth.role === 'admin') return list;
  var own = String(auth.branchId || '');
  return list.filter(function (l) { return String(l.branchId || '') === own; });
}

function countInventory_(branchId) {
  var own = String(branchId || '');
  return readInventory_().filter(function (r) { return String(r.branchId || '') === own; }).length;
}

function countStockLogs_(branchId) {
  var own = String(branchId || '');
  return readStockLogs_().filter(function (l) { return String(l.branchId || '') === own; }).length;
}

function countsFor_(auth) {
  if (auth.role === 'admin') return counts_();
  var own = String(auth.branchId || '');
  return {
    products: readProducts_().length,
    orders: readOrders_().filter(function (o) { return String(o.branchId || '') === own; }).length,
    inventory: countInventory_(own),
    stockLogs: countStockLogs_(own)
  };
}

/* ---- 권한별 쓰기 가드 ---- */

/** Orders 시트의 id → branchId */
function orderBranchMap_() {
  var sh = ensureOrders_();
  var last = sh.getLastRow();
  var map = {};
  if (last < 2) return map;
  var col = ORDER_HEADERS.indexOf('branchId') + 1;   // branchId 열
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  var brs = sh.getRange(2, col, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    var id = String(ids[i][0] || '').trim();
    if (id) map[id] = String(brs[i][0] || '');
  }
  return map;
}

/** 이 주문을 이 키로 손대도 되는가 (없는 주문은 기존처럼 0건 응답) */
function orderOwned_(id, auth) {
  if (auth.role === 'admin') return true;
  var key = String(id || '').trim();
  if (!key) return true;
  var owners = orderBranchMap_();
  if (!owners.hasOwnProperty(key)) return true;
  return String(owners[key] || '') === String(auth.branchId || '');
}

/** 지점 키로 들어온 주문 중 그 지점 것만 남긴다(다른 지점 주문은 버리고 센다) */
function filterOwnOrders_(list, auth) {
  var arr = list || [];
  if (auth.role === 'admin') return { list: arr, skipped: 0 };
  var own = String(auth.branchId || '');
  var owners = orderBranchMap_();
  var out = [], skipped = 0;
  arr.forEach(function (o) {
    if (!o || !o.id) { out.push(o); return; }      // id 없는 건은 저장 단계에서 걸러진다
    var id = String(o.id);
    if (owners.hasOwnProperty(id)) {
      if (String(owners[id] || '') === own) out.push(o); else skipped++;
      return;
    }
    if (String(o.branchId || '') === own) out.push(o); else skipped++;
  });
  return { list: out, skipped: skipped };
}

/** 지점 키로 들어온 재고·이력 중 그 지점 것만 남긴다 */
function filterOwnRows_(rows, auth) {
  var arr = rows || [];
  if (auth.role === 'admin') return { list: arr, skipped: 0 };
  var own = String(auth.branchId || '');
  var out = [], skipped = 0;
  arr.forEach(function (r) {
    if (!r) return;
    if (String(r.branchId || '') === own) out.push(r); else skipped++;
  });
  return { list: out, skipped: skipped };
}

/* ---- 편집기에서 한 번 실행하는 도우미 ---- */

/** 지금 쓰이고 있는 키를 실행 로그에 찍는다. */
function showKeys() {
  var store = keys_();
  var lines = ['admin: ' + store.admin];
  Object.keys(store.branches || {}).forEach(function (bid) { lines.push(bid + ': ' + store.branches[bid]); });
  var text = lines.join('\n');
  log_('keys.show', '키 확인');
  try { Logger.log(text); } catch (e) { /* noop */ }
  return text;
}

/** 지점별 POS 링크와 키 붙은 동기화 주소를 실행 로그에 찍는다. */
function showBranchLinks() {
  var store = keys_();
  var base = '';
  try { base = String(ScriptApp.getService().getUrl() || ''); } catch (e) { base = ''; }
  var names = { 'b-main': '다시봄 admin', 'b-dongtan': '강화점', 'b-cheoin': '용인본점', 'b-hwaseong1': '화성 1호점', 'b-online': '온라인몰' };
  var lines = ['admin(전 지점·매입가): ' + base + '?key=' + store.admin];
  Object.keys(store.branches || {}).forEach(function (bid) {
    lines.push((names[bid] || bid) + ': ' + base + '?key=' + store.branches[bid]);
  });
  var text = lines.join('\n');
  try { Logger.log(text); } catch (e) { /* noop */ }
  return text;
}

/** 키를 새로 만들고 싶을 때: 실행 후 showKeys() 로 확인 (자동 생성 키만 지운다) */
function resetKeys() {
  PropertiesService.getScriptProperties().deleteProperty(KEYS_PROP);
  var store = keys_();
  log_('keys.reset', '키 새로 만듦');
  return '키를 새로 만들었습니다. showKeys() 로 확인하세요. (CONFIG 에 값을 넣었다면 CONFIG 값이 그대로 쓰입니다)';
}

/* ============================ 응답·요청 ============================ */

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function parseBody_(e) {
  if (!e || !e.postData || !e.postData.contents) throw new Error('요청 본문이 비어 있습니다.');
  var text = e.postData.contents;
  try {
    return JSON.parse(text);
  } catch (err) {
    throw new Error('JSON 본문을 해석할 수 없습니다.');
  }
}

/* ============================ 스프레드시트 ============================ */

function ss_() {
  if (CONFIG.SPREADSHEET_ID) return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  var active = null;
  try { active = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { active = null; }
  if (active) return active;

  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e2) { /* 아래에서 새로 만든다 */ }
  }
  var created = SpreadsheetApp.create('다시봄 POS 동기화');
  props.setProperty('SPREADSHEET_ID', created.getId());
  return created;
}

function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    var width = Math.max(headers.length, sh.getLastColumn());
    var first = sh.getRange(1, 1, 1, width).getValues()[0];
    var same = true;
    for (var i = 0; i < headers.length; i++) {
      if (String(first[i] || '') !== headers[i]) { same = false; break; }
    }
    if (!same) {
      sh.insertRowBefore(1);
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

function ensureProducts_() { return sheet_(CONFIG.PRODUCTS_SHEET, PRODUCT_HEADERS); }
function ensureOrders_() { return sheet_(CONFIG.ORDERS_SHEET, ORDER_HEADERS); }
function ensureInventory_() { return sheet_(CONFIG.INVENTORY_SHEET, INVENTORY_HEADERS); }
function ensureStockLogs_() { return sheet_(CONFIG.STOCK_SHEET, STOCK_HEADERS); }
function ensureLog_() { return sheet_(CONFIG.LOG_SHEET, ['at', 'action', 'detail']); }

function readRows_(sh, keyField) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var width = sh.getLastColumn();
  var values = sh.getRange(2, 1, last - 1, width).getValues();
  var head = sh.getRange(1, 1, 1, width).getValues()[0].map(String);
  var kf = keyField || 'id';
  return values.map(function (row) {
    var o = {};
    for (var i = 0; i < head.length; i++) if (head[i]) o[head[i]] = row[i];
    return o;
  }).filter(function (o) { return String(o[kf] || '').trim() !== ''; });
}

function indexById_(sh) {
  var last = sh.getLastRow();
  var map = {};
  if (last < 2) return map;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    var id = String(ids[i][0] || '').trim();
    if (id) map[id] = i + 2; // 실제 시트 행 번호
  }
  return map;
}

/* ============================ Products ============================ */

function readProducts_() {
  var sh = ensureProducts_();
  return readRows_(sh).map(productFromRow_);
}

function productFromRow_(r) {
  return {
    id: String(r.id || ''),
    name: String(r.name || ''),
    category: String(r.category || ''),
    summary: String(r.summary || ''),
    points: String(r.points || '').split('\n').filter(function (x) { return String(x).trim() !== ''; }),
    ingredients: String(r.ingredients || ''),
    usage: String(r.usage || ''),
    caution: String(r.caution || ''),
    image: String(r.image || ''),
    price: num_(r.price),
    cost: num_(r.cost),
    costExample: isY_(r.costExample),
    pv: r.pv === '' || r.pv === null ? '' : String(r.pv),
    stock: num_(r.stock),
    visible: !isN_(r.visible),
    soldout: isY_(r.soldout),
    sort: num_(r.sort),
    updatedAt: num_(r.updatedAt)
  };
}

function productToRow_(p, existing) {
  var prev = existing || {};
  var row = {};
  row.id = String(p.id || prev.id || '');
  row.name = p.name != null ? String(p.name) : String(prev.name || '');
  row.category = p.category != null ? String(p.category) : String(prev.category || '');
  row.summary = p.summary != null ? String(p.summary) : String(prev.summary || '');
  row.points = p.points != null
    ? (Array.isArray(p.points) ? p.points.join('\n') : String(p.points))
    : String(prev.points || '');
  row.ingredients = p.ingredients != null ? String(p.ingredients) : String(prev.ingredients || '');
  row.usage = p.usage != null ? String(p.usage) : String(prev.usage || '');
  row.caution = p.caution != null ? String(p.caution) : String(prev.caution || '');
  row.image = p.image != null ? String(p.image) : String(prev.image || '');
  row.price = p.price != null && p.price !== '' ? num_(p.price) : num_(prev.price);
  row.cost = p.cost != null && p.cost !== '' ? num_(p.cost) : num_(prev.cost);
  row.costExample = p.costExample != null
    ? (isY_(p.costExample) ? 'Y' : 'N')
    : (prev.costExample != null ? String(prev.costExample) : 'N');
  row.pv = p.pv != null ? String(p.pv) : String(prev.pv || '');
  row.stock = p.stock != null && p.stock !== '' ? num_(p.stock) : num_(prev.stock);
  row.visible = p.visible != null ? (p.visible === false || p.visible === 'N' ? 'N' : 'Y')
    : (prev.visible != null ? String(prev.visible) : 'Y');
  row.soldout = p.soldout != null ? (isY_(p.soldout) ? 'Y' : 'N')
    : (prev.soldout != null ? String(prev.soldout) : 'N');
  row.sort = p.sort != null && p.sort !== '' ? num_(p.sort) : num_(prev.sort);
  row.updatedAt = num_(p.updatedAt) || Date.now();
  return row;
}

function saveProducts_(products, replaceMissing) {
  var sh = ensureProducts_();
  var map = indexById_(sh);
  var rows = [];
  var created = 0, updated = 0, skipped = 0;

  products.forEach(function (p) {
    if (!p || !p.id) { skipped++; return; }
    var rowNum = map[String(p.id)];
    if (rowNum) {
      var existing = rowToObject_(sh, rowNum, PRODUCT_HEADERS);
      var merged = productToRow_(p, existing);
      writeRow_(sh, rowNum, merged, PRODUCT_HEADERS);
      updated++;
    } else {
      var fresh = productToRow_(p, null);
      rows.push(fresh);
      created++;
    }
  });

  if (rows.length) {
    var start = sh.getLastRow() + 1;
    sh.getRange(start, 1, rows.length, PRODUCT_HEADERS.length)
      .setValues(rows.map(function (r) { return headersToValues_(r, PRODUCT_HEADERS); }));
  }
  if (replaceMissing) {
    // 시트에만 있고 전달되지 않은 품목은 숨김 처리(삭제하지 않음)
    var sent = {};
    products.forEach(function (p) { if (p && p.id) sent[String(p.id)] = true; });
    readRows_(sh).forEach(function (r) {
      if (!sent[String(r.id)]) {
        var rowNum2 = map[String(r.id)];
        if (rowNum2) {
          var ex = rowToObject_(sh, rowNum2, PRODUCT_HEADERS);
          ex.visible = 'N';
          writeRow_(sh, rowNum2, ex, PRODUCT_HEADERS);
        }
      }
    });
  }
  log_('products.save', 'created=' + created + ' updated=' + updated + ' skipped=' + skipped);
  return { updated: updated, created: created, skipped: skipped, total: readRows_(sh).length };
}

/* ============================ Orders ============================ */

function readOrders_(since) {
  var sh = ensureOrders_();
  var rows = readRows_(sh);
  var sinceNum = num_(since);
  return rows.map(orderFromRow_).filter(function (o) {
    if (!sinceNum) return true;
    return num_(o.updatedAt) >= sinceNum;
  });
}

function orderFromRow_(r) {
  var items = [];
  try { items = JSON.parse(String(r.itemsJson || '[]')); } catch (e) { items = []; }
  var costItems = null;
  try { costItems = JSON.parse(String(r.costItemsJson || 'null')); } catch (e2) { costItems = null; }
  return {
    id: String(r.id || ''),
    no: String(r.no || ''),
    ts: num_(r.ts),
    datetime: String(r.datetime || ''),
    branchId: String(r.branchId || ''),
    branchName: String(r.branch || ''),
    branch: String(r.branch || ''),
    channel: String(r.channel || ''),
    payment: String(r.payment || ''),
    customer: {
      name: String(r.customerName || ''),
      phone: String(r.customerPhone || ''),
      address: String(r.address || ''),
      memo: String(r.memo || '')
    },
    items: items,
    itemsSummary: String(r.itemsSummary || ''),
    subtotal: num_(r.subtotal),
    discount: {
      type: String(r.discountType || 'none'),
      value: num_(r.discountValue),
      amount: num_(r.discountAmount)
    },
    total: num_(r.total),
    costTotal: num_(r.costTotal),
    costItems: costItems,
    status: String(r.status || 'received'),
    statusUpdatedAt: num_(r.statusUpdatedAt),
    device: String(r.device || ''),
    manager: String(r.manager || ''),
    updatedAt: num_(r.updatedAt) || num_(r.ts),
    syncedAt: num_(r.syncedAt)
  };
}

function orderToRow_(o, existing) {
  var prev = existing || {};
  var cust = o.customer || {};
  var items = Array.isArray(o.items) ? o.items : [];
  var qty = 0;
  var summary = items.map(function (it) {
    var q = Math.max(1, num_(it.qty));
    qty += q;
    return String(it.name || '') + ' x' + q;
  }).join(' | ');

  var discount = o.discount || {};
  var now = Date.now();

  return {
    id: String(o.id || prev.id || ''),
    no: String(o.no || prev.no || ''),
    ts: num_(o.ts) || num_(prev.ts) || now,
    datetime: fmtDateTime_(num_(o.ts) || num_(prev.ts) || now),
    branchId: o.branchId != null ? String(o.branchId) : String(prev.branchId || ''),
    branch: (o.branchName || o.branch) != null ? String(o.branchName || o.branch) : String(prev.branch || ''),
    channel: String(o.channel || prev.channel || ''),
    payment: String(o.payment || prev.payment || ''),
    customerName: cust.name != null ? String(cust.name) : String(prev.customerName || ''),
    customerPhone: cust.phone != null ? String(cust.phone) : String(prev.customerPhone || ''),
    address: cust.address != null ? String(cust.address) : String(prev.address || ''),
    memo: cust.memo != null ? String(cust.memo) : String(prev.memo || ''),
    itemsJson: JSON.stringify(items),
    itemsSummary: summary,
    qty: qty,
    subtotal: num_(o.subtotal != null ? o.subtotal : prev.subtotal),
    discountType: String(discount.type || prev.discountType || 'none'),
    discountValue: num_(discount.value != null ? discount.value : prev.discountValue),
    discountAmount: num_(discount.amount != null ? discount.amount : prev.discountAmount),
    total: num_(o.total != null ? o.total : prev.total),
    costTotal: num_(o.costTotal != null ? o.costTotal : prev.costTotal),
    costItemsJson: JSON.stringify(o.costItems != null ? o.costItems : (prev.costItemsJson || null)),
    status: String(o.status || prev.status || 'received'),
    statusUpdatedAt: num_(o.updatedAt) || num_(prev.statusUpdatedAt) || now,
    device: String(o.device || prev.device || ''),
    manager: String(o.manager || prev.manager || ''),
    updatedAt: num_(o.updatedAt) || now,
    syncedAt: now
  };
}

function saveOrders_(orders) {
  var sh = ensureOrders_();
  var map = indexById_(sh);
  var newRows = [];
  var created = 0, updated = 0, kept = 0, skipped = 0;

  orders.forEach(function (o) {
    if (!o || !o.id) { skipped++; return; }
    var rowNum = map[String(o.id)];
    if (rowNum) {
      var existing = orderFromRow_(rowToObject_(sh, rowNum, ORDER_HEADERS));
      // 시트의 기록이 더 최신이면 상태는 유지하고 나머지만 보완
      var incomingAt = num_(o.updatedAt) || num_(o.ts) || 0;
      if (num_(existing.updatedAt) > incomingAt) {
        o.status = existing.status;
        kept++;
      }
      var merged = orderToRow_(o, rowToObject_(sh, rowNum, ORDER_HEADERS));
      writeRow_(sh, rowNum, merged, ORDER_HEADERS);
      updated++;
    } else {
      newRows.push(orderToRow_(o, null));
      created++;
    }
  });

  if (newRows.length) {
    if (sh.getLastRow() + newRows.length > CONFIG.MAX_ORDERS + 1) {
      throw new Error('주문 행이 너무 많습니다. 시트를 정리해 주세요.');
    }
    sh.getRange(sh.getLastRow() + 1, 1, newRows.length, ORDER_HEADERS.length)
      .setValues(newRows.map(function (r) { return headersToValues_(r, ORDER_HEADERS); }));
  }
  log_('orders.push', 'created=' + created + ' updated=' + updated + ' kept=' + kept);
  return { created: created, updated: updated, kept: kept, skipped: skipped, total: readRows_(sh).length };
}

function updateOrderStatus_(id, status, updatedAt) {
  if (!id) throw new Error('주문 id가 없습니다.');
  if (!status) throw new Error('변경할 상태가 없습니다.');
  var sh = ensureOrders_();
  var map = indexById_(sh);
  var rowNum = map[String(id)];
  if (!rowNum) return { updated: 0, note: '해당 주문이 시트에 없습니다.' };
  var row = rowToObject_(sh, rowNum, ORDER_HEADERS);
  var at = num_(updatedAt) || Date.now();
  if (num_(row.statusUpdatedAt) > at) {
    return { updated: 0, note: '시트의 상태가 더 최신입니다.', status: String(row.status) };
  }
  row.status = String(status);
  row.statusUpdatedAt = at;
  row.updatedAt = Math.max(num_(row.updatedAt), at);
  writeRow_(sh, rowNum, row, ORDER_HEADERS);
  log_('order.status', id + ' → ' + status);
  return { updated: 1, id: id, status: status };
}

function deleteOrder_(id) {
  var sh = ensureOrders_();
  var map = indexById_(sh);
  var rowNum = map[String(id)];
  if (!rowNum) return { deleted: 0 };
  sh.deleteRow(rowNum);
  log_('order.delete', String(id));
  return { deleted: 1 };
}

/* ============================ Inventory (지점별 재고) ============================ */

function invKey_(branchId, productId) {
  return String(branchId || '').trim() + '|' + String(productId || '').trim();
}

function indexByKey_(sh) {
  var last = sh.getLastRow();
  var map = {};
  if (last < 2) return map;
  var keys = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < keys.length; i++) {
    var k = String(keys[i][0] || '').trim();
    if (k) map[k] = i + 2;
  }
  return map;
}

function readInventory_() {
  var sh = ensureInventory_();
  /* Inventory 는 'id' 가 아니라 'key'(지점ID|품목ID) 로 한 줄을 구분한다. */
  return readRows_(sh, 'key').map(function (r) {
    return {
      branchId: String(r.branchId || ''),
      branch: String(r.branch || ''),
      productId: String(r.productId || ''),
      name: String(r.name || ''),
      qty: num_(r.qty),
      safetyQty: num_(r.safetyQty),
      updatedAt: num_(r.updatedAt)
    };
  }).filter(function (r) { return r.branchId && r.productId; });
}

/* 지점×품목 단위로 upsert. 시트 쪽이 더 최신이면 그대로 둔다. */
function saveInventory_(rows) {
  var sh = ensureInventory_();
  var map = indexByKey_(sh);
  var newRows = [];
  var created = 0, updated = 0, kept = 0, skipped = 0;

  (rows || []).forEach(function (r) {
    if (!r || !r.branchId || !r.productId) { skipped++; return; }
    var row = {
      key: invKey_(r.branchId, r.productId),
      branchId: String(r.branchId),
      branch: String(r.branch || ''),
      productId: String(r.productId),
      name: String(r.name || ''),
      qty: num_(r.qty),
      safetyQty: num_(r.safetyQty),
      updatedAt: num_(r.updatedAt) || Date.now()
    };
    var rowNum = map[row.key];
    if (rowNum) {
      var ex = rowToObject_(sh, rowNum, INVENTORY_HEADERS);
      if (num_(ex.updatedAt) > row.updatedAt) { kept++; return; }
      writeRow_(sh, rowNum, row, INVENTORY_HEADERS);
      updated++;
    } else {
      newRows.push(row);
      created++;
    }
  });

  if (newRows.length) {
    var start = sh.getLastRow() + 1;
    sh.getRange(start, 1, newRows.length, INVENTORY_HEADERS.length)
      .setValues(newRows.map(function (r) { return headersToValues_(r, INVENTORY_HEADERS); }));
    newRows.forEach(function (r) { map[r.key] = 0; });
  }
  log_('stock.push.inventory', 'created=' + created + ' updated=' + updated + ' kept=' + kept);
  return { created: created, updated: updated, kept: kept, skipped: skipped, total: Math.max(0, sh.getLastRow() - 1) };
}

/* ============================ StockLogs (입출고 이력) ============================ */

function readStockLogs_(since) {
  var sh = ensureStockLogs_();
  var sinceNum = num_(since);
  return readRows_(sh).map(function (r) {
    return {
      id: String(r.id || ''),
      at: num_(r.at),
      datetime: String(r.datetime || ''),
      branchId: String(r.branchId || ''),
      branch: String(r.branch || ''),
      productId: String(r.productId || ''),
      name: String(r.name || ''),
      type: String(r.type || 'adjust'),
      qty: num_(r.qty),
      before: num_(r.before),
      after: num_(r.after),
      memo: String(r.memo || ''),
      orderId: String(r.orderId || ''),
      orderNo: String(r.orderNo || ''),
      device: String(r.device || ''),
      manager: String(r.manager || ''),
      syncedAt: num_(r.syncedAt)
    };
  }).filter(function (l) { return l.id; }).filter(function (l) {
    if (!sinceNum) return true;
    return num_(l.at) >= sinceNum;
  });
}

/* 이력 id 단위로 upsert — 같은 건이 두 번 올라와도 줄이 늘지 않는다.
   scopeBranch 를 주면 그 지점 이력만 덮어쓴다(지점 키용). */
function saveStockLogs_(logs, scopeBranch) {
  var sh = ensureStockLogs_();
  var map = indexById_(sh);
  var newRows = [];
  var created = 0, updated = 0, skipped = 0, skippedOther = 0;

  (logs || []).forEach(function (l) {
    if (!l || !l.id) { skipped++; return; }
    var row = {
      id: String(l.id),
      at: num_(l.at) || Date.now(),
      datetime: l.datetime ? String(l.datetime) : fmtDateTime_(num_(l.at) || Date.now()),
      branchId: String(l.branchId || ''),
      branch: String(l.branch || ''),
      productId: String(l.productId || ''),
      name: String(l.name || ''),
      type: String(l.type || 'adjust'),
      qty: num_(l.qty),
      before: num_(l.before),
      after: num_(l.after),
      memo: String(l.memo || ''),
      orderId: String(l.orderId || ''),
      orderNo: String(l.orderNo || ''),
      device: String(l.device || ''),
      manager: String(l.manager || ''),
      syncedAt: num_(l.syncedAt) || Date.now()
    };
    var rowNum = map[row.id];
    if (rowNum) {
      if (scopeBranch) {
        var exLog = rowToObject_(sh, rowNum, STOCK_HEADERS);
        if (String(exLog.branchId || '') !== String(scopeBranch)) { skippedOther++; return; }
      }
      writeRow_(sh, rowNum, row, STOCK_HEADERS);
      updated++;
    } else {
      newRows.push(row);
      created++;
    }
  });

  if (newRows.length) {
    if (sh.getLastRow() + newRows.length > CONFIG.MAX_STOCK_LOGS + 1) {
      throw new Error('입출고 이력 행이 너무 많습니다. 시트를 정리해 주세요.');
    }
    var start = sh.getLastRow() + 1;
    sh.getRange(start, 1, newRows.length, STOCK_HEADERS.length)
      .setValues(newRows.map(function (r) { return headersToValues_(r, STOCK_HEADERS); }));
  }
  log_('stock.push.logs', 'created=' + created + ' updated=' + updated + ' skipped=' + skipped);
  return { created: created, updated: updated, skipped: skipped, skippedOther: skippedOther, total: Math.max(0, sh.getLastRow() - 1) };
}

/* ============================ 유틸 ============================ */

function rowToObject_(sh, rowNum, headers) {
  var values = sh.getRange(rowNum, 1, 1, headers.length).getValues()[0];
  var o = {};
  for (var i = 0; i < headers.length; i++) o[headers[i]] = values[i];
  return o;
}

function writeRow_(sh, rowNum, obj, headers) {
  sh.getRange(rowNum, 1, 1, headers.length).setValues([headersToValues_(obj, headers)]);
}

function headersToValues_(obj, headers) {
  return headers.map(function (h) { return obj[h] === undefined || obj[h] === null ? '' : obj[h]; });
}

function counts_() {
  return {
    products: Math.max(0, ensureProducts_().getLastRow() - 1),
    orders: Math.max(0, ensureOrders_().getLastRow() - 1),
    inventory: Math.max(0, ensureInventory_().getLastRow() - 1),
    stockLogs: Math.max(0, ensureStockLogs_().getLastRow() - 1),
    spreadsheetId: ss_().getId()
  };
}

function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  var s = String(v == null ? '' : v).replace(/,/g, '').trim();
  if (!s) return 0;
  var n = Number(s);
  return isFinite(n) ? n : 0;
}

function isY_(v) {
  if (v === true) return true;
  var s = String(v == null ? '' : v).trim().toUpperCase();
  return s === 'Y' || s === 'TRUE' || s === '1' || s === 'YES';
}

function isN_(v) {
  if (v === false) return true;
  var s = String(v == null ? '' : v).trim().toUpperCase();
  return s === 'N' || s === 'FALSE' || s === '0' || s === 'NO';
}

function fmtDateTime_(ms) {
  try {
    return Utilities.formatDate(new Date(ms), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  } catch (e) {
    return new Date(ms).toISOString();
  }
}

function log_(action, detail) {
  try {
    var sh = ensureLog_();
    sh.appendRow([new Date(), String(action), String(detail || '')]);
    var last = sh.getLastRow();
    if (last > 2000) sh.deleteRows(2, last - 2000);
  } catch (e) { /* 로그 실패는 무시 */ }
}
