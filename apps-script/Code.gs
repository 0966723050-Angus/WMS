/**
 * WMS 登入驗證 + 儲位編輯中繼 (Google Apps Script Web App)
 *
 * 前端以 Google 登入取得 ID token -> action=auth 驗證並檢查名單 -> 回傳資料解密金鑰與工作階段(session)
 * 之後的動作(儲存、待寫入清單、管理名單)都用 session,每次呼叫都會重新檢查名單。
 * 本機排程用 SYNC_KEY 取回/確認待寫入的修改,並可設定 DATA_KEY。
 *
 * 機密只放在「專案設定 > 指令碼屬性」,不寫在程式碼裡:
 *   GOOGLE_CLIENT_ID  Google Cloud 建立的 OAuth 用戶端 ID(網頁應用程式)
 *   ADMIN_EMAIL       唯一的管理者帳號(可進入設定頁管理名單)
 *   SYNC_KEY          本機排程使用的金鑰
 *   DATA_KEY          資料解密金鑰(停用/刪除帳號時自動更換;本機 setup_auth.py 取回使用,不必手動設定)
 *   COST_KEY          單位成本解密金鑰(停用/刪除帳號或拿掉 cost 權限時自動更換)
 *   DATA_KEY_PREV / COST_KEY_PREV / KEYS_AT  更換金鑰時自動維護
 *   SESSION_SECRET    工作階段簽章用,第一次使用時自動產生
 * 授權名單存在以 u_ 開頭的屬性,由管理者在網站設定頁新增/編輯/刪除。
 */

var PREFIX = 'e_';          // 待寫入 Excel 的修改
var USER_PREFIX = 'u_';     // 授權名單
var MAX_PENDING = 500;
var MAX_USERS = 400;
var MAX_FAILS = 10;
var FAIL_WINDOW_MS = 10 * 60 * 1000;
var SESSION_TTL_MS = 180 * 24 * 60 * 60 * 1000;   // 登入有效 180 天,每次開啟網頁會自動順延(me),除非自己登出

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function props_() { return PropertiesService.getScriptProperties(); }

function clip_(v, n) {
  return String(v === null || v === undefined ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, n || 100);
}

function normEmail_(v) { return String(v || '').trim().toLowerCase(); }

// 屬性名稱有長度限制,所以 Email 限制在 48 字元內(加上 u_ 前綴 50 字元)
function isEmail_(v) { return v.length <= 48 && /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(v); }

// ---------- 本機同步金鑰(含失敗次數限制) ----------

// SYNC_KEY 須為 32 字元以上的隨機值(目前為 64 字元 hex,產生方式見 README)。
// 金鑰夠長時無法線上猜中,所以先比對金鑰:正確的金鑰一律放行,不受別人的錯誤請求影響;
// 失敗次數只用來擋錯誤金鑰。金鑰太短時退回舊行為(鎖定期間連正確金鑰也擋),避免短金鑰被暴力猜測。
var MIN_SYNC_KEY_LEN = 32;

function digestHex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function checkSyncKey_(given) {
  var p = props_();
  var now = Date.now();
  var secret = p.getProperty('SYNC_KEY');
  var strong = !!secret && String(secret).length >= MIN_SYNC_KEY_LEN;
  // 比對雜湊值而不是原字串,比對時間不會透露金鑰內容
  var match = !!secret && given !== undefined && given !== null && digestHex_(given) === digestHex_(secret);
  if (match && strong) return null;

  var fails = JSON.parse(p.getProperty('FAILS') || '[]').filter(function (t) { return now - t < FAIL_WINDOW_MS; });
  if (fails.length >= MAX_FAILS) return '錯誤次數過多,請 10 分鐘後再試';
  if (match) return null;
  fails.push(now);
  p.setProperty('FAILS', JSON.stringify(fails.slice(-MAX_FAILS)));
  return '同步金鑰錯誤';
}

// ---------- Google ID token 與 session ----------

function verifyIdToken_(idToken) {
  var clientId = props_().getProperty('GOOGLE_CLIENT_ID');
  if (!clientId) throw new Error('尚未設定 GOOGLE_CLIENT_ID');
  var res = UrlFetchApp.fetch(
    'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(String(idToken || '')),
    { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return null;
  var t = JSON.parse(res.getContentText());
  var issOk = t.iss === 'accounts.google.com' || t.iss === 'https://accounts.google.com';
  if (t.aud !== clientId || !issOk || String(t.email_verified) !== 'true' || Number(t.exp) * 1000 < Date.now()) return null;
  return { email: normEmail_(t.email), name: clip_(t.name, 80) };
}

function sessionSecret_() {
  var p = props_();
  var s = p.getProperty('SESSION_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    p.setProperty('SESSION_SECRET', s);
  }
  return s;
}

function sign_(msg) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(msg, sessionSecret_())).replace(/=+$/, '');
}

function makeSession_(email) {
  var exp = Date.now() + SESSION_TTL_MS;
  var body = exp + '|' + email;
  return { token: encodeURIComponent(body) + '.' + sign_(body), exp: exp };
}

// ---------- 權限 ----------
// admin 名單管理 / edit 儲位編輯 / receive 收料 / ret 退料 / erp_receipt 進貨單 / erp_return 退貨單 / erp_issue 製令領料單 / erp_sign 待簽核表單 / erp_wms WMS更新
// cost 庫存單位成本(有此權限才在 auth / me 回傳 COST_KEY,網頁才能解開 cost.enc)
// 帳號記錄裡沒有 perms 的舊帳號 = 只有「儲位編輯」(維持原本能做的事)。主管理者(ADMIN_EMAIL)永遠全部權限。

var PERM_KEYS = ['admin', 'edit', 'receive', 'ret', 'erp_receipt', 'erp_return', 'erp_issue', 'erp_sign', 'erp_wms', 'erp_mo', 'erp_po', 'erp_sales', 'erp_co', 'erp_inv', 'cost', 'label', 'scan', 'sign_progs', 'sign_del', 'logi_del', 'dev_edit', 'stk_lead', 'stk_owner'];
// 沒設定過的項目用預設值:儲位編輯、收料、標籤、掃描原本所有人都能用,所以舊帳號維持有這幾項
var PERM_DEFAULTS = { admin: false, edit: true, receive: true, ret: false, erp_receipt: false, erp_return: false, erp_issue: false, erp_sign: false, erp_wms: false, erp_mo: false, erp_po: false, erp_sales: false, erp_co: false, erp_inv: false, cost: false, label: true, scan: true, sign_progs: false, sign_del: false, logi_del: false, dev_edit: false, stk_lead: false, stk_owner: false };

// 單位成本金鑰:只給有 cost 權限的人
function costKeyFor_(perms) {
  return (perms && perms.cost) ? (props_().getProperty('COST_KEY') || '') : '';
}
function costKeyPrevFor_(perms) {
  return (perms && perms.cost) ? (props_().getProperty('COST_KEY_PREV') || '') : '';
}

// ---------- 資料金鑰更換(Claude Security F2 / F6 / F7) ----------
// 停用、刪除帳號或拿掉 cost 權限時,當下就換掉 DATA_KEY / COST_KEY,之後只把新金鑰給仍在名單內的人。
// 本機排程每分鐘用 get_keys 取回目前金鑰,有變就用新金鑰重新加密發布 data.enc / cost.enc。
// 網站上的檔案換新之前,仍在名單內的人用上一把金鑰(*_PREV)解開舊檔;被撤銷的人拿不到新金鑰。
function newKey_() {
  var seed = [Utilities.getUuid(), Utilities.getUuid(), Utilities.getUuid(), Date.now()].join('|');
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed, Utilities.Charset.UTF_8));
}

function rotateKeys_(data, cost) {
  var p = props_();
  if (data) {
    var od = p.getProperty('DATA_KEY');
    if (od) p.setProperty('DATA_KEY_PREV', od);
    p.setProperty('DATA_KEY', newKey_());
  }
  if (cost) {
    var oc = p.getProperty('COST_KEY');
    if (oc) p.setProperty('COST_KEY_PREV', oc);
    p.setProperty('COST_KEY', newKey_());
  }
  if (data || cost) p.setProperty('KEYS_AT', String(Date.now()));
}

function keysView_() {
  var p = props_();
  return { ok: true, dataKey: p.getProperty('DATA_KEY') || '', costKey: p.getProperty('COST_KEY') || '', at: p.getProperty('KEYS_AT') || '' };
}

function normPerms_(p) {
  var out = {};
  PERM_KEYS.forEach(function (k) {
    out[k] = (p && typeof p[k] === 'boolean') ? p[k] : PERM_DEFAULTS[k];
  });
  // 「編輯表單清單」原本是有 erp_sign(或名單管理)的人才能用:還沒設定過這項的舊帳號沿用原本的資格
  if (!(p && typeof p.sign_progs === 'boolean')) out.sign_progs = !!(out.erp_sign || out.admin);
  return out;
}

function allPerms_() {
  var out = {};
  PERM_KEYS.forEach(function (k) { out[k] = true; });
  return out;
}

function isPrimaryAdmin_(email) {
  var admin = normEmail_(props_().getProperty('ADMIN_EMAIL'));
  return !!admin && normEmail_(email) === admin;
}

// 目前仍在名單內(且啟用)的使用者;主管理者永遠有效
function userFor_(email) {
  var raw = props_().getProperty(USER_PREFIX + email);
  var u = null;
  try { u = raw ? JSON.parse(raw) : null; } catch (err) { u = null; }
  if (isPrimaryAdmin_(email)) return { email: email, name: (u && u.name) || '管理者', isAdmin: true, perms: allPerms_() };
  if (u && u.enabled !== false) {
    var perms = normPerms_(u.perms);
    return { email: email, name: u.name || '', isAdmin: perms.admin, perms: perms };
  }
  return null;
}

function denied_(what) { return json_({ ok: false, error: '您沒有「' + what + '」的權限' }); }

function checkSession_(token) {
  token = String(token || '');
  var i = token.lastIndexOf('.');
  if (i < 1) return null;
  var body;
  try { body = decodeURIComponent(token.slice(0, i)); } catch (err) { return null; }
  if (sign_(body) !== token.slice(i + 1)) return null;
  var sep = body.indexOf('|');
  var exp = Number(body.slice(0, sep));
  if (!(exp > Date.now())) return null;
  return userFor_(body.slice(sep + 1));
}

// ---------- 名單 ----------

function listUsers_() {
  var all = props_().getProperties();
  var out = [];
  Object.keys(all).forEach(function (k) {
    if (k.indexOf(USER_PREFIX) !== 0) return;
    try {
      var u = JSON.parse(all[k]);
      out.push({ email: k.slice(USER_PREFIX.length), name: u.name || '', enabled: u.enabled !== false, addedAt: u.addedAt || 0, perms: normPerms_(u.perms) });
    } catch (err) { /* 略過壞資料 */ }
  });
  out.sort(function (a, b) { return a.email < b.email ? -1 : a.email > b.email ? 1 : 0; });
  return out;
}

function putUser_(email, name, enabled, addedAt, perms) {
  props_().setProperty(USER_PREFIX + email, JSON.stringify({
    name: clip_(name, 80), enabled: enabled !== false, addedAt: addedAt || Date.now(), perms: normPerms_(perms)
  }));
}

function adminAction_(body, user) {
  var p = props_();
  if (body.action === 'admin_list') return { ok: true, users: listUsers_(), adminEmail: user.email };

  if (body.action === 'admin_add') {
    var items = Array.isArray(body.users) ? body.users : [];
    var existing = listUsers_();
    var have = {};
    existing.forEach(function (u) { have[u.email] = true; });
    var added = 0, skipped = [];
    items.forEach(function (it) {
      var email = normEmail_(it && it.email);
      if (!isEmail_(email)) { skipped.push(String(it && it.email || '').slice(0, 60) + '(格式不正確)'); return; }
      if (have[email]) { skipped.push(email + '(已存在)'); return; }
      if (existing.length + added >= MAX_USERS) { skipped.push(email + '(名單已達上限)'); return; }
      if (isPrimaryAdmin_(email) && !isPrimaryAdmin_(user.email)) { skipped.push(email + '(主管理者)'); return; }
      putUser_(email, it.name, true, 0, body.perms);
      have[email] = true;
      added++;
    });
    return { ok: true, added: added, skipped: skipped, users: listUsers_() };
  }

  var email0 = normEmail_(body.email);
  var raw = p.getProperty(USER_PREFIX + email0);
  if (!raw) return { ok: false, error: '名單中找不到此帳號' };
  var old = JSON.parse(raw);

  // 主管理者的記錄只有主管理者自己能改(避免被其他有「名單管理」權限的人刪除或改名)
  if (isPrimaryAdmin_(email0) && !isPrimaryAdmin_(user.email)) return { ok: false, error: '只有主管理者可以修改主管理者' };

  if (body.action === 'admin_delete') {
    p.deleteProperty(USER_PREFIX + email0);
    if (old.enabled !== false) rotateKeys_(true, true);   // 已停用的帳號停用時就換過了
    return { ok: true, users: listUsers_() };
  }

  if (body.action === 'admin_update') {
    var newEmail = body.newEmail ? normEmail_(body.newEmail) : email0;
    if (!isEmail_(newEmail)) return { ok: false, error: 'Email 格式不正確' };
    if (newEmail !== email0 && p.getProperty(USER_PREFIX + newEmail)) return { ok: false, error: '新的 Email 已在名單中' };
    if (newEmail !== email0 && isPrimaryAdmin_(newEmail) && !isPrimaryAdmin_(user.email)) return { ok: false, error: '不能改成主管理者的帳號' };
    var enabled = body.enabled === undefined ? old.enabled !== false : !!body.enabled;
    if (newEmail !== email0) p.deleteProperty(USER_PREFIX + email0);
    putUser_(newEmail, body.name === undefined ? old.name : body.name, enabled, old.addedAt,
      body.perms === undefined ? old.perms : body.perms);
    var wasOn = old.enabled !== false;
    var hadCost = wasOn && (isPrimaryAdmin_(email0) || normPerms_(old.perms).cost);
    var nowCost = enabled && (isPrimaryAdmin_(newEmail) || normPerms_(JSON.parse(p.getProperty(USER_PREFIX + newEmail)).perms).cost);
    // 停用,或帳號換人(Email 改掉):舊使用者手上的金鑰要失效
    if (wasOn && (!enabled || newEmail !== email0)) rotateKeys_(true, true);
    else if (hadCost && !nowCost) rotateKeys_(false, true);
    return { ok: true, users: listUsers_() };
  }
  return { ok: false, error: '不支援的動作' };
}

// ---------- 待寫入 Excel 的修改 ----------

function listPending_() {
  var all = props_().getProperties();
  var out = [];
  Object.keys(all).forEach(function (k) {
    if (k.indexOf(PREFIX) !== 0) return;
    try { out.push(JSON.parse(all[k])); } catch (err) { /* 略過壞資料 */ }
  });
  out.sort(function (a, b) { return a.ts - b.ts; });
  return out;
}

function saveEdit_(body, user) {
  var row = parseInt(body.row, 10);
  var code = clip_(body.code, 60);
  if (!code || !(row >= 2)) return { ok: false, error: '缺少材料品號或列號' };
  if (listPending_().length >= MAX_PENDING) return { ok: false, error: '待處理修改過多,請稍後再試' };
  var ts = Date.now();
  var id = ts + '_' + Math.random().toString(36).slice(2, 8);
  var edit = {
    id: id, ts: ts, row: row, code: code, by: user.email,
    name: clip_(body.name, 200), spec: clip_(body.spec, 200), stock: clip_(body.stock, 30),
    category: clip_(body.category), location: clip_(body.location), bin: clip_(body.bin)
  };
  props_().setProperty(PREFIX + id, JSON.stringify(edit));
  return { ok: true, id: id };
}

// ---------- 收料 / 退料(網頁送出,本機排程寫入 WMS.xlsx 的「收料」「退料」工作表) ----------
// 兩種清單共用同一套流程,依 kind 選用不同的屬性前綴與狀態鍵:
//   receipt:收料 -> 進貨單簽核(PURI09)      ret:退料 -> 退貨單簽核

var KINDS = {
  receipt: { prefix: 'r_', delPrefix: 'd_', snapKey: 'RECEIPT_SNAPSHOT', reqKey: 'PURI09_REQ', statusKey: 'PURI09_STATUS', label: '進貨單', what: '收料' },
  ret:     { prefix: 't_', delPrefix: 'x_', snapKey: 'RETURN_SNAPSHOT',  reqKey: 'RETURN_REQ',  statusKey: 'RETURN_STATUS',  label: '退貨單', what: '退料' }
};
// 待簽核表單的簽核請求也走同一套請求/狀態機制(只用到 reqKey / statusKey)
KINDS.sign = { prefix: '__sign_', delPrefix: '__signd_', snapKey: 'SIGN_SNAPSHOT', reqKey: 'SIGN_REQ', statusKey: 'SIGN_STATUS', label: '簽核', what: '簽核' };
var MAX_RECEIPTS = 500;

function kindOf_(kind) { return kind === 'ret' ? KINDS.ret : kind === 'sign' ? KINDS.sign : KINDS.receipt; }

function listByPrefix_(prefix) {
  var all = props_().getProperties();
  var out = [];
  Object.keys(all).forEach(function (k) {
    if (k.indexOf(prefix) !== 0) return;
    try { out.push(JSON.parse(all[k])); } catch (err) { /* 略過壞資料 */ }
  });
  out.sort(function (a, b) { return a.ts - b.ts; });
  return out;
}

function listReceipts_(kind) { return listByPrefix_(kindOf_(kind).prefix); }

function saveReceipt_(body, user, kind) {
  var K = kindOf_(kind), isRet = K === KINDS.ret;
  var code = clip_(body.code, 60);
  var qty = Number(body.qty);
  if (!code) return { ok: false, error: '缺少品號' };
  if (!(qty > 0) || qty > 10000000) return { ok: false, error: '數量必須大於 0' };
  qty = Math.round(qty * 1000) / 1000;
  var docType = clip_(body.docType, 20), docNo = clip_(body.docNo, 40);
  if (isRet && (!docType || !docNo)) return { ok: false, error: '請填入進貨單別與進貨單號' };
  // 防重複:同一視窗重送時直接回上次結果(保留 6 小時;呼叫端 doPost 已加鎖)
  var reqKey = body.reqId ? 'REQ_' + K.prefix + clip_(body.reqId, 40) : '';
  var sig = JSON.stringify([code, qty, docType, docNo, clip_(body.po, 100), clip_(body.vendor, 100)]);
  var prev = reqKey && CacheService.getScriptCache().get(reqKey);
  if (prev) {
    prev = JSON.parse(prev);
    if (prev.sig === sig) return { ok: true, id: prev.id };
    return { ok: false, error: '上一次其實已經送出,請關閉視窗並到清單確認,避免重複' };
  }
  // 可退數量(網頁依進退貨履歷算出)還要扣掉尚未進履歷的退料:排隊中 + 「退料」工作表快照
  if (isRet && body.net != null) {
    var netPos = Array.isArray(body.netPos) ? body.netPos.map(function (p) { return clip_(p, 32); }) : [];
    var snap = readJson_(K.snapKey);
    var waiting = listReceipts_(kind).map(function (r) { return { p: r.po, c: r.code, q: r.qty }; })
      .concat((snap && snap.rows) || []).reduce(function (sum, r) {
        var hit = clip_(r.c, 32) === clip_(code, 32) && (!netPos.length || netPos.indexOf(clip_(r.p, 32)) >= 0);
        return hit ? sum + (Number(r.q) || 0) : sum;
      }, 0);
    if (qty + waiting > Number(body.net) + 0.0005) {
      return { ok: false, error: '超過可退數量:可退 ' + Number(body.net) + ',待處理的退料已有 ' + waiting };
    }
  }
  if (listReceipts_(kind).length >= MAX_RECEIPTS) return { ok: false, error: '待處理的' + K.what + '過多,請稍後再試' };
  var ts = Date.now();
  var id = ts + '_' + Math.random().toString(36).slice(2, 8);
  var rec = {
    id: id, ts: ts, by: user.email,
    vendor: clip_(body.vendor, 100), po: clip_(body.po, 100),
    code: code, name: clip_(body.name, 200), qty: qty, order: clip_(body.order, 60)
  };
  if (isRet) { rec.docType = docType; rec.docNo = docNo; }
  props_().setProperty(K.prefix + id, JSON.stringify(rec));
  if (reqKey) CacheService.getScriptCache().put(reqKey, JSON.stringify({ id: id, sig: sig }), 21600);
  return { ok: true, id: id };
}

// ---------- WMS 更新(管理者在 ERP 頁按「WMS更新」,本機排程取回後啟動「WMS 自動更新」) ----------
// WMS_REQ    :尚未被本機取走的更新請求 {ts, by}
// WMS_STATUS :本機回報的狀態 {state: running|done|error, msg, ts}

var WMS_REQ_KEY = 'WMS_REQ';
var WMS_STATUS_KEY = 'WMS_STATUS';
var WMS_STALE_MS = 2 * 60 * 60 * 1000;   // 執行中狀態超過 2 小時視為已失效(避免本機當掉後按鈕永遠鎖住)

// 標籤「已下載」紀錄:{料號|製令單號: yyyyMMdd},gzip+base64 後分段存在 Script Properties(每段 8000 字),保留 180 天
function labelDlRead_() {
  var p = props_(), n = Number(p.getProperty('LABEL_DL_N') || 0), b64 = '';
  if (!n) return {};
  for (var i = 0; i < n; i++) b64 += p.getProperty('LABEL_DL_' + i) || '';
  try { return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip')).getDataAsString('UTF-8')); }
  catch (err) { return {}; }
}
function labelDlWrite_(m) {
  var cut = Utilities.formatDate(new Date(Date.now() - 180 * 86400000), 'Asia/Taipei', 'yyyyMMdd');
  Object.keys(m).forEach(function (k) { if (String(m[k]) < cut) delete m[k]; });
  var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(m), 'application/json')).getBytes());
  var p = props_(), old = Number(p.getProperty('LABEL_DL_N') || 0), set = {}, n = 0;
  for (var i = 0; i < b64.length; i += 8000) set['LABEL_DL_' + (n++)] = b64.slice(i, i + 8000);
  set.LABEL_DL_N = String(n);
  p.setProperties(set);
  for (var j = n; j < old; j++) p.deleteProperty('LABEL_DL_' + j);
}

// 集貨「已集貨量」與備註:{製令單號: {d: 最後修改 yyyyMMdd, q: {"項次|材料品號": 數量}, n: {同鍵: 備註}}},gzip+base64 分段存 Script Properties,保留 365 天
function pickRead_() {
  var p = props_(), n = Number(p.getProperty('PICK_N') || 0), b64 = '';
  if (!n) return {};
  for (var i = 0; i < n; i++) b64 += p.getProperty('PICK_' + i) || '';
  // 讀壞了就丟錯,不能當成空的(下一次寫入會把全部紀錄蓋掉)
  return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip')).getDataAsString('UTF-8'));
}
function pickSet_(body, me) {
  var order = clip_(body.orderNo, 40), item = clip_(body.item, 60);
  // 有帶 note 就只改備註,否則只改數量
  var note = typeof body.note === 'string' ? clip_(body.note, 200) : null;
  var qty = body.qty === '' || body.qty === null ? null : Number(body.qty);
  if (!order || !item) return { ok: false, error: '缺少製令或項目' };
  if (note === null && qty !== null && !(qty >= 0 && qty <= 1e9)) return { ok: false, error: '數量不正確' };
  var m = pickRead_(), today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd');
  var cut = Utilities.formatDate(new Date(Date.now() - 365 * 86400000), 'Asia/Taipei', 'yyyyMMdd');
  var o = m[order] || { q: {} };
  if (note !== null) {
    o.n = o.n || {};
    if (note) o.n[item] = note; else delete o.n[item];
  } else if (qty === null) delete o.q[item]; else o.q[item] = qty;
  o.d = today;
  o.by = me.email;
  m[order] = o;
  Object.keys(m).forEach(function (k) { if (String(m[k].d) < cut || !(Object.keys(m[k].q).length || Object.keys(m[k].n || {}).length)) delete m[k]; });
  var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(m), 'application/json')).getBytes());
  if (b64.length > 200000) return { ok: false, error: '集貨紀錄已滿,請聯絡管理者清理' };   // Script Properties 全部只有 500KB
  var p = props_(), old = Number(p.getProperty('PICK_N') || 0), set = {}, n = 0;
  for (var i = 0; i < b64.length; i += 8000) set['PICK_' + (n++)] = b64.slice(i, i + 8000);
  set.PICK_N = String(n);
  p.setProperties(set);
  for (var j = n; j < old; j++) p.deleteProperty('PICK_' + j);
  return { ok: true };
}

function readJson_(key) {
  try { return JSON.parse(props_().getProperty(key) || 'null'); } catch (err) { return null; }
}

function wmsView_() {
  var req = readJson_(WMS_REQ_KEY);
  var st = readJson_(WMS_STATUS_KEY);
  if (st && st.state === 'running' && Date.now() - st.ts > WMS_STALE_MS) st = { state: 'error', msg: '執行逾時未回報', ts: st.ts };
  return { ok: true, queued: req, status: st };
}

function requestWmsUpdate_(user) {
  var v = wmsView_();
  if (v.queued) return { ok: false, error: '已有更新請求排隊中,請稍候(電腦約每 5 分鐘檢查一次)' };
  if (v.status && v.status.state === 'running') return { ok: false, error: 'WMS 更新正在執行中' };
  props_().setProperty(WMS_REQ_KEY, JSON.stringify({ ts: Date.now(), by: user.email }));
  return { ok: true };
}

// ---------- ERP「進貨單」(PURI09)/「退貨單」:網頁送出請求,電腦上的 Claude 取走後執行對應的 skill ----------
// PURI09_REQ / RETURN_REQ       :排隊中的請求 {ts, by}
// PURI09_STATUS / RETURN_STATUS :執行狀態 {state: running|done|error, msg, ts, by}

var PURI_STALE_MS = 3 * 60 * 60 * 1000;   // 執行中超過 3 小時視為失效(避免當掉後按鈕永遠鎖住)

function puriView_(kind) {
  var K = kindOf_(kind);
  var req = readJson_(K.reqKey);
  var st = readJson_(K.statusKey);
  if (st && st.state === 'running' && Date.now() - st.ts > PURI_STALE_MS) st = { state: 'error', msg: '執行逾時未回報', ts: st.ts, by: st.by };
  return { ok: true, queued: req, status: st };
}

function requestPuri_(user, kind, rows) {
  var K = kindOf_(kind);
  var v = puriView_(kind);
  if (v.queued) return { ok: false, error: '已有' + K.label + '請求排隊中,請稍候' };
  if (v.status && v.status.state === 'running') return { ok: false, error: K.label + '正在執行中' };
  var dn = listDeletes_(kind).length;   // 有刪除還沒同步到 Excel,這時送出會把已刪除的列也建成單據
  if (dn) return { ok: false, error: '還有 ' + dn + ' 筆刪除正在同步到 Excel(約 5 分鐘內),請稍後再確認' };
  // 使用者在畫面上看到的列:電腦端只建這幾列的單
  var seen = (Array.isArray(rows) ? rows : []).slice(0, RSNAP_MAX_ROWS).map(function (r) {
    r = r || {};
    return { v: clip_(r.v, 20), p: clip_(r.p, 32), c: clip_(r.c, 32), q: Number(r.q) || 0, dt: clip_(r.dt, 12), dn: clip_(r.dn, 24) };
  });
  if (!seen.length) return { ok: false, error: '沒有收到清單內容,請重新整理網站後再試' };
  props_().setProperty(K.reqKey, JSON.stringify({ ts: Date.now(), by: user.email, rows: seen }));
  return { ok: true };
}

// 電腦端建單前查詢:網站送出的簽核執行中時,回傳可處理的列;否則 rows = null(在對話中手動執行,處理整張工作表)
function puriAllow_(kind) {
  var st = puriView_(kind).status;
  return { ok: true, rows: st && st.state === 'running' && st.rows ? st.rows : null };
}

// Claude 取請求:有排隊中的請求且目前沒有執行中,就取走並標記為執行中
// 簽核監控(本機 puri09_watch.py)每 10 秒呼叫 puri09_claim;記下最後一次時間,待簽核清單的燈號用它判斷監控是否在執行
var WATCH_HB_KEY = 'WATCH_HB';
function watchBeat_() {
  try { CacheService.getScriptCache().put(WATCH_HB_KEY, String(Date.now()), 21600); } catch (e) { /* 記不到不影響取請求 */ }
}
function watchLast_() {
  try { return Number(CacheService.getScriptCache().get(WATCH_HB_KEY)) || 0; } catch (e) { return 0; }
}

function puriClaim_(kind) {
  var K = kindOf_(kind);
  var v = puriView_(kind);
  if (!v.queued) return { ok: true, pending: false };
  if (v.status && v.status.state === 'running') return { ok: true, pending: false, busy: true };
  props_().deleteProperty(K.reqKey);
  props_().setProperty(K.statusKey, JSON.stringify({ state: 'running', msg: '', ts: Date.now(), by: v.queued.by, rows: v.queued.rows }));
  return { ok: true, pending: true, request: v.queued };
}

function puriReport_(state, msg, kind) {
  var K = kindOf_(kind);
  if (['done', 'error'].indexOf(state) === -1) return { ok: false, error: '狀態不正確' };
  var cur = readJson_(K.statusKey) || {};
  props_().setProperty(K.statusKey, JSON.stringify({ state: state, msg: clip_(msg, 300), ts: Date.now(), by: cur.by || '' }));
  return { ok: true };
}

// ---------- 「已收料 / 已退料清單」(WMS.xlsx「收料」「退料」工作表的內容快照) ----------
// 電腦端每次寫入 / 清除後,會把工作表目前的資料列回報上來(receipts_snapshot / returns_snapshot,需同步金鑰);
// 網站「進貨單簽核」「退貨單簽核」按下後,列出這份快照 + 尚未寫入 Excel 的排隊中項目,供使用者確認。

var RSNAP_MAX_ROWS = 60;
var RSNAP_MAX_CHARS = 8500;   // 指令碼屬性單一值上限約 9KB

function saveSnapshot_(body, kind) {
  var K = kindOf_(kind), isRet = K === KINDS.ret;
  var rows = Array.isArray(body.rows) ? body.rows : [];
  var out = [];
  rows.slice(0, RSNAP_MAX_ROWS).forEach(function (r) {
    if (!r) return;
    var o = {
      v: clip_(r.v, 20), p: clip_(r.p, 32), c: clip_(r.c, 32), n: clip_(r.n, 24),
      q: Number(r.q) || 0, d: clip_(r.d, 10),
      f: clip_(r.f, 80)   // 工作表「狀態」欄的失敗標記,例「⚠ 失敗:查無採購序號」
    };
    if (isRet) { o.dt = clip_(r.dt, 12); o.dn = clip_(r.dn, 24); }
    out.push(o);
  });
  var snap = { ts: Date.now(), total: parseInt(body.total, 10) || out.length, rows: out };
  var raw = JSON.stringify(snap);
  while (raw.length > RSNAP_MAX_CHARS && out.length) { out.pop(); raw = JSON.stringify(snap); }
  props_().setProperty(K.snapKey, raw);
  return { ok: true, stored: out.length };
}

// ---- 清單的「刪除」:網站送出刪除請求,電腦端約每 1 分鐘從 WMS.xlsx 對應工作表移除該列並回報 ----
var MAX_DELETES = 200;

function listDeletes_(kind) { return listByPrefix_(kindOf_(kind).delPrefix); }

// 以「廠商|採購單|品號|數量|進貨單別-單號」辨識同一列(和快照內容一致,字數已依快照上限截短);進貨單別-單號只有退料用
function rowKey_(v, p, c, q, doc) {
  return [clip_(v, 20), clip_(p, 32), clip_(c, 32), String(Number(q) || 0), clip_(doc, 40)].join('|');
}

function docKey_(dt, dn) { return (dt || dn) ? clip_(dt, 12) + '-' + clip_(dn, 24) : ''; }

function receiptListView_(kind) {
  var K = kindOf_(kind), isRet = K === KINDS.ret;
  var pending = listReceipts_(kind).map(function (r) {
    var o = { id: r.id, v: r.vendor, p: r.po, c: r.code, n: clip_(r.name, 24), q: r.qty, ts: r.ts };
    if (isRet) { o.dt = r.docType; o.dn = r.docNo; }
    return o;
  });
  var snap = readJson_(K.snapKey);
  var dels = listDeletes_(kind);
  if (snap && Array.isArray(snap.rows) && dels.length) {   // 已送出刪除、電腦還沒處理的列,標記「刪除中」
    var left = {};
    dels.forEach(function (d) { var k = rowKey_(d.vendor, d.po, d.code, d.qty, docKey_(d.docType, d.docNo)); left[k] = (left[k] || 0) + 1; });
    snap.rows.forEach(function (r) {
      var k = rowKey_(r.v, r.p, r.c, r.q, docKey_(r.dt, r.dn));
      if (left[k] > 0) { r.del = true; left[k]--; }
    });
  }
  return { ok: true, snapshot: snap, pending: pending, deleting: dels.length };
}

// 已收料但 ERP 進貨單還沒簽核的項目(排隊中還沒寫進 Excel 的 + 「收料」工作表快照裡的)。
// busy = 進貨單簽核已經按下(排隊中或執行中):這時收料鍵不再標黃,等執行完還留在「收料」裡的(失敗的)才會再變黃。
function receiptPendingView_() {
  var items = [], seen = {};
  function add(p, c) {
    var k = p + '|' + c;
    if (c && !seen[k]) { seen[k] = true; items.push({ p: p, c: c }); }
  }
  listReceipts_('receipt').forEach(function (r) { add(String(r.po || ''), String(r.code || '')); });
  var snap = readJson_(KINDS.receipt.snapKey);
  if (snap && Array.isArray(snap.rows)) snap.rows.forEach(function (r) { if (!r.del) add(String(r.p || ''), String(r.c || '')); });
  var v = puriView_('receipt');
  return { ok: true, items: items.slice(0, 300), busy: !!(v.queued || (v.status && v.status.state === 'running')) };
}

function deleteReceiptRow_(body, user, kind) {
  var K = kindOf_(kind), isRet = K === KINDS.ret;
  var sub = String(body.kind || '');
  if (sub === 'pending') {   // 還沒寫進 Excel 的排隊中項目:直接移除,之後就不會寫入
    var id = String(body.id || '').trim();
    if (!id || props_().getProperty(K.prefix + id) === null) {
      return { ok: false, error: '這筆已經寫入 Excel(或已不存在),請重新開啟清單後再刪除' };
    }
    props_().deleteProperty(K.prefix + id);
    return { ok: true, removed: true };
  }
  if (sub !== 'sheet') return { ok: false, error: '不支援的動作' };

  var po = clip_(body.po, 32), code = clip_(body.code, 32);
  if (!code) return { ok: false, error: '缺少品號' };   // 採購單號可以是空白(沒有採購單的列也要能刪除)
  var v = puriView_(kind);
  if (v.queued || (v.status && v.status.state === 'running')) {
    return { ok: false, error: K.label + '簽核請求已送出或正在執行,現在不能刪除清單' };
  }
  var dt = isRet ? clip_(body.docType, 12) : '', dn = isRet ? clip_(body.docNo, 24) : '';
  var key = rowKey_(body.vendor, po, code, body.qty, docKey_(dt, dn));
  var snap = readJson_(K.snapKey);
  var have = snap && Array.isArray(snap.rows)
    ? snap.rows.filter(function (r) { return rowKey_(r.v, r.p, r.c, r.q, docKey_(r.dt, r.dn)) === key; }).length : 0;
  if (!have) return { ok: false, error: '清單已更新,找不到這筆,請重新開啟清單' };
  var dels = listDeletes_(kind);
  var already = dels.filter(function (d) { return rowKey_(d.vendor, d.po, d.code, d.qty, docKey_(d.docType, d.docNo)) === key; }).length;
  if (already >= have) return { ok: false, error: '這筆已經在刪除中' };
  if (dels.length >= MAX_DELETES) return { ok: false, error: '待處理的刪除過多,請稍後再試' };

  var ts = Date.now();
  var did = ts + '_' + Math.random().toString(36).slice(2, 8);
  var rec = { id: did, ts: ts, by: user.email, vendor: clip_(body.vendor, 20), po: po, code: code, qty: Number(body.qty) || 0 };
  if (isRet) { rec.docType = dt; rec.docNo = dn; }
  props_().setProperty(K.delPrefix + did, JSON.stringify(rec));
  return { ok: true, queued: true };
}

// ---------- 待簽核表單 ----------
// 來源有兩種:(1) 同事把截圖貼到網頁上傳,電腦端辨識後送上來(signforms_push);(2) 網頁上手動輸入 / 修改(signforms_save)。
// 每張表單一個屬性 s_<id>:{id, ts, name 表單名稱, prog 程式代碼, docType 單別, docNo 單號, vendor 廠商, docName, src, conf, by, f 失敗原因}。
// 網頁勾選後按「確認」送出簽核請求(SIGN_REQ,同進貨單簽核的作法),由電腦上的 Claude 取走執行。

var SIGN_PREFIX = 's_';
var MAX_SIGN_FORMS = 200;
var MAX_SIGN_ITEMS = 40;   // 一次簽核請求最多幾張(請求存在單一屬性,有 9KB 上限)

function newId_() { return Date.now() + '_' + Math.random().toString(36).slice(2, 8); }

// 帳號 Email → 使用者名單上的「名稱」(沒填名稱就回空字串);同一次執行內快取
var USER_NAME_CACHE_ = null;
function userName_(email) {
  if (!USER_NAME_CACHE_) {
    USER_NAME_CACHE_ = {};
    listUsers_().forEach(function (u) { USER_NAME_CACHE_[normEmail_(u.email)] = u.name || ''; });
  }
  return USER_NAME_CACHE_[normEmail_(email)] || '';
}
// 對外顯示用:上傳者一律用姓名(沒有名稱才用 Email @ 前面那段)
function displayName_(email) {
  return userName_(email) || String(email || '').split('@')[0];
}

function listSignForms_() {
  var out = listByPrefix_(SIGN_PREFIX);
  out.sort(function (a, b) { return b.ts - a.ts; });   // 新的在前
  return out;
}

// 欄位檢查與清理;回傳 {error} 或 {rec 的欄位}
function cleanSignFields_(f) {
  var dt = clip_(f.docType, 6), dn = clip_(f.docNo, 16);
  if (!/^\d{3,6}$/.test(dt)) return { error: '單別必須是 3~6 位數字' };
  if (!/^\d{6,16}$/.test(dn)) return { error: '單號必須是 6~16 位數字(一般是 11 碼)' };
  var prog = clip_(f.prog, 10).toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (!prog) return { error: '請選擇表單名稱或填入程式代碼' };
  return { name: clip_(f.name, 30), prog: prog, docType: dt, docNo: dn, vendor: clip_(f.vendor, 30) };
}

function findSignForm_(all, prog, dt, dn, exceptId) {
  for (var i = 0; i < all.length; i++) {
    var r = all[i];
    if (r.prog === prog && r.docType === dt && r.docNo === dn && r.id !== exceptId) return r;
  }
  return null;
}

// 修改權限:只有新增者本人與主管理者
function canEditSign_(rec, email) {
  return isPrimaryAdmin_(email) || normEmail_(rec.by) === normEmail_(email);
}

// 上傳者姓名 → Email(簽核失敗的列退回網頁時,讓原上傳者仍可修改 / 刪除);對不到就沿用姓名
function emailByName_(name) {
  var n = String(name || '').trim();
  if (!n) return '';
  var hit = listUsers_().filter(function (u) { return u.name === n || u.email === n; })[0];
  return hit ? hit.email : n;
}

// 辨識程式送上來的表單:同一張(程式代碼+單別+單號)再送只更新,不重複
// f.fail 有值 = 簽核失敗退回網頁(sign_result.py):標上失敗原因讓使用者再按「簽核」,不重發「新增」釘釘通知
function pushSignForms_(body, by) {
  var forms = Array.isArray(body.forms) ? body.forms : [];
  var all = listSignForms_();
  var imgRec = body.img ? readJson_(SIGNFILE_PREFIX + String(body.img)) : null;
  var now = Date.now(), added = 0, updated = 0, skipped = 0;
  forms.slice(0, 100).forEach(function (f) {
    if (!f) { skipped++; return; }
    var c = cleanSignFields_({ docType: f.docType, docNo: f.docNo, prog: f.prog || 'UNKNOWN', name: f.progName || f.name, vendor: f.vendor });
    if (c.error) { skipped++; return; }
    var old = findSignForm_(all, c.prog, c.docType, c.docNo, '');
    if (old && !f.fail && !canEditSign_(old, by)) { skipped++; return; }   // 別人的項目不能用重傳截圖覆蓋
    var rec = old || { id: newId_(), ts: now, n: 0, by: clip_(f.fail && f.byName ? emailByName_(f.byName) : by, 60) };
    rec.name = c.name || rec.name || '';
    rec.prog = c.prog; rec.docType = c.docType; rec.docNo = c.docNo;
    rec.docName = clip_(f.docName, 20); rec.vendor = c.vendor || rec.vendor || ''; rec.src = clip_(f.src, 10);
    rec.conf = f.conf === 'low' ? 'low' : 'high';      // low = 辨識把握度不高,網站會標示請人工核對
    rec.seen = now; rec.n = (rec.n || 0) + 1;
    if (imgRec && !rec.imgUrl) { rec.imgId = imgRec.id; rec.imgUrl = imgRec.url; }   // 這張表單是從哪張截圖辨識出來的
    if (f.fail) {
      rec.f = '⚠ 失敗:' + clip_(f.fail, 60);
      if (!rec.imgUrl && /^https:\/\//.test(String(f.img || ''))) rec.imgUrl = clip_(f.img, 300);
    }
    props_().setProperty(SIGN_PREFIX + rec.id, JSON.stringify(rec));
    if (old) updated++; else { added++; all.push(rec); if (!f.fail) queueSignNotify_(rec); }
  });
  all = listSignForms_();
  if (all.length > MAX_SIGN_FORMS) {   // 超過上限:刪掉最舊的
    all.slice(MAX_SIGN_FORMS).forEach(function (r) { props_().deleteProperty(SIGN_PREFIX + r.id); });
  }
  return { ok: true, added: added, updated: updated, skipped: skipped, total: Math.min(all.length, MAX_SIGN_FORMS) };
}

// 待簽核清單有新增項目時,先記在通知佇列(SIGN_NOTIFY);電腦端排程 pull 時取走,用釘釘機器人發通知(網址 / 金鑰只放在電腦端設定檔),
// 發送成功後呼叫 sign_notify_ack 清掉。佇列最多留 100 筆,超過就丟掉最舊的。
var SIGN_NOTIFY_KEY = 'SIGN_NOTIFY';
function queueSignNotify_(rec) {
  var q = readJson_(SIGN_NOTIFY_KEY) || [];
  var byName = userName_(rec.by);
  q.push({ id: rec.id, ts: rec.ts, name: rec.name || '', prog: rec.prog, docType: rec.docType, docNo: rec.docNo, vendor: rec.vendor || '', by: rec.by || '', byName: byName, src: rec.src || '', img: rec.imgUrl || '' });
  if (q.length > 100) q = q.slice(q.length - 100);
  props_().setProperty(SIGN_NOTIFY_KEY, JSON.stringify(q));
}

function signNotifyAck_(idsCsv) {
  var ids = String(idsCsv || '').split(',').filter(String);
  var q = readJson_(SIGN_NOTIFY_KEY) || [];
  var left = q.filter(function (x) { return ids.indexOf(x.id) === -1; });
  if (left.length) props_().setProperty(SIGN_NOTIFY_KEY, JSON.stringify(left)); else props_().deleteProperty(SIGN_NOTIFY_KEY);
  return { ok: true, removed: q.length - left.length };
}

// 「已完成」:網頁勾選的表單已經簽核完成(例如使用者自己在 ERP 簽完),從清單刪除並記進通知佇列(SIGN_DONE);
// 電腦端排程 pull 時取走,用釘釘發「簽核通過」通知,成功後呼叫 sign_done_ack 清掉(同新增通知 SIGN_NOTIFY 的作法)。
// 屬性值有 9KB 上限,佇列最多 30 筆;佇列還沒被取走(例如電腦沒開機)累積太多就拒絕,避免刪了表單卻沒通知。
var SIGN_DONE_KEY = 'SIGN_DONE';
var MAX_SIGN_DONE = 30;
function signDone_(body, me) {
  var ids = Array.isArray(body.ids) ? body.ids.map(String) : [];
  if (!ids.length) return { ok: false, error: '請先勾選要標示已完成的表單' };
  if (ids.length > MAX_SIGN_DONE) return { ok: false, error: '一次最多 ' + MAX_SIGN_DONE + ' 張' };
  var q = readJson_(SIGN_DONE_KEY) || [];
  if (q.length + ids.length > MAX_SIGN_DONE) return { ok: false, error: '還有 ' + q.length + ' 筆已完成通知等著發送到釘釘(公司電腦沒開機或釘釘發送失敗?),請稍後再試' };
  var now = Date.now(), recs = [], missing = 0;
  ids.forEach(function (id) {
    var rec = readJson_(SIGN_PREFIX + id);
    if (!rec) { missing++; return; }
    recs.push(rec);
    q.push({ id: rec.id, ts: now, name: rec.name || '', prog: rec.prog, docType: rec.docType, docNo: rec.docNo, vendor: rec.vendor || '' });
  });
  if (recs.length) {
    props_().setProperty(SIGN_DONE_KEY, JSON.stringify(q));   // 先記通知佇列,成功了才刪表單
    recs.forEach(function (rec) { props_().deleteProperty(SIGN_PREFIX + rec.id); });
  }
  return { ok: true, done: recs.length, missing: missing };
}

function signDoneAck_(idsCsv) {
  var ids = String(idsCsv || '').split(',').filter(String);
  var q = readJson_(SIGN_DONE_KEY) || [];
  var left = q.filter(function (x) { return ids.indexOf(x.id) === -1; });
  if (left.length) props_().setProperty(SIGN_DONE_KEY, JSON.stringify(left)); else props_().deleteProperty(SIGN_DONE_KEY);
  return { ok: true, removed: q.length - left.length };
}

// ---------- 表單名稱 / 程式代碼對照清單(網頁「手動新增」下拉選單用;可在網頁編輯) ----------
// 沒編輯過是 null,網頁就用對照表 Excel(隨 data.enc 發布)的預設清單;編輯過就整份存在 SIGN_PROGS,
// 並隨 pull 帶回給電腦端,辨識程式也用這份校正標題列的程式代碼。編輯權限:管理者或 erp_sign。
var SIGN_PROGS_KEY = 'SIGN_PROGS';
var MAX_SIGN_PROGS = 100;
function getSignProgs_() { var v = readJson_(SIGN_PROGS_KEY); return Array.isArray(v) ? v : null; }

function saveSignProgs_(body) {
  var list = Array.isArray(body.progs) ? body.progs : null;
  if (!list) return { ok: false, error: '清單格式不正確' };
  if (list.length > MAX_SIGN_PROGS) return { ok: false, error: '最多 ' + MAX_SIGN_PROGS + ' 筆' };
  var out = [], seen = {};
  for (var i = 0; i < list.length; i++) {
    var x = list[i] || {};
    var name = clip_(x.name, 30).replace(/^\s+|\s+$/g, ''), code = String(x.code || '').replace(/\s+/g, '').toUpperCase();
    if (!name && !code) continue;   // 空白列略過
    if (!name) return { ok: false, error: '第 ' + (i + 1) + ' 列:表單名稱不可空白' };
    if (!/^[A-Z0-9]{4,10}$/.test(code)) return { ok: false, error: '第 ' + (i + 1) + ' 列:程式代碼要 4~10 碼英文字母或數字' };
    var k = name + '|' + code;
    if (seen[k]) continue;
    seen[k] = true;
    out.push({ name: name, code: code });
  }
  var raw = JSON.stringify(out);
  if (encodeURIComponent(raw).replace(/%[0-9A-F]{2}/g, 'x').length > 8500) return { ok: false, error: '清單太長(名稱請簡短一點)' };
  props_().setProperty(SIGN_PROGS_KEY, raw);
  return { ok: true, progs: out };
}

// 網頁上手動新增 / 修改一張(有 id 就是修改)
function saveSignForm_(body, user) {
  var c = cleanSignFields_(body);
  if (c.error) return { ok: false, error: c.error };
  var all = listSignForms_();
  var id = String(body.id || '');
  var rec;
  if (id) {
    rec = all.filter(function (r) { return r.id === id; })[0];
    if (!rec) return { ok: false, error: '這張已經不存在,請重新整理' };
    if (!canEditSign_(rec, user.email)) return { ok: false, error: '只能修改自己新增的表單' };
  } else {
    if (all.length >= MAX_SIGN_FORMS) return { ok: false, error: '待簽核表單已達上限(' + MAX_SIGN_FORMS + ' 張),請先刪除不用的' };
    rec = { id: newId_(), ts: Date.now(), n: 1, by: user.email, src: '手動', conf: 'high' };
  }
  if (findSignForm_(all, c.prog, c.docType, c.docNo, rec.id)) return { ok: false, error: '這張表單已經在清單中了' };
  rec.name = c.name; rec.prog = c.prog; rec.docType = c.docType; rec.docNo = c.docNo; rec.vendor = c.vendor;
  if (id) { rec.conf = 'high'; rec.f = ''; }   // 人工確認過,不再標示辨識不確定 / 失敗
  props_().setProperty(SIGN_PREFIX + rec.id, JSON.stringify(rec));
  if (!id) queueSignNotify_(rec);   // 新增(不是修改)才通知
  return { ok: true, form: rec };
}

// 「ERP 查詢」結果勾選送簽:一次加入多張到待簽核清單(同一張已在清單就略過)
function addSignForms_(body, user) {
  var items = Array.isArray(body.items) ? body.items.slice(0, 100) : [];
  if (!items.length) return { ok: false, error: '請先勾選要送簽的單據' };
  var all = listSignForms_(), added = 0, skipped = [];
  items.forEach(function (it) {
    it = it || {};
    var label = clip_(it.docType, 6) + '-' + clip_(it.docNo, 16);
    var c = cleanSignFields_(it);
    if (c.error) { skipped.push({ doc: label, reason: c.error }); return; }
    if (findSignForm_(all, c.prog, c.docType, c.docNo, '')) { skipped.push({ doc: label, reason: '已在待簽核清單中' }); return; }
    if (all.length >= MAX_SIGN_FORMS) { skipped.push({ doc: label, reason: '待簽核清單已達上限' }); return; }
    var rec = { id: newId_(), ts: Date.now(), n: 1, by: user.email, src: '查詢', conf: 'high',
                name: c.name, prog: c.prog, docType: c.docType, docNo: c.docNo, vendor: c.vendor };
    props_().setProperty(SIGN_PREFIX + rec.id, JSON.stringify(rec));
    queueSignNotify_(rec);
    all.push(rec);
    added++;
  });
  return { ok: true, added: added, skipped: skipped };
}

// 刪除:需要權限 sign_del(待簽核:刪除項目);例外:上傳者可以刪除自己上傳的那一張。全部清除只限有權限的人
function deleteSignForm_(body, me) {
  if (body.all === true) {
    if (!me.perms.sign_del) return { ok: false, error: '您沒有「待簽核:刪除項目」的權限' };
    var n = 0;
    listSignForms_().forEach(function (r) { props_().deleteProperty(SIGN_PREFIX + r.id); n++; });
    return { ok: true, removed: n };
  }
  var id = String(body.id || '');
  var raw = id ? props_().getProperty(SIGN_PREFIX + id) : null;
  if (raw === null) return { ok: false, error: '這筆已經不存在,請重新整理' };
  if (!me.perms.sign_del) {
    var rec = null;
    try { rec = JSON.parse(raw); } catch (err) { rec = null; }
    if (!rec || normEmail_(rec.by) !== normEmail_(me.email)) return { ok: false, error: '只能刪除自己上傳的表單(刪除別人的需要「待簽核:刪除項目」權限)' };
  }
  props_().deleteProperty(SIGN_PREFIX + id);
  return { ok: true, removed: 1 };
}

// 送出簽核請求:body.ids = 勾選的表單 id。請求內容(單別/單號等)在送出當下存成快照,執行期間再改清單也不影響
function requestSign_(body, user) {
  var v = puriView_('sign');
  if (v.queued) return { ok: false, error: '已有簽核請求排隊中,請稍候' };
  if (v.status && v.status.state === 'running') return { ok: false, error: '簽核正在執行中' };
  var ids = Array.isArray(body.ids) ? body.ids.map(String) : [];
  if (!ids.length) return { ok: false, error: '請先勾選要簽核的表單' };
  if (ids.length > MAX_SIGN_ITEMS) return { ok: false, error: '一次最多送出 ' + MAX_SIGN_ITEMS + ' 張' };
  var byId = {};
  listSignForms_().forEach(function (r) { byId[r.id] = r; });
  var items = [];
  for (var i = 0; i < ids.length; i++) {
    var r = byId[ids[i]];
    if (!r) return { ok: false, error: '有表單已經不存在,請重新整理後再勾選' };
    if (!body.checked || body.checked[r.id] !== r.prog + '|' + r.docType + '|' + r.docNo) {
      return { ok: false, error: r.docType + '-' + r.docNo + ' 的內容在檢查後有變動,沒有送簽,請重新整理後再勾選' };
    }
    items.push({ id: r.id, name: r.name || '', prog: r.prog, docType: r.docType, docNo: r.docNo, vendor: r.vendor || '', by: displayName_(r.by), img: r.imgUrl || '' });   // by = 上傳者姓名(寫進待簽核清單「上傳者」欄)
  }
  props_().setProperty(KINDS.sign.reqKey, JSON.stringify({ ts: Date.now(), by: user.email, items: items }));
  return { ok: true, count: items.length };
}

// 電腦端已把請求裡的表單寫進 WMS.xlsx「待簽核清單」:從網站清單移除這幾張、清掉請求、狀態記為完成
function signAck_(ts, msg) {
  var req = readJson_(KINDS.sign.reqKey);
  if (!req) return { ok: true, removed: 0 };
  if (ts && String(req.ts) !== String(ts)) return { ok: false, error: '請求已變更' };
  var removed = 0;
  (req.items || []).forEach(function (it) {
    if (props_().getProperty(SIGN_PREFIX + it.id) !== null) { props_().deleteProperty(SIGN_PREFIX + it.id); removed++; }
  });
  props_().deleteProperty(KINDS.sign.reqKey);
  props_().setProperty(KINDS.sign.statusKey, JSON.stringify({ state: 'done', msg: clip_(msg, 300), ts: Date.now(), by: req.by || '' }));
  return { ok: true, removed: removed };
}

// ---------- ERP 查詢(製令 / 製令變更 / 採購單 / 採購變更):網頁送出條件 → 電腦端在 ERP 查詢 → 清單回傳網頁 ----------
var ERPQ_PERM = { moq: 'erp_mo', mochg: 'erp_mo', miq: 'erp_mo', mrq: 'erp_mo', mfq: 'erp_mo',
                  poq: 'erp_po', pochg: 'erp_po', prq: 'erp_po', rcq: 'erp_po', rtq: 'erp_po', lbr: 'label', sgv: '*', sgc: '*',
                  slq: 'erp_sales', srq: 'erp_sales', coq: 'erp_co', cochg: 'erp_co',
                  ivi: 'erp_inv', ivz: 'erp_inv', ivs: 'erp_inv', ivq: 'erp_inv', ivh: 'erp_inv' };
var ERPQ_PERM_NAME = { label: '標籤', erp_mo: 'ERP:製造命令', erp_po: 'ERP:採購單', erp_sales: 'ERP:銷貨單', erp_co: 'ERP:客戶訂單', erp_inv: 'ERP:庫存異動' };
var ERPQ_QUEUE_KEY = 'ERPQ_QUEUE';     // [{id, kind, cond, by, ts, state(queued/running/done/error), msg, parts, n}]
var ERPQ_RES_PREFIX = 'erpqr_';        // 結果分段存放:erpqr_<id>_<段>
var ERPQ_KEEP = 12;                    // 只保留最近幾筆查詢(含結果)
var ERPQ_CHUNK = 2500;                 // 舊格式(Script Properties,屬性值 9KB 上限)
var ERPQ_GZ_CHUNK = 90000;             // 新格式:gzip+base64 存在 CacheService(每個值上限 100KB)
var ERPQ_CACHE_S = 6 * 3600;           // 結果保存 6 小時(CacheService 上限)
var ERPQ_MAX_CHARS = 1500000;          // 單次結果上限(含單身;太大就截斷列數)
var ERPQ_STALE_MS = 30 * 60 * 1000;    // 執行中超過 30 分鐘沒回報就當失敗
var ERPQ_BUSY_MS = 6 * 60 * 1000;      // 同一人同類查詢擋重送的時間(網頁最少等 5 分鐘就放棄,不能鎖到 30 分鐘)

function erpqQueue_() { return readJson_(ERPQ_QUEUE_KEY) || []; }
function erpqSave_(q) { props_().setProperty(ERPQ_QUEUE_KEY, JSON.stringify(q)); }
function erpqPartKeys_(r) {
  var keys = [];
  for (var i = 0; i < (r.parts || 0); i++) keys.push(ERPQ_RES_PREFIX + r.id + '_' + i);
  return keys;
}
function erpqDropResult_(r) {
  var keys = erpqPartKeys_(r);
  if (r.gz) { if (keys.length) CacheService.getScriptCache().removeAll(keys); }
  else keys.forEach(function (k) { props_().deleteProperty(k); });
}

function erpqRequest_(body, me) {
  var kind = String(body.kind || '');
  if (!ERPQ_PERM[kind]) return { ok: false, error: '查詢種類不正確' };
  // lbr(標籤待列印清單的進貨物料)所有登入的人都能用,其他依各自的權限
  if (ERPQ_PERM[kind] !== '*' && !me.perms[ERPQ_PERM[kind]]) return { ok: false, error: '您沒有「' + ERPQ_PERM_NAME[ERPQ_PERM[kind]] + '」的權限' };
  var c = body.cond || {}, cond = {};
  // sgv = 待簽核清單「查看」;sgc = 送簽前檢查確認碼(只回每張單的確認碼,公司電腦端 erpq_sql._sign_check)
  if (kind === 'sgv' || kind === 'sgc') {   // 一次查多張(程式|單別|單號),每張依程式檢查對應的查詢權限(有「待簽核表單確認」權限也可以)
    var docs = (Array.isArray(c.docs) ? c.docs : []).slice(0, 20).map(function (d) { return clip_(d, 40).toUpperCase(); })
      .filter(function (d) { return /^[A-Z0-9]{4,10}\|\d{3,6}\|\d{6,16}$/.test(d); });
    if (!docs.length) return { ok: false, error: '請先勾選要查看的表單' };
    var permOf = function (prog) {
      if (/^PURI/.test(prog)) return 'erp_po';
      if (/^MOCI/.test(prog)) return 'erp_mo';
      if (/^COPI0[67]/.test(prog)) return 'erp_co';
      if (/^COPI/.test(prog)) return 'erp_sales';
      if (/^INVI/.test(prog)) return 'erp_inv';
      return '';
    };
    // sgc 只回「確認碼是不是 N」,待簽核頁所有登入同仁(包含只能手動新增 / 上傳截圖的人)新增表單前都要能檢查,不另外檢查查詢權限;sgv 才看內容
    var deny = kind === 'sgc' ? [] : docs.filter(function (d) { var p = permOf(d.split('|')[0]); return !me.perms.erp_sign && (!p || !me.perms[p]); });
    if (deny.length) return { ok: false, error: '沒有查看權限:' + deny.map(function (d) { return d.replace(/\|/g, ' '); }).join('、') };
    cond.docs = docs;
  }
  // code / name / spec / qty / wh = 庫存狀態查詢(ivq)的品號 / 品名 / 規格 / 庫存數量 / 主要庫別;
  // 歷史異動(ivh)用 code(品號)、wh(庫別)、dfrom / dto(日期區間)
  var CKEYS = ['proj', 'prod', 'type', 'no', 'confirm', 'code', 'name', 'spec', 'qty', 'wh', 'dfrom', 'dto'];
  CKEYS.forEach(function (k) { var v = clip_(c[k], 40); if (v) cond[k] = v; });
  if (cond.confirm && ['N', 'Y'].indexOf(cond.confirm) < 0) delete cond.confirm;
  // 各條件的比較方式(同 ERP 查詢對話框):= >= <= <> %like% %like like%;沒給就用舊的預設(單別相同、單號開頭相同)
  var OPS = ['=', '>=', '<=', '<>', '%like%', '%like', 'like%'];
  CKEYS.forEach(function (k) {
    var o = String(c['op_' + k] || '');
    if (cond[k] && OPS.indexOf(o) !== -1) cond['op_' + k] = o;
  });
  if (!Object.keys(cond).length) return { ok: false, error: '請至少輸入一個查詢條件' };
  // 庫存狀態:有「cost」權限的帳號才附庫存成本、最近進價(旗標由這裡依權限加上,網頁送的 cost 不採用)
  if ((kind === 'ivq' || kind === 'ivh') && me.perms.cost) cond.cost = '1';
  var q = erpqQueue_();
  var busy = q.filter(function (r) { return r.by === me.email && r.kind === kind && (r.state === 'queued' || r.state === 'running') && Date.now() - r.ts < ERPQ_BUSY_MS; });
  if (busy.length) return { ok: false, error: '上一筆查詢還在執行中,請稍候' };
  var rec = { id: Utilities.getUuid().replace(/-/g, '').slice(0, 12), kind: kind, cond: cond, by: me.email, ts: Date.now(), state: 'queued', msg: '', parts: 0, n: 0 };
  q.push(rec);
  while (q.length > ERPQ_KEEP) { var old = q.shift(); erpqDropResult_(old); }
  erpqSave_(q);
  return { ok: true, request: rec };
}

function erpqView_(r, withResult) {
  if (!r) return null;
  var v = { id: r.id, kind: r.kind, cond: r.cond, by: r.by, ts: r.ts, state: r.state, msg: r.msg, n: r.n, done: r.done || 0 };
  if ((v.state === 'queued' || v.state === 'running') && Date.now() - r.ts > ERPQ_STALE_MS) { v.state = 'error'; v.msg = '電腦端超過 30 分鐘沒有回報,請再查一次'; }
  if (withResult && r.state === 'done' && r.parts) {
    var keys = erpqPartKeys_(r), txt = '';
    try {
      if (r.gz) {
        var got = CacheService.getScriptCache().getAll(keys), b64 = '';
        for (var i = 0; i < keys.length; i++) {
          if (!got[keys[i]]) throw new Error('expired');
          b64 += got[keys[i]];
        }
        txt = Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip')).getDataAsString('UTF-8');
      } else {
        keys.forEach(function (k) { txt += props_().getProperty(k) || ''; });
      }
      v.result = JSON.parse(txt);
    } catch (err) {
      v.result = null;
      v.msg = String(err && err.message) === 'expired' ? '查詢結果已超過 6 小時被清除,請再查一次' : '結果讀取失敗';
    }
  }
  return v;
}

// 網頁:id 指定一筆,或 kind 取這個人這種查詢的最新一筆
function erpqGet_(body, me) {
  var q = erpqQueue_(), r = null;
  if (body.id) r = q.filter(function (x) { return x.id === String(body.id); })[0];
  else if (body.kind) r = q.filter(function (x) { return x.kind === String(body.kind) && x.by === me.email; }).pop();
  if (r && r.by !== me.email && !me.isAdmin) r = null;
  return { ok: true, request: erpqView_(r, true) };
}

// 電腦端(監看程式):取走最早一筆排隊中的查詢,標記為執行中
function erpqClaim_() {
  var q = erpqQueue_();
  for (var i = 0; i < q.length; i++) {
    if (q[i].state === 'queued') {
      q[i].state = 'running';
      q[i].claimed = Date.now();
      erpqSave_(q);
      return { ok: true, pending: true, request: q[i] };
    }
  }
  return { ok: true, pending: false };
}

// 執行端回報結果:{id, ok, cols:[欄名], rows:[[值...]], msg}
function erpqResult_(body) {
  var q = erpqQueue_();
  var r = q.filter(function (x) { return x.id === String(body.id || ''); })[0];
  if (!r) return { ok: false, error: '找不到這筆查詢' };
  erpqDropResult_(r);
  r.parts = 0; r.n = 0; r.done = Date.now();
  if (!body.ok) {
    r.state = 'error';
    r.msg = clip_(body.msg || '查詢失敗', 200);
  } else {
    var clipCols = function (a) { return (Array.isArray(a) ? a : []).slice(0, 40).map(function (c) { return clip_(c, 30); }); };
    var clipRows = function (a, n) {
      return (Array.isArray(a) ? a : []).map(function (row) {
        return (Array.isArray(row) ? row : []).slice(0, n).map(function (v) { return v === null || v === undefined ? '' : clip_(v, 80); });
      });
    };
    if (Array.isArray(body.docs)) {   // 待簽核清單「查看」:每張單各自的單頭 / 單身
      var vdocs = body.docs.slice(0, 40).map(function (d) {
        var cc = clipCols(d.cols), dc = clipCols(d.dcols);
        return { doc: clip_(d.doc, 40), prog: clip_(d.prog, 12), title: clip_(d.title, 20), error: clip_(d.error || '', 120),
                 cols: cc, row: clipRows([d.row || []], cc.length)[0] || [], dcols: dc, lines: clipRows((d.lines || []).slice(0, 300), dc.length) };
      });
      body.cols = []; body.rows = []; body.dcols = []; body.details = [];
      body.__docs = vdocs;
    }
    var cols = clipCols(body.cols), dcols = clipCols(body.dcols);
    var rows = clipRows(body.rows, cols.length);
    var details = rows.map(function (_, i) {   // 單身:與 rows 一一對應,null = 沒有附單身
      var d = Array.isArray(body.details) ? body.details[i] : null;
      return Array.isArray(d) ? clipRows(d, dcols.length) : null;
    });
    var pack = function () {
      if (body.__docs) return JSON.stringify({ cols: [], rows: [], docs: body.__docs });
      return JSON.stringify(dcols.length ? { cols: cols, rows: rows, dcols: dcols, details: details } : { cols: cols, rows: rows });
    };
    var total = rows.length, txt = pack();
    while (txt.length > ERPQ_MAX_CHARS && rows.length > 1) {
      var keep = Math.floor(rows.length * 0.8);
      rows = rows.slice(0, keep);
      details = details.slice(0, keep);
      txt = pack();
    }
    var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(txt, 'application/json')).getBytes());
    var parts = {}, i;
    for (i = 0; i * ERPQ_GZ_CHUNK < b64.length; i++) parts[ERPQ_RES_PREFIX + r.id + '_' + i] = b64.slice(i * ERPQ_GZ_CHUNK, (i + 1) * ERPQ_GZ_CHUNK);
    CacheService.getScriptCache().putAll(parts, ERPQ_CACHE_S);
    r.gz = 1;
    r.parts = i;
    r.n = rows.length;
    r.state = 'done';
    r.msg = clip_(body.msg || '', 200) + (rows.length < total ? '(共 ' + total + ' 筆,只顯示前 ' + rows.length + ' 筆)' : '');
  }
  erpqSave_(q);
  return { ok: true };
}

// 執行端(Claude)回報逐張結果:done 的從清單移除;failed 的留著並寫上失敗原因,網頁會標示
function signResult_(body) {
  var done = Array.isArray(body.done) ? body.done.map(String) : [];
  var failed = Array.isArray(body.failed) ? body.failed : [];
  var removed = 0, marked = 0;
  done.forEach(function (id) {
    if (props_().getProperty(SIGN_PREFIX + id) !== null) { props_().deleteProperty(SIGN_PREFIX + id); removed++; }
  });
  failed.forEach(function (x) {
    if (!x) return;
    var rec = readJson_(SIGN_PREFIX + String(x.id || ''));
    if (!rec) return;
    rec.f = '⚠ 失敗:' + clip_(x.reason, 60);
    props_().setProperty(SIGN_PREFIX + rec.id, JSON.stringify(rec));
    marked++;
  });
  return { ok: true, removed: removed, marked: marked };
}

// ---------- 截圖上傳(同事把截圖貼到網頁 -> 暫存 -> 電腦端取回辨識) ----------
// 圖片(base64)切成每段 90KB 放進 CacheService(最長保留 6 小時),狀態記在屬性 si_<id>。
// 電腦端排程約每分鐘 pull 一次,取走排隊中的圖片 -> 辨識 -> signforms_push -> signimg_report。

var SIGNIMG_PREFIX = 'si_';
var SIGNIMG_PART = 90000;
var SIGNIMG_MAX_B64 = 2200000;      // 約 1.6 MB 的圖片
var SIGNIMG_TTL = 21600;            // CacheService 上限 6 小時
var SIGNIMG_CLAIM_MS = 3 * 60 * 1000;
var MAX_SIGNIMG_PENDING = 20;
var KEEP_SIGNIMG = 30;

function signImgKey_(id, n) { return 'img_' + id + '_' + n; }

// 圖片暫存最長 6 小時(CacheService 到期會自動刪除)。超過這個時間還沒辨識完的,狀態改成「逾時」並確實清掉暫存;
// 狀態紀錄(很小,沒有圖片)保留 3 天後刪除。
function expireSignImages_(list) {
  var now = Date.now();
  list.forEach(function (r) {
    if ((r.state === 'queued' || r.state === 'processing') && now - r.ts > SIGNIMG_TTL * 1000) {
      var keys = [];
      for (var i = 0; i < (r.parts || 0); i++) keys.push(signImgKey_(r.id, i));
      if (keys.length) CacheService.getScriptCache().removeAll(keys);
      r.state = 'error'; r.msg = '逾時:超過 6 小時沒有辨識,圖片已自動刪除,請重新上傳'; r.doneAt = now;
      props_().setProperty(SIGNIMG_PREFIX + r.id, JSON.stringify(r));
    }
  });
  return list;
}

function listSignImages_() {
  var out = listByPrefix_(SIGNIMG_PREFIX);
  out.sort(function (a, b) { return b.ts - a.ts; });
  var now = Date.now();
  out = out.filter(function (r) {
    if (now - r.ts > 3 * 24 * 3600 * 1000) { props_().deleteProperty(SIGNIMG_PREFIX + r.id); return false; }   // 3 天前的狀態紀錄
    return true;
  });
  return expireSignImages_(out);
}

function uploadSignImage_(body, user) {
  var data = String(body.data || '');
  var m = data.match(/^data:[^;,]*;base64,/);
  if (m) data = data.slice(m[0].length);
  if (data.length < 200 || !/^[A-Za-z0-9+\/]+=*$/.test(data)) return { ok: false, error: '圖片資料不正確' };
  if (data.length > SIGNIMG_MAX_B64) return { ok: false, error: '圖片太大(上限約 1.6 MB),請只截取 ERP 視窗,不要截整個螢幕' };
  var all = listSignImages_();
  var pending = all.filter(function (r) { return r.state === 'queued' || r.state === 'processing'; }).length;
  if (pending >= MAX_SIGNIMG_PENDING) return { ok: false, error: '還有 ' + pending + ' 張圖片等待辨識,請稍後再傳' };
  var id = newId_();
  var parts = Math.ceil(data.length / SIGNIMG_PART);
  var obj = {};
  for (var i = 0; i < parts; i++) obj[signImgKey_(id, i)] = data.substr(i * SIGNIMG_PART, SIGNIMG_PART);
  CacheService.getScriptCache().putAll(obj, SIGNIMG_TTL);
  var rec = { id: id, ts: Date.now(), by: user.email, name: clip_(body.name, 40), parts: parts, size: data.length, state: 'queued', msg: '', n: 0 };
  props_().setProperty(SIGNIMG_PREFIX + id, JSON.stringify(rec));
  saveSignImageFile_(id, data, rec.ts, user.email);   // 另存一份到雲端硬碟(7 天),讓待簽核清單有圖片連結;失敗不影響辨識
  all.unshift(rec);
  all.slice(KEEP_SIGNIMG).forEach(function (r) { removeSignImage_(r); });   // 只留最近的狀態紀錄
  return { ok: true, id: id };
}

// ---------- 截圖存檔(Google 雲端硬碟「ATK/待簽核截圖」,保留 7 天,到期移到垃圾桶並清掉清單上的連結) ----------
// 需要雲端硬碟授權:第一次請在 Apps Script 編輯器執行 authorizeDrive() 並同意授權;沒授權時只是沒有圖片連結,其他功能照常。
var SIGNFILE_PREFIX = 'sf_';
var SIGNFILE_DAYS = 7;
var SIGNFILE_FOLDER = '待簽核截圖';
var SIGNFILE_PURGE_KEY = 'SIGNFILE_LAST_PURGE';

function signFolder_() {
  var it = DriveApp.getFoldersByName(SIGNFILE_FOLDER);
  if (it.hasNext()) return it.next();
  var f = DriveApp.getRootFolder().createFolder(SIGNFILE_FOLDER);   // 不可放進「ATK」資料夾(那是別的用途、有共用)
  try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* 網域不允許就只有擁有者能開 */ }
  return f;
}

// 在編輯器手動執行一次,取得雲端硬碟授權並建立資料夾
function authorizeDrive() { return signFolder_().getUrl(); }

function imageMime_(b64) {
  return b64.indexOf('/9j/') === 0 ? 'image/jpeg' : b64.indexOf('UklGR') === 0 ? 'image/webp' : 'image/png';
}

function saveSignImageFile_(id, b64, ts, email) {
  try {
    var mime = imageMime_(b64), ext = mime === 'image/jpeg' ? 'jpg' : mime === 'image/webp' ? 'webp' : 'png';
    var who = String(email || '').split('@')[0].replace(/[^A-Za-z0-9_.-]/g, '');
    var name = Utilities.formatDate(new Date(ts), 'Asia/Taipei', 'yyyyMMdd-HHmmss') + '_' + who + '_' + id + '.' + ext;
    var file = signFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime, name));
    try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* 同上 */ }
    var rec = { id: id, fileId: file.getId(), url: file.getUrl(), ts: ts, by: email };
    props_().setProperty(SIGNFILE_PREFIX + id, JSON.stringify(rec));
    return rec;
  } catch (e) {
    return null;
  }
}

// 超過保留天數的截圖:檔案移到垃圾桶、紀錄刪除、清單上對應的連結清空。每小時最多做一次(由 pull 帶動)
function purgeSignFiles_() {
  var now = Date.now(), last = Number(props_().getProperty(SIGNFILE_PURGE_KEY) || 0);
  if (now - last < 3600 * 1000) return 0;
  props_().setProperty(SIGNFILE_PURGE_KEY, String(now));
  var old = listByPrefix_(SIGNFILE_PREFIX).filter(function (r) { return now - r.ts > SIGNFILE_DAYS * 24 * 3600 * 1000; });
  if (!old.length) return 0;
  var gone = {};
  old.forEach(function (r) {
    try { DriveApp.getFileById(r.fileId).setTrashed(true); } catch (e) { /* 檔案已被刪除或沒授權 */ }
    props_().deleteProperty(SIGNFILE_PREFIX + r.id);
    gone[r.id] = true;
  });
  listSignForms_().forEach(function (f) {
    if (f.imgId && gone[f.imgId]) { delete f.imgId; delete f.imgUrl; props_().setProperty(SIGN_PREFIX + f.id, JSON.stringify(f)); }
  });
  return old.length;
}

function removeSignImage_(rec) {
  var keys = [];
  for (var i = 0; i < (rec.parts || 0); i++) keys.push(signImgKey_(rec.id, i));
  if (keys.length) CacheService.getScriptCache().removeAll(keys);
  props_().deleteProperty(SIGNIMG_PREFIX + rec.id);
}

// 電腦端 pull 時呼叫:取走排隊中的圖片(標記處理中;處理中超過 3 分鐘沒回報的視為失敗重來)
function claimSignImages_() {
  var now = Date.now(), out = [];
  listSignImages_().forEach(function (r) {
    if (r.state === 'queued' || (r.state === 'processing' && now - (r.claimedAt || 0) > SIGNIMG_CLAIM_MS)) {
      r.state = 'processing'; r.claimedAt = now;
      props_().setProperty(SIGNIMG_PREFIX + r.id, JSON.stringify(r));
      out.push({ id: r.id, parts: r.parts, by: r.by, ts: r.ts, name: r.name });
    }
  });
  return out.reverse();   // 舊的先處理
}

function getSignImagePart_(id, n) {
  var v = CacheService.getScriptCache().get(signImgKey_(String(id), parseInt(n, 10)));
  if (v === null) return { ok: false, error: '圖片已過期或不存在' };
  return { ok: true, data: v };
}

function reportSignImage_(id, state, msg, n) {
  var rec = readJson_(SIGNIMG_PREFIX + String(id));
  if (!rec) return { ok: false, error: '找不到這張圖片' };
  if (['done', 'error'].indexOf(state) === -1) return { ok: false, error: '狀態不正確' };
  var keys = [];
  for (var i = 0; i < (rec.parts || 0); i++) keys.push(signImgKey_(rec.id, i));
  if (keys.length) CacheService.getScriptCache().removeAll(keys);   // 辨識完就不需要圖片了
  rec.state = state; rec.msg = clip_(msg, 120); rec.n = parseInt(n, 10) || 0; rec.doneAt = Date.now();
  props_().setProperty(SIGNIMG_PREFIX + rec.id, JSON.stringify(rec));
  return { ok: true };
}

// ---------- 自動執行排程(ERP 頁「設定」;由本機排程每 5 分鐘取回並依時間啟動) ----------
// SCHEDULES:{ <job>: { enabled, start: 'HH:MM', end: 'HH:MM', interval: 分鐘, skipSat, skipSun, updatedAt, by } }
// 每天 start 起每 interval 分鐘執行一次,到 end 為止;skipSat / skipSun 為 true 時該天不執行。

// ---------- 通知(ERP 設定頁「通知」,2026-11-27):管理者設定通知人員與時間,電腦端(apply_edits → notify_jobs.py)到時間檢查並發釘釘 ----------
var NOTIFY_KEY = 'NOTIFY_CFG';            // { mfin: {enabled, email, weekday(0=週日…6=週六), time 'HH:MM', updatedAt, by} }
var NOTIFY_STATUS_KEY = 'NOTIFY_STATUS';  // 電腦端回報的最近一次執行結果 { mfin: {ts, ok, n, msg} }
var NOTIFY_JOBS = { mfin: '生產入庫' };
function getNotifyCfg_() { return readJson_(NOTIFY_KEY) || {}; }
// 帶給電腦端:附上通知人員目前的姓名(名單改名後通知也跟著改)
function notifyForPull_() {
  var cfg = getNotifyCfg_(), out = {};
  Object.keys(cfg).forEach(function (k) {
    var c = cfg[k] || {};
    out[k] = { enabled: c.enabled === true, email: c.email || '', name: c.email ? displayName_(c.email) : '',
               weekday: c.weekday, time: c.time || '', updatedAt: c.updatedAt || 0 };
  });
  return out;
}
function notifyAction_(body, user) {
  var cfg = getNotifyCfg_();
  var users = listUsers_().filter(function (u) { return u.enabled; })
    .map(function (u) { return { email: u.email, name: u.name || u.email.split('@')[0] }; });
  var view = function () { return { ok: true, notify: getNotifyCfg_(), status: readJson_(NOTIFY_STATUS_KEY) || {}, jobs: NOTIFY_JOBS, users: users }; };
  if (body.action === 'notify_get') return view();
  if (body.action !== 'notify_set') return { ok: false, error: '不支援的動作' };
  var job = String(body.job || '');
  if (!NOTIFY_JOBS.hasOwnProperty(job)) return { ok: false, error: '不支援的通知項目' };
  var email = normEmail_(body.email || ''), weekday = parseInt(body.weekday, 10), time = String(body.time || '');
  var enabled = body.enabled === true;
  if (enabled && !users.some(function (u) { return normEmail_(u.email) === email; })) return { ok: false, error: '請從登錄名單選擇通知人員' };
  if (!(weekday >= 0 && weekday <= 6)) return { ok: false, error: '星期不正確' };
  if (!isHm_(time)) return { ok: false, error: '時間格式不正確' };
  cfg[job] = { enabled: enabled, email: email, weekday: weekday, time: time, updatedAt: Date.now(), by: user.email };
  props_().setProperty(NOTIFY_KEY, JSON.stringify(cfg));
  return view();
}
// 電腦端回報執行結果(sync key)
function notifyReport_(p) {
  var job = String(p.job || '');
  if (!NOTIFY_JOBS.hasOwnProperty(job)) return { ok: false, error: '不支援的通知項目' };
  var st = readJson_(NOTIFY_STATUS_KEY) || {};
  st[job] = { ts: Date.now(), ok: String(p.ok) === '1', n: parseInt(p.n, 10) || 0, msg: clip_(p.msg, 200) };
  props_().setProperty(NOTIFY_STATUS_KEY, JSON.stringify(st));
  return { ok: true };
}

var SCHEDULES_KEY = 'SCHEDULES';
var SCHED_JOBS = { wms: 'WMS更新' };   // 可設定自動執行的執行鍵
var SCHED_MIN_INTERVAL = 30;
var SCHED_MAX_INTERVAL = 1440;

function getSchedules_() { return readJson_(SCHEDULES_KEY) || {}; }

function isHm_(v) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(v || '')); }

function scheduleAction_(body, user) {
  var all = getSchedules_();
  if (body.action === 'sched_get') return { ok: true, schedules: all, jobs: SCHED_JOBS };

  var job = String(body.job || '');
  if (!SCHED_JOBS.hasOwnProperty(job)) return { ok: false, error: '不支援的執行鍵' };

  if (body.action === 'sched_delete') {
    delete all[job];
  } else if (body.action === 'sched_set') {
    var start = String(body.start || ''), end = String(body.end || '');
    var interval = parseInt(body.interval, 10);
    if (!isHm_(start) || !isHm_(end)) return { ok: false, error: '時間格式不正確' };
    if (start >= end) return { ok: false, error: '結束時間必須晚於開始時間' };
    if (!(interval >= SCHED_MIN_INTERVAL && interval <= SCHED_MAX_INTERVAL)) {
      return { ok: false, error: '間隔必須介於 30 分鐘到 24 小時之間' };
    }
    all[job] = {
      enabled: body.enabled !== false, start: start, end: end, interval: interval,
      skipSat: body.skipSat === true, skipSun: body.skipSun === true,   // 勾選的日子不自動執行
      updatedAt: Date.now(), by: user.email
    };
  } else {
    return { ok: false, error: '不支援的動作' };
  }
  props_().setProperty(SCHEDULES_KEY, JSON.stringify(all));
  return { ok: true, schedules: all, jobs: SCHED_JOBS };
}

// ---------- 編輯畫面的下拉選單項目(類別 / 儲放地點) ----------
// 存在指令碼屬性 OPTIONS(JSON:{category:[...], location:[...]}),所有登入者共用。
// 某欄位尚未設定過時回傳 null,由前端用現有資料的值當初始選項。

var OPTIONS_KEY = 'OPTIONS';
var MAX_OPTIONS = 100;       // 每個欄位最多項目數
var MAX_OPTION_LEN = 30;     // 單一項目最長字數

function getOptions_() {
  try { return JSON.parse(props_().getProperty(OPTIONS_KEY) || '{}') || {}; } catch (err) { return {}; }
}

function cleanList_(arr) {
  var seen = {}, out = [];
  (Array.isArray(arr) ? arr : []).forEach(function (x) {
    var v = clip_(x, MAX_OPTION_LEN);
    if (v && !seen[v]) { seen[v] = true; out.push(v); }
  });
  return out.slice(0, MAX_OPTIONS);
}

// op: 'add' | 'remove';seed 只在該欄位尚未設定過時當作起始清單
function changeOption_(body) {
  var field = body.field;
  if (field !== 'category' && field !== 'location') return { ok: false, error: '欄位不正確' };
  var value = clip_(body.value, MAX_OPTION_LEN);
  if (!value) return { ok: false, error: '項目不可空白' };
  var opts = getOptions_();
  var list = Array.isArray(opts[field]) ? cleanList_(opts[field]) : cleanList_(body.seed);
  if (body.op === 'add') {
    if (list.indexOf(value) === -1) {
      if (list.length >= MAX_OPTIONS) return { ok: false, error: '項目已達上限(' + MAX_OPTIONS + ')' };
      list.push(value);
    }
  } else if (body.op === 'remove') {
    list = list.filter(function (x) { return x !== value; });
  } else {
    return { ok: false, error: '不支援的動作' };
  }
  opts[field] = list;
  var raw = JSON.stringify(opts);
  if (raw.length > 8000) return { ok: false, error: '選單內容過長,請先刪除不用的項目' };
  props_().setProperty(OPTIONS_KEY, raw);
  return { ok: true, options: opts };
}


// ---------- 物流事項(存雲端硬碟 JSON;結案只改狀態,紀錄永遠保留供查詢) ----------

var LOGI_FILE = '物流紀錄.json';
var LOGI_FILE_KEY = 'LOGI_FILE_ID';
var LOGI_MAX = 20000;   // 筆數上限,保護單一 JSON 檔不要無限長大

function logiFile_() {
  var id = props_().getProperty(LOGI_FILE_KEY);
  if (id) { try { return DriveApp.getFileById(id); } catch (e) { /* 檔案被刪了就重建 */ } }
  var f = DriveApp.getRootFolder().createFile(LOGI_FILE, '[]', 'application/json');   // 不可放進「ATK」資料夾(那是別的用途、有共用)
  props_().setProperty(LOGI_FILE_KEY, f.getId());
  return f;
}
function logiRead_() { return JSON.parse(logiFile_().getBlob().getDataAsString('UTF-8') || '[]'); }
function logiWrite_(list) { logiFile_().setContent(JSON.stringify(list)); }

function logiList_() {
  var list = logiRead_();
  list.forEach(function (r) { r.byName = displayName_(r.by); if (r.closedBy) r.closedByName = displayName_(r.closedBy); });
  list.sort(function (a, b) { return b.ts - a.ts; });
  return { ok: true, list: list };
}

function logiAdd_(body, me) {
  var date = clip_(body.date, 10), proj = clip_(body.proj, 40), carrier = clip_(body.carrier, 40), no = clip_(body.trackNo, 60), to = clip_(body.recipient, 40);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: '請選擇日期' };
  if (!carrier) return { ok: false, error: '請填物流公司' };
  var items = (Array.isArray(body.items) ? body.items : []).slice(0, 100).map(function (it) {
    return { name: clip_(it && it.name, 80), code: clip_(it && it.code, 40), qty: clip_(it && it.qty, 12) };
  }).filter(function (it) { return it.name || it.code || it.qty; });
  if (!items.length) return { ok: false, error: '請至少填一項運送物品' };
  var list = logiRead_();
  if (list.length >= LOGI_MAX) return { ok: false, error: '物流紀錄已達上限(' + LOGI_MAX + ' 筆),請洽管理者' };
  var rec = { id: newId_(), ts: Date.now(), date: date, proj: proj, carrier: carrier, trackNo: no, recipient: to, items: items, status: '運送中', by: me.email };
  list.push(rec);
  logiWrite_(list);
  return { ok: true, id: rec.id };
}

// 編輯:只能改運送中的項目,欄位規則同新增;記錄最後修改人與時間
function logiEdit_(body, me) {
  var date = clip_(body.date, 10), proj = clip_(body.proj, 40), carrier = clip_(body.carrier, 40), no = clip_(body.trackNo, 60), to = clip_(body.recipient, 40);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: '請選擇日期' };
  if (!carrier) return { ok: false, error: '請填物流公司' };
  var items = (Array.isArray(body.items) ? body.items : []).slice(0, 100).map(function (it) {
    return { name: clip_(it && it.name, 80), code: clip_(it && it.code, 40), qty: clip_(it && it.qty, 12) };
  }).filter(function (it) { return it.name || it.code || it.qty; });
  if (!items.length) return { ok: false, error: '請至少填一項運送物品' };
  var list = logiRead_(), id = String(body.id || ''), found = null;
  list.forEach(function (r) { if (r.id === id) found = r; });
  if (!found) return { ok: false, error: '找不到這筆物流事項' };
  if (found.status !== '運送中') return { ok: false, error: '只能編輯運送中的項目' };
  found.date = date; found.proj = proj; found.carrier = carrier; found.trackNo = no; found.recipient = to; found.items = items;
  found.editedTs = Date.now(); found.editedBy = me.email;
  logiWrite_(list);
  return { ok: true };
}

// 刪除 = 軟刪除:狀態改「已刪除」,從追蹤一覽表消失但紀錄保留,查詢仍找得到(需權限 logi_del)
function logiDelete_(body, me) {
  if (!me.perms.logi_del) return { ok: false, error: '您沒有「物流:刪除項目」的權限' };
  var list = logiRead_(), id = String(body.id || ''), found = null;
  list.forEach(function (r) { if (r.id === id) found = r; });
  if (!found) return { ok: false, error: '找不到這筆物流事項' };
  if (found.status !== '運送中') return { ok: false, error: '只能刪除運送中的項目' };
  found.status = '已刪除'; found.closedTs = Date.now(); found.closedBy = me.email;
  logiWrite_(list);
  return { ok: true };
}

function logiClose_(body, me) {
  var list = logiRead_(), id = String(body.id || ''), found = null;
  list.forEach(function (r) { if (r.id === id) found = r; });
  if (!found) return { ok: false, error: '找不到這筆物流事項' };
  if (found.status !== '已送達') { found.status = '已送達'; found.closedTs = Date.now(); found.closedBy = me.email; logiWrite_(list); }
  return { ok: true };
}

// ---------- 庫存盤點:每月 1 日 EL- 月盤、每年 1/1 與 7/1 ML- 季盤(分兩季) ----------
// 一個盤點項目一個 JSON 檔(雲端根目錄「庫存盤點」資料夾);索引放指令碼屬性 STK_INDEX。
// 清單由電腦端(apply_edits → stocktake_jobs.py,讀 WMS.xlsx「庫存物料」)產生;完成的項目只標記,永不刪除。
var STK_INDEX_KEY = 'STK_INDEX';   // { id: {due, n, counted, doneAt, doneBy, mailed, file} }
var STK_START = '2027-01';
var STK_MAIL_URL = 'https://0966723050-angus.github.io/WMS/#/stk';

function stkToday_() { return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd'); }
function stkIndex_() { return readJson_(STK_INDEX_KEY) || {}; }
function stkSaveIndex_(x) { props_().setProperty(STK_INDEX_KEY, JSON.stringify(x)); }
function stkTitle_(id) {
  var m = id.split('-');
  return m[0] === 'M' ? m[1] + '/' + m[2] + ' 月度盤點' : m[1] + ' Q' + m[2] + ' 季度盤點';
}
function stkDueDate_(id) {
  var m = id.split('-'), y = Number(m[1]), month = m[0] === 'M' ? Number(m[2]) : Number(m[2]) * 3;
  return Utilities.formatDate(new Date(Date.UTC(y, month, 0)), 'UTC', 'yyyy-MM-dd');   // 該月最後一天
}
// 今天應該存在、但還沒產生的項目
function stkNeed_(today, index) {
  var ym = today.slice(0, 7), y = ym.slice(0, 4);
  if (ym < STK_START) return [];
  var ids = ['M-' + ym].concat(Number(ym.slice(5)) <= 6 ? ['Q-' + y + '-1', 'Q-' + y + '-2'] : ['Q-' + y + '-3', 'Q-' + y + '-4']);
  return ids.filter(function (id) { return !index[id] || index[id].preview; });   // 預覽清單到期時照常重產覆蓋
}
function stkFolder_() {
  var it = DriveApp.getRootFolder().getFoldersByName('庫存盤點');
  return it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder('庫存盤點');   // 不可放進「ATK」資料夾
}
function stkRead_(meta) { return JSON.parse(DriveApp.getFileById(meta.file).getBlob().getDataAsString('UTF-8')); }

// 電腦端送上清單(sync key);已存在的正式項目不覆蓋。body.preview:提前產生預覽清單,正式產生時整份覆蓋
function stkGen_(body) {
  var id = String(body.id || ''), index = stkIndex_();
  var old = index[id];
  if (body.preview) {
    if (!/^(M-\d{4}-(0[1-9]|1[0-2])|Q-\d{4}-[1-4])$/.test(id) || (old && !old.preview)) return { ok: true, skipped: true };
  } else if (stkNeed_(stkToday_(), index).indexOf(id) < 0) return { ok: true, skipped: true };
  var items = (Array.isArray(body.items) ? body.items : []).map(function (r) {
    return { c: clip_(r[0], 40), n: clip_(r[1], 80), s: clip_(r[2], 120), q: Number(r[3]) || 0, cnt: null, note: '' };
  });
  if (!items.length) return { ok: false, error: '清單是空的' };
  var f = old ? DriveApp.getFileById(old.file) : null;
  if (f) f.setContent(JSON.stringify(items));
  else f = stkFolder_().createFile('盤點-' + id + '.json', JSON.stringify(items), 'application/json');
  index[id] = { due: stkDueDate_(id), n: items.length, counted: 0, doneAt: 0, doneBy: '', mailed: 0, file: f.getId() };
  if (body.preview) index[id].preview = 1;
  stkSaveIndex_(index);
  return { ok: true };
}

function stkView_(id, meta) {
  return { id: id, title: stkTitle_(id) + (meta.preview ? '(預覽,正式產生時覆蓋)' : ''), due: meta.due, n: meta.n, counted: meta.counted,
           doneAt: meta.doneAt, doneByName: meta.doneBy ? displayName_(meta.doneBy) : '' };
}
function stkCanEdit_(me) { return !!(me.perms.stk_lead || me.perms.stk_owner); }

function stkList_() {
  var index = stkIndex_();
  return { ok: true, tasks: Object.keys(index).sort().map(function (id) { return stkView_(id, index[id]); }) };
}
function stkGet_(body) {
  var id = String(body.id || ''), meta = stkIndex_()[id];
  if (!meta) return { ok: false, error: '找不到這個盤點項目' };
  return { ok: true, task: stkView_(id, meta), items: stkRead_(meta) };
}
// rows: [{c, cnt(null=清空), note, q(填寫當下的庫存數量)}],只改有送來的料號
function stkSave_(body, me) {
  if (!stkCanEdit_(me)) return { ok: false, error: '您沒有「盤點」的編輯權限' };
  var id = String(body.id || ''), index = stkIndex_(), meta = index[id];
  if (!meta) return { ok: false, error: '找不到這個盤點項目' };
  if (meta.doneAt) return { ok: false, error: '這個盤點已確認完成,不可修改' };
  var items = stkRead_(meta), by = {};
  items.forEach(function (it) { by[it.c] = it; });
  (Array.isArray(body.rows) ? body.rows : []).forEach(function (r) {
    var it = by[String(r && r.c)];
    if (!it) return;
    var cnt = (r.cnt === null || r.cnt === '') ? null : Number(r.cnt);
    if (cnt !== null && !(cnt >= 0 && cnt < 1e9)) return;
    var q = Number(r.q);
    if (cnt !== it.cnt && isFinite(q)) it.q = q;   // 改盤點數量時記下當下庫存;只改備註不動
    it.cnt = cnt;
    it.note = clip_(r.note, 200);
    it.by = me.email;
    it.at = Date.now();
  });
  DriveApp.getFileById(meta.file).setContent(JSON.stringify(items));
  meta.counted = items.filter(function (it) { return it.cnt !== null; }).length;
  stkSaveIndex_(index);
  return { ok: true, counted: meta.counted };
}
function stkConfirm_(body, me) {
  if (!stkCanEdit_(me)) return { ok: false, error: '您沒有「盤點」的編輯權限' };
  var id = String(body.id || ''), index = stkIndex_(), meta = index[id];
  if (!meta) return { ok: false, error: '找不到這個盤點項目' };
  if (meta.doneAt) return { ok: true };
  var left = stkRead_(meta).filter(function (it) { return it.cnt === null; }).length;
  if (left) return { ok: false, error: '還有 ' + left + ' 項沒填盤點數量,不能確認' };
  meta.doneAt = Date.now();
  meta.doneBy = me.email;
  stkSaveIndex_(index);
  return { ok: true };
}

// 逾期通知:期限隔天起,每個項目寄一次給盤點負責人,副本 WMS 主管
function stkMail_() {
  var index = stkIndex_(), today = stkToday_();
  var late = Object.keys(index).filter(function (id) { var m = index[id]; return !m.doneAt && !m.mailed && today > m.due; });
  if (!late.length) return;
  var users = listUsers_().filter(function (u) { return u.enabled; });
  var pick = function (k) { return users.filter(function (u) { return u.perms[k]; }).map(function (u) { return u.email; }); };
  var to = pick('stk_owner'), cc = pick('stk_lead');
  if (!to.length) { to = cc; cc = []; }
  if (!to.length) return;   // 還沒指定任何人:先不標記,指定後就會寄
  late.forEach(function (id) {
    var m = id.split('-');
    var name = m[0] === 'M' ? m[1] + '-' + m[2] + ' 月度盤點' : m[1] + ' Q' + m[2] + ' 季度盤點';
    var subject = name.replace('月度盤點', '月度盤點逾時通知').replace('季度盤點', '季度盤點逾時通知');
    MailApp.sendEmail({ to: to.join(','), cc: cc.join(','), subject: subject,
      body: '系統檢知到' + name + '尚未完成,已逾時。\n系統已同步抄送主管,請盡速完成盤點。\n\n' + STK_MAIL_URL });
    index[id].mailed = Date.now();
    stkSaveIndex_(index);
  });
}
// 在 Apps Script 編輯器手動執行一次,授權寄信權限
function authorizeMail() { return MailApp.getRemainingDailyQuota(); }

// ---------- 進入點 ----------

// ---- 裝置構成表:雲端硬碟「裝置構成表」資料夾(與 ATK 專案履歷網站共用),一個專案一個 xlsx ----
var DEV_FOLDER = '裝置構成表';
var DEV_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function devFolder_() {
  var it = DriveApp.getRootFolder().getFoldersByName(DEV_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder(DEV_FOLDER);   // 不可放進「ATK」資料夾
}

// 只能存取這個資料夾裡的檔案
function devFile_(id) {
  var it = devFolder_().getFiles();
  while (it.hasNext()) { var f = it.next(); if (f.getId() === String(id)) return f; }
  return null;
}

function devList_() {
  var it = devFolder_().getFiles(), files = [];
  while (it.hasNext()) {
    var f = it.next();
    if (/\.xlsx$/i.test(f.getName())) files.push({ id: f.getId(), name: f.getName(), updated: f.getLastUpdated().getTime() });
  }
  files.sort(function (a, b) { return b.updated - a.updated; });
  return { ok: true, files: files };
}

function devGet_(body) {
  var f = devFile_(body.id);
  if (!f) return { ok: false, error: '找不到檔案,請重新整理清單' };
  return { ok: true, name: f.getName(), updated: f.getLastUpdated().getTime(), data: Utilities.base64Encode(f.getBlob().getBytes()) };
}

// 有 id:原檔更新內容(保留檔案 ID 與版本紀錄);沒有 id:新增。base = 讀取時的修改時間,不同代表別人先存過
function devPut_(body) {
  var name = String(body.name || '');
  if (name && !/^[A-Z]{2}-\d{7}[^\\\/]{0,120}\.xlsx$/.test(name)) return { ok: false, error: '檔名格式不對' };
  var data = String(body.data || '');
  if (data.length > 7000000 || data.indexOf('UEsDB') !== 0) return { ok: false, error: '檔案不是 xlsx 或超過 5 MB' };
  var bytes = Utilities.base64Decode(data);
  if (!body.id) {
    if (!name) return { ok: false, error: '缺少檔名' };
    devFolder_().createFile(Utilities.newBlob(bytes, DEV_MIME, name));
    return { ok: true };
  }
  var f = devFile_(body.id);
  if (!f) return { ok: false, error: '找不到檔案,請重新整理清單' };
  if (f.getLastUpdated().getTime() !== Number(body.base)) return { ok: false, error: '這個檔案剛被別人修改過,請重新整理後再改' };
  var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files/' + f.getId() + '?uploadType=media', {
    method: 'patch', contentType: DEV_MIME, payload: bytes,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) return { ok: false, error: '儲存失敗(' + res.getResponseCode() + ')' };
  if (name && name !== f.getName()) f.setName(name);
  return { ok: true };
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var action = body.action;

    if (action === 'auth') {
      var info = verifyIdToken_(body.idToken);
      if (!info) return json_({ ok: false, error: '登入驗證失敗,請重新登入' });
      var user = userFor_(info.email);
      if (!user) return json_({ ok: false, error: '此帳號(' + info.email + ')不在授權名單內,請聯絡管理者' });
      var key = props_().getProperty('DATA_KEY');
      if (!key) return json_({ ok: false, error: '系統尚未完成設定(缺少資料金鑰),請聯絡管理者' });
      var s = makeSession_(user.email);
      return json_({ ok: true, email: user.email, name: user.name || info.name, isAdmin: user.isAdmin, perms: user.perms, key: key, keyPrev: props_().getProperty('DATA_KEY_PREV') || '', costKey: costKeyFor_(user.perms), costKeyPrev: costKeyPrevFor_(user.perms), session: s.token, exp: s.exp });
    }

    // 電腦端回報「收料」工作表內容(用同步金鑰,不是登入工作階段)
    // 電腦端截圖辨識程式送上待簽核表單(用同步金鑰)
    if (action === 'erpq_result') {   // 電腦端回報 ERP 查詢結果(同步金鑰;結果可能較大所以用 POST)
      var kerr3 = checkSyncKey_(body.key);
      if (kerr3) return json_({ ok: false, error: kerr3 });
      return json_(erpqResult_(body));
    }
    if (action === 'signforms_push') {
      var kerr2 = checkSyncKey_(body.key);
      if (kerr2) return json_({ ok: false, error: kerr2 });
      return json_(pushSignForms_(body, body.by || body.source || '辨識程式'));
    }
    if (action === 'receipts_snapshot' || action === 'returns_snapshot') {
      var kerr = checkSyncKey_(body.key);
      if (kerr) return json_({ ok: false, error: kerr });
      return json_(saveSnapshot_(body, action === 'returns_snapshot' ? 'ret' : 'receipt'));
    }

    if (action === 'stk_gen') {   // 電腦端產生盤點清單
      var kerr4 = checkSyncKey_(body.key);
      if (kerr4) return json_({ ok: false, error: kerr4 });
      return json_(stkGen_(body));
    }

    var me = checkSession_(body.session);
    if (!me) return json_({ ok: false, needLogin: true, error: '登入已失效,請重新登入' });

    // 目前的權限(管理者可能在登入後才調整,前端開啟時會用這個更新)
    if (action === 'me') {
      var ns = makeSession_(me.email);   // 每次開啟網頁順延有效期,沒登出就不必重新登入
      return json_({ ok: true, email: me.email, name: me.name, isAdmin: me.isAdmin, perms: me.perms, key: props_().getProperty('DATA_KEY') || '', keyPrev: props_().getProperty('DATA_KEY_PREV') || '', costKey: costKeyFor_(me.perms), costKeyPrev: costKeyPrevFor_(me.perms), session: ns.token, exp: ns.exp });
    }

    // 集貨明細的「已集貨量」:所有登入同仁共用同一份(doPost 已加鎖)
    if (action === 'pick_get') {
      var po = pickRead_()[clip_(body.orderNo, 40)];
      return json_({ ok: true, qty: po ? po.q : {}, notes: po && po.n || {} });
    }
    if (action === 'pick_set') return json_(pickSet_(body, me));
    // 集貨頁列表:一次取回全部製令的已集貨量 { 製令單號: { 項目: 數量 } }
    if (action === 'pick_all') {
      var all = pickRead_(), orders = {};
      for (var k in all) orders[k] = all[k].q;
      return json_({ ok: true, orders: orders });
    }

    // 標籤「自動選取」:哪些「料號|製令單號」已在自動選取頁下載過 Excel(全公司共用,保留 180 天)
    if ((action === 'label_dl_check' || action === 'label_dl_mark' || action === 'label_serial') && !me.perms.label) {
      return json_({ ok: false, error: '您沒有「標籤」的權限' });
    }
    if (action === 'label_dl_check') {
      var ks = (Array.isArray(body.keys) ? body.keys : []).slice(0, 5000), dm = labelDlRead_();
      return json_({ ok: true, done: ks.filter(function (k) { return dm[String(k)]; }) });
    }
    if (action === 'label_dl_mark') {
      var mk = (Array.isArray(body.keys) ? body.keys : []).slice(0, 5000);
      if (!mk.length) return json_({ ok: false, error: '沒有項目' });
      var dm2 = labelDlRead_(), dayDl = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd');
      mk.forEach(function (k) { k = clip_(k, 40); if (k) dm2[k] = dayDl; });
      labelDlWrite_(dm2);
      return json_({ ok: true, n: mk.length });
    }

    // 標籤流水號:全公司共用、每天從 1 重新起算。一次保留 count 個號碼,回傳第一個號碼(doPost 已加鎖,不會重複)
    if (action === 'label_serial') {
      var cnt = Math.floor(Number(body.count) || 0);
      if (cnt < 1 || cnt > 5000) return json_({ ok: false, error: '數量不正確' });
      if (body.mode === 'md4') {   // 8 碼數字 = 月日 4 碼 + 當天流水號 4 碼(例 11190001),全公司共用、每天從 0001 起算
        var dayMd = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd');
        var spm = props_(), curm = null;
        try { curm = JSON.parse(spm.getProperty('LABEL_SERIAL_MD') || 'null'); } catch (err) { curm = null; }
        var lastm = curm && curm.d === dayMd ? Number(curm.n) || 0 : 0;
        if (lastm + cnt > 9999) return json_({ ok: false, error: '今天的流水號已超過 9999 號' });
        spm.setProperty('LABEL_SERIAL_MD', JSON.stringify({ d: dayMd, n: lastm + cnt }));
        return json_({ ok: true, md: dayMd.slice(4), start: lastm + 1, end: lastm + cnt });
      }
      if (body.mode === 'n8') {   // 8 碼數字流水號(00000001 起),全公司共用、不分日期連續往下編
        var sp8 = props_(), last8 = Number(sp8.getProperty('LABEL_SERIAL8') || 0) || 0;
        if (last8 + cnt > 99999999) return json_({ ok: false, error: '流水號已超過 99999999 號' });
        sp8.setProperty('LABEL_SERIAL8', String(last8 + cnt));
        return json_({ ok: true, start: last8 + 1, end: last8 + cnt });
      }
      var day = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd');
      var sp = props_(), cur = null;
      try { cur = JSON.parse(sp.getProperty('LABEL_SERIAL') || 'null'); } catch (err) { cur = null; }
      var last = cur && cur.d === day ? Number(cur.n) || 0 : 0;
      if (last + cnt > 99999) return json_({ ok: false, error: '今天的流水號已超過 99999 號' });
      sp.setProperty('LABEL_SERIAL', JSON.stringify({ d: day, n: last + cnt }));
      return json_({ ok: true, date: day, start: last + 1, end: last + cnt });
    }

    if (action === 'pending') return json_({ ok: true, pending: listPending_() });
    if (action === 'save') {
      if (!me.perms.edit) return denied_('儲位編輯');
      return json_(saveEdit_(body, me));
    }
    if (action === 'receive') {
      if (!me.perms.receive) return denied_('收料');
      return json_(saveReceipt_(body, me, 'receipt'));
    }
    if (action === 'return') {
      if (!me.perms.ret) return denied_('退料');
      return json_(saveReceipt_(body, me, 'ret'));
    }
    if (action === 'wms_status' || action === 'wms_update') {
      if (!me.perms.erp_wms) return denied_('WMS更新');
      return json_(action === 'wms_update' ? requestWmsUpdate_(me) : wmsView_());
    }
    if (action === 'receipt_pending') {   // 物料明細的收料鍵要不要變黃:哪些(採購單, 品號)已收料、還沒做進貨單簽核
      if (!me.perms.receive && !me.perms.erp_receipt) return denied_('收料');
      return json_(receiptPendingView_());
    }
    if (action === 'receipt_list') {
      if (!me.perms.erp_receipt) return denied_('進貨單簽核');
      return json_(receiptListView_('receipt'));
    }
    if (action === 'receipt_delete') {
      if (!me.perms.erp_receipt) return denied_('進貨單簽核');
      return json_(deleteReceiptRow_(body, me, 'receipt'));
    }
    if (action === 'puri09_status' || action === 'puri09_request') {
      if (!me.perms.erp_receipt) return denied_('進貨單簽核');
      return json_(action === 'puri09_request' ? requestPuri_(me, 'receipt', body.rows) : puriView_('receipt'));
    }
    if (action.indexOf('sign') === 0 && ['signprogs_get', 'signprogs_save', 'signprogs_reset', 'signforms_list', 'signforms_save', 'signforms_add', 'signforms_delete', 'signforms_done', 'sign_status', 'sign_request',
        'signimg_upload', 'signimg_list'].indexOf(action) !== -1) {
      // 待簽核表單頁面所有登入同仁都能用(看清單、上傳截圖、編輯、刪除);erp_sign 權限只管「簽核」鍵(sign_request)與「已完成」鍵(signforms_done)
      if ((action === 'sign_request' || action === 'signforms_done') && !me.perms.erp_sign) return denied_('待簽核表單簽核');
      if (action === 'signprogs_get') return json_({ ok: true, progs: getSignProgs_() });
      if (action === 'signprogs_save' || action === 'signprogs_reset') {
        if (!me.perms.sign_progs) return denied_('編輯表單清單');
        if (action === 'signprogs_reset') { props_().deleteProperty(SIGN_PROGS_KEY); return json_({ ok: true, progs: null }); }
        return json_(saveSignProgs_(body));
      }
      if (action === 'signforms_list') return json_({ ok: true, forms: listSignForms_().map(function (f) { f.byName = displayName_(f.by); f.canEdit = canEditSign_(f, me.email); return f; }), watch: watchLast_(), now: Date.now() });
      if (action === 'signforms_save') return json_(saveSignForm_(body, me));
      if (action === 'signforms_add') return json_(addSignForms_(body, me));
      if (action === 'signforms_delete') return json_(deleteSignForm_(body, me));
      if (action === 'signforms_done') return json_(signDone_(body, me));
      if (action === 'sign_status') return json_(puriView_('sign'));
      if (action === 'sign_request') return json_(requestSign_(body, me));
      if (action === 'signimg_upload') return json_(uploadSignImage_(body, me));
      return json_({ ok: true, images: listSignImages_().slice(0, 12).map(function (r) {
        return { id: r.id, ts: r.ts, by: r.by, byName: displayName_(r.by), name: r.name, state: r.state, msg: r.msg, n: r.n };
      }) });
    }
    if (action === 'dev_list') return json_(devList_());   // 裝置構成表:看清單與匯出所有登入同仁都能用
    if (action === 'dev_get') return json_(devGet_(body));
    if (action === 'dev_put') {   // 匯入、修改才需要權限
      if (!me.perms.dev_edit) return denied_('裝置構成表:匯入/修改');
      return json_(devPut_(body));
    }
    if (action === 'stk_list') return json_(stkList_());   // 盤點:所有登入同仁可檢視
    if (action === 'stk_get') return json_(stkGet_(body));
    if (action === 'stk_save') return json_(stkSave_(body, me));
    if (action === 'stk_confirm') return json_(stkConfirm_(body, me));
    if (action === 'logi_list') return json_(logiList_());   // 物流事項:所有登入同仁都能用
    if (action === 'logi_add') return json_(logiAdd_(body, me));
    if (action === 'logi_delete') return json_(logiDelete_(body, me));
    if (action === 'logi_close') return json_(logiClose_(body, me));
    if (action === 'logi_edit') return json_(logiEdit_(body, me));
    if (action === 'erpq_request') return json_(erpqRequest_(body, me));
    if (action === 'erpq_get') return json_(erpqGet_(body, me));
    if (action === 'return_list') {
      if (!me.perms.erp_return) return denied_('退貨單簽核');
      return json_(receiptListView_('ret'));
    }
    if (action === 'return_delete') {
      if (!me.perms.erp_return) return denied_('退貨單簽核');
      return json_(deleteReceiptRow_(body, me, 'ret'));
    }
    if (action === 'ret_status' || action === 'ret_request') {
      if (!me.perms.erp_return) return denied_('退貨單簽核');
      return json_(action === 'ret_request' ? requestPuri_(me, 'ret', body.rows) : puriView_('ret'));
    }
    if (action === 'sched_get' || action === 'sched_set' || action === 'sched_delete') {
      if (!me.isAdmin) return json_({ ok: false, error: '只有管理者可以使用' });
      return json_(scheduleAction_(body, me));
    }
    if (action === 'notify_get' || action === 'notify_set') {
      if (!me.isAdmin) return json_({ ok: false, error: '只有管理者可以使用' });
      return json_(notifyAction_(body, me));
    }
    if (action === 'options_get') return json_({ ok: true, options: getOptions_() });
    if (action === 'options_change') {
      if (!me.perms.edit) return denied_('儲位編輯');
      return json_(changeOption_(body));
    }
    if (String(action).indexOf('admin_') === 0) {
      if (!me.isAdmin) return json_({ ok: false, error: '只有管理者可以使用' });
      return json_(adminAction_(body, me));
    }
    return json_({ ok: false, error: '不支援的動作' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (p.action === 'pull' || p.action === 'ack' || p.action === 'set_data_key' || p.action === 'set_cost_key' || p.action === 'get_keys' || p.action === 'rotate_keys' || p.action === 'wms_report' ||
        p.action === 'puri09_claim' || p.action === 'puri09_report' || p.action === 'ret_claim' || p.action === 'ret_report' ||
        p.action === 'sign_claim' || p.action === 'sign_report' || p.action === 'sign_ack' || p.action === 'sign_notify_ack' || p.action === 'sign_done_ack' || p.action === 'notify_report' || p.action === 'signimg_get' || p.action === 'signimg_report' || p.action === 'erpq_claim' || p.action === 'puri_allow') {
      var err = checkSyncKey_(p.key);
      if (err) return json_({ ok: false, error: err });

      if (p.action === 'puri09_claim') { watchBeat_(); return json_(puriClaim_('receipt')); }
      if (p.action === 'puri09_report') return json_(puriReport_(String(p.state || ''), p.msg, 'receipt'));
      if (p.action === 'ret_claim') return json_(puriClaim_('ret'));
      if (p.action === 'ret_report') return json_(puriReport_(String(p.state || ''), p.msg, 'ret'));
      if (p.action === 'sign_claim') return json_(puriClaim_('sign'));
      if (p.action === 'erpq_claim') return json_(erpqClaim_());
      if (p.action === 'puri_allow') return json_(puriAllow_(p.kind === 'ret' ? 'ret' : 'receipt'));
      if (p.action === 'sign_ack') return json_(signAck_(p.ts, p.msg));
      if (p.action === 'sign_notify_ack') return json_(signNotifyAck_(p.ids));
      if (p.action === 'sign_done_ack') return json_(signDoneAck_(p.ids));
      if (p.action === 'notify_report') return json_(notifyReport_(p));
      if (p.action === 'sign_report') {
        var sres = puriReport_(String(p.state || ''), p.msg, 'sign');
        if (sres.ok && (p.done || p.failed)) {   // 逐張結果(done=id 以逗號分隔;failed=id:原因;id:原因)
          var failedList = String(p.failed || '').split(';').filter(String).map(function (x) {
            var k = x.indexOf(':'); return { id: k < 0 ? x : x.slice(0, k), reason: k < 0 ? '' : x.slice(k + 1) };
          });
          signResult_({ done: String(p.done || '').split(',').filter(String), failed: failedList });
        }
        return json_(sres);
      }
      if (p.action === 'signimg_get') return json_(getSignImagePart_(p.id, p.n));
      if (p.action === 'signimg_report') return json_(reportSignImage_(p.id, String(p.state || ''), p.msg, p.n));

      if (p.action === 'pull') try { stkMail_(); } catch (e) { console.error('盤點逾期通知失敗: ' + e); }
      if (p.action === 'pull') return json_({
        ok: true, edits: listPending_(), receipts: listReceipts_('receipt'), deletes: listDeletes_('receipt'),
        returns: listReceipts_('ret'), returnDeletes: listDeletes_('ret'), signImages: claimSignImages_(), signFilesPurged: purgeSignFiles_(), signRequest: readJson_(KINDS.sign.reqKey),
        signProgs: getSignProgs_(), signNotify: readJson_(SIGN_NOTIFY_KEY) || [], signDone: readJson_(SIGN_DONE_KEY) || [], signTotal: listSignForms_().length,
        wms: readJson_(WMS_REQ_KEY), schedules: getSchedules_(), notify: notifyForPull_(), stkNeed: stkNeed_(stkToday_(), stkIndex_())
      });

      // 本機回報 WMS 更新狀態;回報 running 代表請求已被取走,一併清除排隊中的請求
      if (p.action === 'wms_report') {
        var st = String(p.state || '');
        if (['running', 'done', 'error'].indexOf(st) === -1) return json_({ ok: false, error: '狀態不正確' });
        props_().setProperty(WMS_STATUS_KEY, JSON.stringify({ state: st, msg: clip_(p.msg, 200), ts: Date.now() }));
        if (st === 'running') props_().deleteProperty(WMS_REQ_KEY);
        return json_({ ok: true });
      }

      if (p.action === 'get_keys') return json_(keysView_());
      if (p.action === 'rotate_keys') { rotateKeys_(true, true); return json_(keysView_()); }

      if (p.action === 'set_data_key') {
        if (!/^[A-Za-z0-9+\/]{43}=$/.test(String(p.dataKey || ''))) return json_({ ok: false, error: '金鑰格式不正確' });
        props_().setProperty('DATA_KEY', p.dataKey);
        return json_({ ok: true });
      }
      if (p.action === 'set_cost_key') {
        if (!/^[A-Za-z0-9+\/]{43}=$/.test(String(p.costKey || ''))) return json_({ ok: false, error: '金鑰格式不正確' });
        props_().setProperty('COST_KEY', p.costKey);
        return json_({ ok: true });
      }

      var removed = 0;
      String(p.ids || '').split(',').forEach(function (id) {
        id = id.trim();
        if (!id) return;
        [PREFIX, KINDS.receipt.prefix, KINDS.receipt.delPrefix, KINDS.ret.prefix, KINDS.ret.delPrefix].forEach(function (pre) {
          if (props_().getProperty(pre + id) !== null) {
            props_().deleteProperty(pre + id);
            removed++;
          }
        });
      });
      return json_({ ok: true, removed: removed });
    }
    return json_({ ok: true, service: 'wms-edit' });
  } catch (err2) {
    return json_({ ok: false, error: String(err2) });
  } finally {
    lock.releaseLock();
  }
}
