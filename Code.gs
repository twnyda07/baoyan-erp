/**
 * 【12-30 搬家到 kinds】擁有者第一次部署前，在編輯器選這個函式按「執行」，跳出授權就按允許。
 * 只讀取（試算表能不能開、指令碼屬性有幾個），不改任何資料。
 */
function 授權一次_請按執行() {
  var p = PropertiesService.getScriptProperties();
  var n = p.getKeys().length;
  var id = p.getProperty('ssid');
  var ok = false;
  if (id) { try { ok = !!SpreadsheetApp.openById(id).getId(); } catch (e) { ok = false; } }
  console.log('授權完成。指令碼屬性 ' + n + ' 個；資料庫' + (id ? (ok ? '可開啟' : '打不開') : '尚未設定'));
  return { props: n, db: ok };
}

/**
 * 寶嚴會計系統後端（Google Apps Script Web App）
 * 資料存 Google 試算表「寶嚴會計系統資料庫」：帳目＋設定 兩張工作表
 * 部署：Web App、以我的身分執行、任何人皆可存取
 *
 * 三級權限（12-30 起只存在「指令碼屬性」，值是 sha256:鹽:雜湊，不存原碼；沒設定就不放行）：
 *   PW_ADMIN   管理密碼（全部功能：含分院管理、匯入、清空）
 *   PW_STAFF   記帳密碼（記帳、改帳、刪帳、登錄財產）
 *   PW_VIEWER  查帳密碼（只能檢視明細與統計）
 *   「設定」表裡舊的 password* 列不再讀取。
 *
 * 其他設定：
 *   branches        分院清單（逗號分隔），預設 總院
 *   asset_url       寶嚴財產管理系統後端 exec 網址（登入時發給前端，前端直接寫入）
 *   ASSET_REGISTER_PLAIN（指令碼屬性）財產系統「登錄密碼」原碼（只能新增財產、不能改刪），僅發給管理／記帳角色
 *
 * 帳目每筆：id｜日期｜分院｜類型(income/expense)｜大類｜子項｜金額｜摘要｜經手人｜建立時間｜最後修改時間
 * （建立時間只在新增時寫入、修改時保留原值；最後修改時間每次新增/修改都會更新）
 */

var DEFAULT_ASSET_URL = 'https://script.google.com/macros/s/AKfycbzbwFPLew8gGclQyD0yxALcVXsJ3AQGpEh6ZakTBT6Ciic7dM8_QGl0qxa-7qdlABO4/exec';
var DEFAULT_BRANCHES = '台東・樂山 ESG 創生園區,高雄・圓道禪院,台北・寶嚴善首講堂,新北・寶嚴善覺講堂,台中・寶嚴善學講堂／EPIC 禪藝實相人文空間,其他';
var TZ = 'Asia/Taipei';

var LEDGER_HEADERS = ['id','日期','分院','類型','大類','子項','金額','摘要','經手人','建立時間','最後修改時間'];

/** ===== 12-30 資安＋搬家 =====
 * 密碼只認指令碼屬性裡的「sha256:鹽:雜湊」：比對 sha256(鹽 + ':' + 去頭尾空白的碼)。
 * 屬性沒設、空白、不是雜湊格式 → 一律不放行（fail closed），程式裡沒有任何預設碼。 */
var MIG_HASH = ''; // 一次性搬家入口的 token 雜湊；空字串＝入口關閉（關門版）
var PW_PROPS = { admin: 'PW_ADMIN', staff: 'PW_STAFF', viewer: 'PW_VIEWER' };
var HASH_RE = /^sha256:[0-9a-f]+:[0-9a-f]{64}$/;
function norm_(s) { return String(s == null ? '' : s).trim(); }
function sha256hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function hashPw_(pw) {
  var salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  return 'sha256:' + salt + ':' + sha256hex_(salt + ':' + norm_(pw));
}
function pwMatch_(pw, stored) {
  pw = norm_(pw); stored = norm_(stored);
  if (!pw || !stored) return false;
  var m = stored.match(/^sha256:([0-9a-f]+):([0-9a-f]{64})$/);
  if (!m) return false;
  return sha256hex_(m[1] + ':' + pw) === m[2];
}
// 寫進試算表的字串開頭是 = + - @（或 Tab、換行）就前面加 '，避免被當成公式
function safeCell_(v) { return (typeof v === 'string' && /^[=+\-@\t\r]/.test(v)) ? "'" + v : v; }
function pwStatus_() {
  var p = PropertiesService.getScriptProperties(), roles = {};
  Object.keys(PW_PROPS).forEach(function (r) { roles[r] = HASH_RE.test(norm_(p.getProperty(PW_PROPS[r]))); });
  return { ok: true, service: 'baoyan-erp', roles: roles, db: !!getSS_(), migOpen: !!MIG_HASH };
}
// 一次性搬家入口（doPost action:'__mig'）。MIG_HASH 空字串時回 null，走一般流程（等於沒有這個入口）
var MIG_KEYS = ['ssid', 'PW_ADMIN', 'PW_STAFF', 'PW_VIEWER', 'ASSET_REGISTER_PLAIN'];
var LEGACY_PW_KEYS = /^(password.*|asset_password)$/;
function mig_(req) {
  if (!MIG_HASH || !req || req.action !== '__mig') return null;
  if (!pwMatch_(req.token, MIG_HASH)) return { ok: false, error: 'bad_token' };
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return { ok: false, error: 'busy' }; }
  try {
    var p = PropertiesService.getScriptProperties(), ss, sheet, rows, i;
    switch (req.op) {
      case 'set_props':
        var src = req.props || {}, out = {}, bad = [];
        Object.keys(src).forEach(function (k) {
          var v = String(src[k] == null ? '' : src[k]);
          if (MIG_KEYS.indexOf(k) < 0) bad.push(k);
          else if (/^PW_/.test(k) && !HASH_RE.test(v)) bad.push(k);
          else if (k === 'ASSET_REGISTER_PLAIN' && norm_(v).length < 12) bad.push(k);
          else out[k] = v;
        });
        if (bad.length) return { ok: false, error: 'bad_keys', keys: bad };
        p.setProperties(out);
        return { ok: true, set: Object.keys(out) };
      case 'get_counts':
        ss = getSS_();
        if (!ss) return { ok: false, error: 'db_unavailable' };
        rows = ss.getSheetByName('帳目').getDataRange().getValues();
        var ids = [];
        for (i = 1; i < rows.length; i++) if (rows[i][0]) ids.push(String(rows[i][0]));
        var legacy = 0;
        ss.getSheetByName('設定').getDataRange().getValues().forEach(function (r) {
          if (LEGACY_PW_KEYS.test(String(r[0])) && String(r[1]) !== '') legacy++;
        });
        return { ok: true, ledger: ids.length, ids: ids, legacyPwLeft: legacy, pw: pwStatus_().roles,
                 assetRegisterSet: norm_(p.getProperty('ASSET_REGISTER_PLAIN')).length >= 12 };
      case 'clear_legacy_pw':
        ss = getSS_();
        if (!ss) return { ok: false, error: 'db_unavailable' };
        sheet = ss.getSheetByName('設定');
        rows = sheet.getDataRange().getValues();
        var cleared = 0;
        for (i = 0; i < rows.length; i++) {
          if (LEGACY_PW_KEYS.test(String(rows[i][0])) && String(rows[i][1]) !== '') { sheet.getRange(i + 1, 2).setValue(''); cleared++; }
        }
        return { ok: true, cleared: cleared };
      case 'set_asset_url':
        ss = getSS_();
        if (!ss) return { ok: false, error: 'db_unavailable' };
        var u = String(req.url || '');
        if (!/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(u)) return { ok: false, error: 'bad_url' };
        setSetting_(ss, 'asset_url', u);
        return { ok: true };
      default:
        return { ok: false, error: 'unknown_op' };
    }
  } finally {
    lock.releaseLock();
  }
}

// 12-30：只用指令碼屬性 ssid 指到的資料庫；打不開回 null（呼叫端回 db_unavailable），絕不自己新建空庫
function getSS_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('ssid');
  if (!id) return null;
  try { return SpreadsheetApp.openById(id); } catch (e) { return null; }
}

// 取得帳目表，並確保表頭是新版（升級舊庫；帳目為空時安全）
function ledgerSheet_(ss) {
  var sh = ss.getSheetByName('帳目');
  var head = sh.getRange(1, 1, 1, LEDGER_HEADERS.length).getValues()[0];
  var ok = true;
  for (var i = 0; i < LEDGER_HEADERS.length; i++) { if (String(head[i]) !== LEDGER_HEADERS[i]) { ok = false; break; } }
  if (!ok) sh.getRange(1, 1, 1, LEDGER_HEADERS.length).setValues([LEDGER_HEADERS]);
  return sh;
}

function getSettings_(ss) {
  var sheet = ss.getSheetByName('設定');
  var rows = sheet.getDataRange().getValues();
  var s = {};
  rows.forEach(function(r){ if (r[0]) s[String(r[0])] = String(r[1]); });
  // 12-30：密碼不再放「設定」表（舊的 password* 列不讀、不補）
  var defaults = {
    branches: DEFAULT_BRANCHES,
    asset_url: DEFAULT_ASSET_URL
  };
  for (var k in defaults) {
    if (!(k in s)) { sheet.appendRow([k, defaults[k]]); s[k] = defaults[k]; }
  }
  return s;
}

function setSetting_(ss, key, val) {
  var sheet = ss.getSheetByName('設定');
  var rows = sheet.getDataRange().getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === key) { sheet.getRange(i + 1, 2).setValue(safeCell_(val)); return; }
  }
  sheet.appendRow([key, safeCell_(val)]);
}

function branchList_(s) {
  return String(s.branches || DEFAULT_BRANCHES).split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}

function roleOf_(req) {
  var pw = norm_(req.password);
  if (!pw) return null;
  var p = PropertiesService.getScriptProperties();
  if (pwMatch_(pw, p.getProperty('PW_ADMIN'))) return 'admin';
  if (pwMatch_(pw, p.getProperty('PW_STAFF'))) return 'staff';
  if (pwMatch_(pw, p.getProperty('PW_VIEWER'))) return 'viewer';
  return null;
}

function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v);
}

function readEntries_(ss) {
  var sheet = ledgerSheet_(ss);
  var rows = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    out.push({
      id: String(rows[i][0]),
      date: fmtDate_(rows[i][1]),
      branch: String(rows[i][2] || ''),
      type: String(rows[i][3]),
      catMain: String(rows[i][4] || ''),
      catSub: String(rows[i][5] || ''),
      amount: Number(rows[i][6]) || 0,
      memo: String(rows[i][7] || ''),
      who: String(rows[i][8] || ''),
      created: String(rows[i][9] || ''),
      modified: String(rows[i][10] || '')
    });
  }
  return out;
}

// created 若前端有帶回原值（編輯既有帳目）就保留，沒有（新增）才蓋成現在——
// 避免每次修改都把「建立時間」洗成編輯當下的時間。
function entryRow_(e) {
  var now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  var created = e.created ? String(e.created) : now;
  return ["'" + e.id, "'" + e.date, e.branch || '', e.type, e.catMain || '', e.catSub || '',
          Number(e.amount) || 0, e.memo || '', e.who || '',
          created, now].map(safeCell_);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'pwstatus') return json_(pwStatus_());
  return json_({ ok: true, service: 'baoyan-erp', time: new Date().toISOString() });
}

function doPost(e) {
  var migReq = null;
  try { migReq = JSON.parse(e.postData.contents); } catch (x) {}
  var migRes = mig_(migReq);
  if (migRes) return json_(migRes);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var req = JSON.parse(e.postData.contents);
    var role = roleOf_(req);
    if (!role) return json_({ ok: false, error: 'bad_password' });
    var ss = getSS_();
    if (!ss) return json_({ ok: false, error: 'db_unavailable', message: '資料庫暫時打不開，請稍後再試或通知管理人' });
    var settings = getSettings_(ss);
    var canWrite = (role === 'admin' || role === 'staff');
    var sheet, rows, i;
    switch (req.action) {

      case 'load':
        return json_({ ok: true, role: role,
          branches: branchList_(settings),
          assetUrl: settings.asset_url,
          assetPw: canWrite ? norm_(PropertiesService.getScriptProperties().getProperty('ASSET_REGISTER_PLAIN')) : '',
          entries: readEntries_(ss) });

      case 'addEntry':
        if (!canWrite) return json_({ ok: false, error: 'no_permission' });
        sheet = ledgerSheet_(ss);
        rows = sheet.getDataRange().getValues();
        for (i = 1; i < rows.length; i++) {
          if (String(rows[i][0]) === String(req.entry.id)) return json_({ ok: true, dup: true }); // 重送：同 id 已存在，不重寫
        }
        sheet.appendRow(entryRow_(req.entry));
        return json_({ ok: true });

      case 'updateEntry':
        if (!canWrite) return json_({ ok: false, error: 'no_permission' });
        sheet = ledgerSheet_(ss);
        rows = sheet.getDataRange().getValues();
        for (i = 1; i < rows.length; i++) {
          if (String(rows[i][0]) === String(req.entry.id)) {
            sheet.getRange(i + 1, 1, 1, LEDGER_HEADERS.length).setValues([entryRow_(req.entry)]);
            return json_({ ok: true });
          }
        }
        return json_({ ok: false, error: 'not_found' });

      case 'deleteEntry':
        if (!canWrite) return json_({ ok: false, error: 'no_permission' });
        sheet = ledgerSheet_(ss);
        rows = sheet.getDataRange().getValues();
        for (i = 1; i < rows.length; i++) {
          if (String(rows[i][0]) === String(req.id)) {
            sheet.deleteRow(i + 1);
            return json_({ ok: true });
          }
        }
        return json_({ ok: false, error: 'not_found' });

      case 'saveBranches':
        if (role !== 'admin') return json_({ ok: false, error: 'no_permission' });
        var bl = (req.branches || []).map(function(x){ return String(x).trim(); }).filter(Boolean);
        if (!bl.length) bl = [DEFAULT_BRANCHES];
        setSetting_(ss, 'branches', bl.join(','));
        return json_({ ok: true });

      case 'saveAll': // 匯入備份／清空：整本重寫（僅管理）
        if (role !== 'admin') return json_({ ok: false, error: 'no_permission' });
        if (req.branches && req.branches.length) {
          setSetting_(ss, 'branches', req.branches.map(function(x){ return String(x).trim(); }).filter(Boolean).join(','));
        }
        sheet = ledgerSheet_(ss);
        sheet.clearContents();
        sheet.appendRow(LEDGER_HEADERS);
        var data = (req.entries || []).map(function(en){ return entryRow_(en); });
        if (data.length) sheet.getRange(2, 1, data.length, LEDGER_HEADERS.length).setValues(data);
        return json_({ ok: true });

      default:
        return json_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
