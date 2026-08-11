/**
 * 寶嚴會計系統後端（Google Apps Script Web App）
 * 資料存 Google 試算表「寶嚴會計系統資料庫」：帳目＋設定 兩張工作表
 * 部署：Web App、以我的身分執行、任何人皆可存取
 *
 * 三級權限（密碼都在「設定」表，可直接改）：
 *   password        管理密碼（全部功能：含分院管理、匯入、清空）預設 baoyan2026
 *   password_staff  記帳密碼（記帳、改帳、刪帳、登錄財產）預設 jizhang2026
 *   password_viewer 查帳密碼（只能檢視明細與統計）預設 chazhang2026
 *
 * 其他設定：
 *   branches        分院清單（逗號分隔），預設 總院
 *   asset_url       寶嚴財產管理系統後端 exec 網址（登入時發給前端，前端直接寫入）
 *   asset_password  財產系統「登錄密碼」（只能新增財產、不能改刪），僅發給管理／記帳角色
 *
 * 帳目每筆：id｜日期｜分院｜類型(income/expense)｜大類｜子項｜金額｜摘要｜經手人｜建立時間｜最後修改時間
 * （建立時間只在新增時寫入、修改時保留原值；最後修改時間每次新增/修改都會更新）
 */

var DEFAULT_PASSWORD = 'baoyan2026';
var DEFAULT_STAFF_PW = 'jizhang2026';
var DEFAULT_VIEWER_PW = 'chazhang2026';
var DEFAULT_ASSET_PW = 'denglu2026';
var DEFAULT_ASSET_URL = 'https://script.google.com/macros/s/AKfycbzbwFPLew8gGclQyD0yxALcVXsJ3AQGpEh6ZakTBT6Ciic7dM8_QGl0qxa-7qdlABO4/exec';
var DEFAULT_BRANCHES = '台東・樂山 ESG 創生園區,高雄・圓道禪院,台北・寶嚴善首講堂,新北・寶嚴善覺講堂,台中・寶嚴善學講堂／EPIC 禪藝實相人文空間,其他';
var TZ = 'Asia/Taipei';

var LEDGER_HEADERS = ['id','日期','分院','類型','大類','子項','金額','摘要','經手人','建立時間','最後修改時間'];

function getSS_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('ssid');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) {}
  }
  var ss = SpreadsheetApp.create('寶嚴會計系統資料庫');
  var s1 = ss.getActiveSheet();
  s1.setName('帳目');
  s1.appendRow(LEDGER_HEADERS);
  s1.setFrozenRows(1);
  var s3 = ss.insertSheet('設定');
  s3.appendRow(['password', DEFAULT_PASSWORD]);
  props.setProperty('ssid', ss.getId());
  return ss;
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
  var defaults = {
    password: DEFAULT_PASSWORD,
    password_staff: DEFAULT_STAFF_PW,
    password_viewer: DEFAULT_VIEWER_PW,
    branches: DEFAULT_BRANCHES,
    asset_url: DEFAULT_ASSET_URL,
    asset_password: DEFAULT_ASSET_PW
  };
  for (var k in defaults) {
    if (!(k in s)) { sheet.appendRow([k, defaults[k]]); s[k] = defaults[k]; }
  }
  // 遷移：舊版 asset_password 若＝財產管理密碼會洩漏權限，改為財產登錄密碼
  if (s.asset_password === s.password) {
    setSetting_(ss, 'asset_password', DEFAULT_ASSET_PW);
    s.asset_password = DEFAULT_ASSET_PW;
  }
  return s;
}

function setSetting_(ss, key, val) {
  var sheet = ss.getSheetByName('設定');
  var rows = sheet.getDataRange().getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === key) { sheet.getRange(i + 1, 2).setValue(val); return; }
  }
  sheet.appendRow([key, val]);
}

function branchList_(s) {
  return String(s.branches || DEFAULT_BRANCHES).split(',').map(function(x){ return x.trim(); }).filter(Boolean);
}

function roleOf_(req, s) {
  var pw = String(req.password || '');
  if (!pw) return null;
  if (pw === s.password) return 'admin';
  if (pw === s.password_staff) return 'staff';
  if (pw === s.password_viewer) return 'viewer';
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
          created, now];
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, service: 'baoyan-erp', time: new Date().toISOString() });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var req = JSON.parse(e.postData.contents);
    var ss = getSS_();
    var settings = getSettings_(ss);
    var role = roleOf_(req, settings);
    if (!role) return json_({ ok: false, error: 'bad_password' });
    var canWrite = (role === 'admin' || role === 'staff');
    var sheet, rows, i;
    switch (req.action) {

      case 'load':
        return json_({ ok: true, role: role,
          branches: branchList_(settings),
          assetUrl: settings.asset_url,
          assetPw: canWrite ? settings.asset_password : '',
          entries: readEntries_(ss) });

      case 'addEntry':
        if (!canWrite) return json_({ ok: false, error: 'no_permission' });
        ledgerSheet_(ss).appendRow(entryRow_(req.entry));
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
