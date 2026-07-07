/**
 * 寶嚴會計系統後端（Google Apps Script Web App）
 * 資料存 Google 試算表「寶嚴會計系統資料庫」：帳目＋科目＋設定 三張工作表
 * 部署：Web App、以我的身分執行、任何人皆可存取
 *
 * 三級權限（密碼都在「設定」表，可直接改）：
 *   password        管理密碼（全部功能：含科目管理、匯入、清空）預設 baoyan2026
 *   password_staff  記帳密碼（記帳、改帳、刪帳、登錄財產）預設 jizhang2026
 *   password_viewer 查帳密碼（只能檢視明細與統計）預設 chazhang2026
 *
 * 財產整合（設定表）：
 *   asset_url       寶嚴財產管理系統後端 exec 網址（登入時發給前端，前端直接寫入）
 *   asset_password  財產系統「登錄密碼」（只能新增財產、不能改刪），僅發給管理／記帳角色
 */

var DEFAULT_PASSWORD = 'baoyan2026';
var DEFAULT_STAFF_PW = 'jizhang2026';
var DEFAULT_VIEWER_PW = 'chazhang2026';
var DEFAULT_ASSET_PW = 'denglu2026';  // 財產系統的「登錄密碼」（add-only），非其管理密碼
var DEFAULT_ASSET_URL = 'https://script.google.com/macros/s/AKfycbzbwFPLew8gGclQyD0yxALcVXsJ3AQGpEh6ZakTBT6Ciic7dM8_QGl0qxa-7qdlABO4/exec';
var TZ = 'Asia/Taipei';

var DEFAULT_CATS = {
  income: [
    ['401','功德金・隨喜供養'],['402','法會收入'],['403','香油錢'],['404','課程研修收入'],
    ['405','義賣結緣'],['406','建寺捐款'],['407','利息收入'],['499','其他收入']
  ],
  expense: [
    ['501','人事費用'],['502','水電瓦斯'],['503','場地租金'],['504','工程營建'],
    ['505','物資採購'],['506','齋膳食材'],['507','印刷文宣'],['508','交通運輸'],
    ['509','法會支出'],['510','設備維護'],['511','郵電通訊'],['599','雜項支出']
  ]
};

function getSS_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('ssid');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* 被刪了就重建 */ }
  }
  var ss = SpreadsheetApp.create('寶嚴會計系統資料庫');
  var s1 = ss.getActiveSheet();
  s1.setName('帳目');
  s1.appendRow(['id','日期','類型','科目代號','科目名稱','金額','摘要','經手人','建立時間']);
  s1.setFrozenRows(1);
  var s2 = ss.insertSheet('科目');
  s2.appendRow(['類型','代號','名稱']);
  DEFAULT_CATS.income.forEach(function(c){ s2.appendRow(['income', c[0], c[1]]); });
  DEFAULT_CATS.expense.forEach(function(c){ s2.appendRow(['expense', c[0], c[1]]); });
  var s3 = ss.insertSheet('設定');
  s3.appendRow(['password', DEFAULT_PASSWORD]);
  props.setProperty('ssid', ss.getId());
  return ss;
}

function getSettings_(ss) {
  var sheet = ss.getSheetByName('設定');
  var rows = sheet.getDataRange().getValues();
  var s = {};
  rows.forEach(function(r){ if (r[0]) s[String(r[0])] = String(r[1]); });
  // 補上缺少的設定列（升級舊資料庫）
  var defaults = {
    password: DEFAULT_PASSWORD,
    password_staff: DEFAULT_STAFF_PW,
    password_viewer: DEFAULT_VIEWER_PW,
    asset_url: DEFAULT_ASSET_URL,
    asset_password: DEFAULT_ASSET_PW
  };
  for (var k in defaults) {
    if (!(k in s)) { sheet.appendRow([k, defaults[k]]); s[k] = defaults[k]; }
  }
  // 遷移：舊版把 asset_password 設成財產管理密碼＝會洩漏管理權限，
  // 若仍等於本系統管理密碼，改為財產系統的登錄密碼（add-only）。
  if (s.asset_password === s.password) {
    s.asset_password = DEFAULT_ASSET_PW;
    for (var r = 0; r < rows.length; r++) {
      if (String(rows[r][0]) === 'asset_password') { sheet.getRange(r + 1, 2).setValue(DEFAULT_ASSET_PW); break; }
    }
  }
  return s;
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
  var sheet = ss.getSheetByName('帳目');
  var rows = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    out.push({
      id: String(rows[i][0]),
      date: fmtDate_(rows[i][1]),
      type: String(rows[i][2]),
      cat: String(rows[i][3]),
      amount: Number(rows[i][5]) || 0,
      memo: String(rows[i][6] || ''),
      who: String(rows[i][7] || '')
    });
  }
  return out;
}

function readCats_(ss) {
  var rows = ss.getSheetByName('科目').getDataRange().getValues();
  var cats = { income: [], expense: [] };
  for (var i = 1; i < rows.length; i++) {
    var t = String(rows[i][0]);
    if (cats[t]) cats[t].push({ code: String(rows[i][1]), name: String(rows[i][2]) });
  }
  return cats;
}

function catName_(cats, code) {
  var all = cats.income.concat(cats.expense);
  for (var i = 0; i < all.length; i++) if (all[i].code === code) return all[i].name;
  return '';
}

function entryRow_(e, cats) {
  return ["'" + e.id, "'" + e.date, e.type, "'" + e.cat, catName_(cats, e.cat),
          Number(e.amount) || 0, e.memo || '', e.who || '',
          Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')];
}

function writeCats_(ss, cats) {
  var sheet = ss.getSheetByName('科目');
  sheet.clearContents();
  sheet.appendRow(['類型','代號','名稱']);
  var rows = [];
  (cats.income || []).forEach(function(c){ rows.push(['income', "'" + c.code, c.name]); });
  (cats.expense || []).forEach(function(c){ rows.push(['expense', "'" + c.code, c.name]); });
  if (rows.length) sheet.getRange(2, 1, rows.length, 3).setValues(rows);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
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
        return json_({ ok: true, role: role, categories: readCats_(ss), entries: readEntries_(ss),
          assetUrl: settings.asset_url,
          assetPw: canWrite ? settings.asset_password : '' });

      case 'addEntry':
        if (!canWrite) return json_({ ok: false, error: 'no_permission' });
        ss.getSheetByName('帳目').appendRow(entryRow_(req.entry, readCats_(ss)));
        return json_({ ok: true });

      case 'updateEntry':
        if (!canWrite) return json_({ ok: false, error: 'no_permission' });
        sheet = ss.getSheetByName('帳目');
        rows = sheet.getDataRange().getValues();
        for (i = 1; i < rows.length; i++) {
          if (String(rows[i][0]) === String(req.entry.id)) {
            sheet.getRange(i + 1, 1, 1, 9).setValues([entryRow_(req.entry, readCats_(ss))]);
            return json_({ ok: true });
          }
        }
        return json_({ ok: false, error: 'not_found' });

      case 'deleteEntry':
        if (!canWrite) return json_({ ok: false, error: 'no_permission' });
        sheet = ss.getSheetByName('帳目');
        rows = sheet.getDataRange().getValues();
        for (i = 1; i < rows.length; i++) {
          if (String(rows[i][0]) === String(req.id)) {
            sheet.deleteRow(i + 1);
            return json_({ ok: true });
          }
        }
        return json_({ ok: false, error: 'not_found' });

      case 'saveCats':
        if (role !== 'admin') return json_({ ok: false, error: 'no_permission' });
        writeCats_(ss, req.categories);
        return json_({ ok: true });

      case 'saveAll': // 匯入備份／清空：整本重寫（僅管理）
        if (role !== 'admin') return json_({ ok: false, error: 'no_permission' });
        writeCats_(ss, req.categories);
        sheet = ss.getSheetByName('帳目');
        sheet.clearContents();
        sheet.appendRow(['id','日期','類型','科目代號','科目名稱','金額','摘要','經手人','建立時間']);
        var cats = readCats_(ss);
        var data = (req.entries || []).map(function(en){ return entryRow_(en, cats); });
        if (data.length) sheet.getRange(2, 1, data.length, 9).setValues(data);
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
