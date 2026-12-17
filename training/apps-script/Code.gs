/**
 * 油廠國小 研習報名平台｜Google 試算表 + Apps Script 後端
 * 前端頁面放在 GitHub Pages（training/index.html），用 POST 呼叫本 Web App。
 *
 * 安裝（只做一次）：
 * 1. script.google.com 新專案（或試算表 → 擴充功能 → Apps Script）→ 貼上本檔
 * 2. 填好最上面的 INIT_REGISTER_PW、INIT_ADMIN_PW → 儲存 → 函式選 setup → 執行 → 授權
 * 3. 部署 → 新增部署作業 → 類型「網頁應用程式」
 *    執行身分：我；誰可以存取：所有人 → 部署 → 複製網址（…/exec）
 * 4. 把網址貼到 training/index.html 的 API_URL
 * 密碼都放在「設定」工作表，不寫在網頁程式碼裡。
 */

/* ===== 第一次執行 setup 前填這裡（只會寫進試算表一次，之後請到「設定」工作表修改） ===== */
var INIT_REGISTER_PW = '';   // 全校報名密碼
var INIT_ADMIN_PW = '';      // 管理者密碼（留空會自動產生 6 碼）
/* ================================================================================ */

var SH = { cfg: '設定', roster: '名單', ws: '研習', reg: '報名' };
var TZ = 'Asia/Taipei';

var WS_COLS = ['id', 'title', 'subtitle', 'date', 'start', 'end', 'place', 'meet', 'hours', 'audience',
  'quota', 'deadline', 'poster', 'video', 'desc', 'meal', 'status', 'created'];
var WS_HEAD = ['編號', '研習名稱', '副標', '日期', '開始', '結束', '地點', '集合說明', '研習時數', '對象',
  '名額(0=不限)', '報名截止日', '海報網址', '影片網址', '說明', '提供餐點(是/否)', '狀態(開放/關閉/隱藏)', '建立時間'];
var REG_COLS = ['id', 'wid', 'title', 'name', 'group', 'role', 'meal', 'note', 'status', 'time', 'cancelTime'];
var REG_HEAD = ['報名編號', '研習編號', '研習名稱', '姓名', '處室/年段', '職務', '餐點', '備註', '狀態', '報名時間', '取消時間'];

/* ================= 試算表 =================
 * 從試算表「擴充功能 → Apps Script」建立：直接用那份試算表。
 * 從 script.google.com 獨立建立：第一次執行 setup 會自動新建一份試算表並記住。 */
var SS_CACHE = null;
function ss_() {
  if (SS_CACHE) return SS_CACHE;
  var ss = SpreadsheetApp.getActive();
  if (!ss) {
    var props = PropertiesService.getScriptProperties(), id = props.getProperty('SHEET_ID');
    if (id) ss = SpreadsheetApp.openById(id);
    else {
      ss = SpreadsheetApp.create('研習報名平台（資料）');
      props.setProperty('SHEET_ID', ss.getId());
      Logger.log('📊 已建立試算表：' + ss.getUrl());
    }
  }
  SS_CACHE = ss;
  return ss;
}

/* ================= 安裝 ================= */
function setup() {
  var ss = ss_();
  var cfg = sheet_(SH.cfg, ['項目', '內容', '說明']);
  if (cfg.getLastRow() < 2) {
    var admin = String(INIT_ADMIN_PW || Math.floor(100000 + Math.random() * 900000));
    cfg.getRange('B2:B6').setNumberFormat('@');  // 先設純文字，密碼開頭的 0 才不會被吃掉
    cfg.getRange(2, 1, 5, 3).setValues([
      ['平台名稱', '油廠國小 研習報名平台', '顯示在網頁標題'],
      ['承辦', '教務處研發組', '顯示在網頁底部'],
      ['報名密碼', String(INIT_REGISTER_PW), '全校教職員報名／取消時輸入'],
      ['管理密碼', admin, '管理者登入用，請自行修改'],
      ['檔案資料夾ID', '', '上傳的海報影片存放處（setup 自動建立）']
    ]);
    Logger.log('🔐 管理密碼：' + admin + '（可到「設定」工作表修改）');
    if (!INIT_REGISTER_PW) Logger.log('⚠️ 請到「設定」工作表 B4 填入全校報名密碼');
  }
  var ro = sheet_(SH.roster, ['分組', '姓名', '職務']);
  if (ro.getLastRow() < 2) {
    ro.getRange(2, 1, 1, 3).setValues([['教務處', '吳映親', '研發組長']]);
    Logger.log('👥 請把全校教職員名單貼到「名單」工作表（分組｜姓名｜職務），可直接從點歌機系統的名單複製');
  }
  var ws = sheet_(SH.ws, WS_HEAD);
  ws.getRange(1, 1, ws.getMaxRows(), WS_HEAD.length).setNumberFormat('@');
  var rg = sheet_(SH.reg, REG_HEAD);
  rg.getRange(1, 1, rg.getMaxRows(), REG_HEAD.length).setNumberFormat('@');
  folder_();
  var d = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (d && d.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(d);
  Logger.log('📊 資料試算表：' + ss.getUrl());
  Logger.log('✅ 完成。下一步：部署 → 新增部署作業 → 網頁應用程式（執行身分：我／存取：所有人）');
}

function sheet_(name, head) {
  var ss = ss_();
  var s = ss.getSheetByName(name) || ss.insertSheet(name);
  if (s.getLastRow() === 0) {
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#2B3A35').setFontColor('#ffffff');
    s.setFrozenRows(1);
  }
  return s;
}

/* ================= Web App 入口 ================= */
function api_() {
  return { getState: getState, register: register, cancel: cancel, adminCheck: adminCheck, adminState: adminState,
    adminSave: adminSave, adminUpload: adminUpload, adminSetStatus: adminSetStatus,
    adminDeleteWorkshop: adminDeleteWorkshop, adminRegStatus: adminRegStatus };
}

function doGet() {
  return ContentService.createTextOutput('油廠國小研習報名平台 API 運作中');
}

function doPost(e) {
  var out;
  try {
    var body = JSON.parse(e.postData.contents);
    var fn = api_()[body.fn];
    if (!fn) throw new Error('不支援的操作');
    out = { ok: true, data: fn.apply(null, body.args || []) };
  } catch (err) {
    out = { ok: false, error: err.message || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= 讀取 ================= */
function cfg_() {
  var v = ss_().getSheetByName(SH.cfg).getDataRange().getValues(), m = {};
  for (var i = 1; i < v.length; i++) m[String(v[i][0]).trim()] = String(v[i][1]).trim();
  return m;
}

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

function str_(v, kind) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, kind === 'time' ? 'HH:mm' : 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function rows_(name, cols) {
  var s = ss_().getSheetByName(name), v = s.getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!String(v[i][0]).trim()) continue;
    var o = { _row: i + 1 };
    cols.forEach(function (c, j) { o[c] = str_(v[i][j], (c === 'start' || c === 'end') ? 'time' : 'date'); });
    out.push(o);
  }
  return out;
}

function roster_() {
  var v = ss_().getSheetByName(SH.roster).getDataRange().getValues();
  if (v.length < 2) return [];
  var h = v[0].map(function (x) { return String(x); }), gi = -1, ni = -1, ui = -1;
  h.forEach(function (x, i) {
    if (ni < 0 && /姓名|名字/.test(x)) ni = i;
    else if (gi < 0 && /分組|處室|年段|單位|組別/.test(x)) gi = i;
    else if (ui < 0 && /職/.test(x)) ui = i;
  });
  if (ni < 0) ni = 1;
  var out = [], seen = {};
  for (var r = 1; r < v.length; r++) {
    var n = String(v[r][ni]).trim();
    if (!n || seen[n]) continue;
    seen[n] = 1;
    out.push({ g: gi >= 0 ? String(v[r][gi]).trim() || '其他' : '教職員', n: n, u: ui >= 0 ? String(v[r][ui]).trim() : '' });
  }
  return out;
}

function workshops_(all) {
  return rows_(SH.ws, WS_COLS).filter(function (w) { return all || w.status !== '隱藏'; })
    .map(function (w) { w.quota = Number(w.quota) || 0; delete w._row; return w; });
}

function regs_(withNote) {
  return rows_(SH.reg, REG_COLS).map(function (r) {
    delete r._row; if (!withNote) delete r.note; return r;
  });
}

function getState() {
  var c = cfg_();
  return {
    today: today_(),
    config: { name: c['平台名稱'] || '研習報名平台', contact: c['承辦'] || '教務處研發組' },
    roster: roster_(),
    workshops: workshops_(false),
    regs: regs_(false)
  };
}

/* ================= 報名 / 取消 ================= */
function checkPw_(pw) {
  if (!cfg_()['報名密碼']) throw new Error('系統尚未設定報名密碼，請洽承辦人');
  if (String(pw || '').trim() !== cfg_()['報名密碼']) throw new Error('報名密碼錯誤，請再確認一次');
}

var EXT_GROUP = '兼任／代課教師';
var EXT_TYPES = ['兼任教師', '代理教師', '代課教師', '其他'];

function register(wid, name, meal, note, pw, ext) {
  checkPw_(pw);
  var p;
  if (ext && ext.name) {
    // 不在名單上的兼任／代理／代課老師：手動填寫
    name = String(ext.name).replace(/\s+/g, '').slice(0, 20);
    if (name.length < 2) throw new Error('請填寫完整姓名');
    var type = EXT_TYPES.indexOf(ext.type) >= 0 ? ext.type : '兼任教師';
    var unit = String(ext.unit || '').trim().slice(0, 20);
    p = roster_().filter(function (r) { return r.n === name; })[0] ||
      { g: EXT_GROUP, n: name, u: type + (unit ? '・' + unit : '') };
  } else {
    p = roster_().filter(function (r) { return r.n === name; })[0];
    if (!p) throw new Error('名單中找不到這位老師，請洽承辦人');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var w = workshops_(true).filter(function (x) { return x.id === wid; })[0];
    if (!w || w.status === '隱藏') throw new Error('找不到這場研習');
    if (w.status !== '開放') throw new Error('這場研習目前不開放報名');
    var t = today_();
    if (w.deadline && t > w.deadline) throw new Error('報名已截止');
    if (w.date && t > w.date) throw new Error('研習已結束');
    var act = regs_(true).filter(function (r) { return r.wid === wid && r.status === '報名'; });
    if (act.some(function (r) { return r.name === name; })) throw new Error(name + ' 已經報名過這場研習囉');
    if (w.quota > 0 && act.length >= w.quota) throw new Error('名額已滿，謝謝你的熱情！');
    var now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    var id = 'R' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    var row = [id, wid, w.title, name, p.g, p.u, meal || '', String(note || '').slice(0, 80), '報名', now, ''];
    var s = ss_().getSheetByName(SH.reg);
    s.getRange(s.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  } finally { lock.releaseLock(); }
  return getState();
}

function cancel(regId, pw) {
  checkPw_(pw);
  var r = rows_(SH.reg, REG_COLS).filter(function (x) { return x.id === regId; })[0];
  if (!r || r.status !== '報名') throw new Error('找不到這筆報名');
  var w = workshops_(true).filter(function (x) { return x.id === r.wid; })[0];
  if (w && w.date && today_() > w.date) throw new Error('研習已結束，無法取消');
  setReg_(r._row, '取消');
  return getState();
}

function setReg_(row, status) {
  var s = ss_().getSheetByName(SH.reg);
  s.getRange(row, REG_COLS.indexOf('status') + 1).setValue(status);
  s.getRange(row, REG_COLS.indexOf('cancelTime') + 1)
    .setValue(status === '取消' ? Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss') : '');
}

/* ================= 管理者 ================= */
function admin_(code) {
  if (!code || String(code).trim() !== cfg_()['管理密碼']) throw new Error('管理密碼錯誤');
}

function adminCheck(code) {
  try { admin_(code); return true; } catch (e) { return false; }
}

function adminState(code) {
  admin_(code);
  var st = getState();
  st.workshops = workshops_(true);
  st.regs = regs_(true);
  return st;
}

function adminSave(code, w) {
  admin_(code);
  if (!w || !String(w.title || '').trim()) throw new Error('請填研習名稱');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(w.date || '')) throw new Error('請選研習日期');
  var s = ss_().getSheetByName(SH.ws);
  var list = rows_(SH.ws, WS_COLS), old = w.id ? list.filter(function (x) { return x.id === w.id; })[0] : null;
  if (!old) {
    w.id = 'W' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss');
    w.created = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  } else w.created = old.created;
  if (!w.deadline) w.deadline = w.date;
  if (!w.status) w.status = '開放';
  var row = WS_COLS.map(function (c) { return w[c] == null ? '' : String(w[c]); });
  var at = old ? old._row : s.getLastRow() + 1;
  s.getRange(at, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  if (old && old.title !== w.title) {
    var rs = ss_().getSheetByName(SH.reg), col = REG_COLS.indexOf('title') + 1;
    rows_(SH.reg, REG_COLS).forEach(function (r) { if (r.wid === w.id) rs.getRange(r._row, col).setValue(w.title); });
  }
  var st = adminState(code); st.savedId = w.id; return st;
}

function adminSetStatus(code, wid, status) {
  admin_(code);
  if (['開放', '關閉', '隱藏'].indexOf(status) < 0) throw new Error('狀態不正確');
  var w = rows_(SH.ws, WS_COLS).filter(function (x) { return x.id === wid; })[0];
  if (!w) throw new Error('找不到研習');
  ss_().getSheetByName(SH.ws).getRange(w._row, WS_COLS.indexOf('status') + 1).setValue(status);
  return adminState(code);
}

function adminDeleteWorkshop(code, wid) {
  admin_(code);
  var w = rows_(SH.ws, WS_COLS).filter(function (x) { return x.id === wid; })[0];
  if (!w) throw new Error('找不到研習');
  if (rows_(SH.reg, REG_COLS).some(function (r) { return r.wid === wid && r.status === '報名'; }))
    throw new Error('已有人報名，請改用「隱藏」保留紀錄');
  ss_().getSheetByName(SH.ws).deleteRow(w._row);
  return adminState(code);
}

function adminRegStatus(code, regId, status) {
  admin_(code);
  var r = rows_(SH.reg, REG_COLS).filter(function (x) { return x.id === regId; })[0];
  if (!r) throw new Error('找不到這筆報名');
  if (status === '刪除') ss_().getSheetByName(SH.reg).deleteRow(r._row);
  else setReg_(r._row, status === '報名' ? '報名' : '取消');
  return adminState(code);
}

/* ================= 上傳海報／影片到雲端硬碟 ================= */
function folder_() {
  var c = cfg_(), id = c['檔案資料夾ID'];
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('研習報名平台_海報影片');
  var s = ss_().getSheetByName(SH.cfg), v = s.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === '檔案資料夾ID') s.getRange(i + 1, 2).setValue(f.getId());
  return f;
}

function adminUpload(code, filename, mime, b64) {
  admin_(code);
  if (!/^(image|video)\//.test(mime || '')) throw new Error('只能上傳圖片或影片');
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, filename);
  var file = folder_().createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (e) { throw new Error('檔案已上傳，但學校帳號不允許公開分享。請改用「貼網址」方式（例如 YouTube 影片）'); }
  var id = file.getId();
  return {
    id: id,
    url: /^image\//.test(mime) ? 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1600'
      : 'https://drive.google.com/file/d/' + id + '/preview'
  };
}

/* ================= 範例資料（選用） ================= */
function seedWalkWorkshop() {
  var c = cfg_();
  adminSave(c['管理密碼'], {
    title: '從油廠出發，走進眷村', subtitle: '油廠國小・社區走讀研習',
    date: '2027-01-06', start: '13:30', end: '16:30', place: '左營海軍眷村文化園區（建業新村）',
    meet: '13:30 噴水池前集合', hours: '3', audience: '本校教職員', quota: '0', deadline: '2026-12-25',
    poster: 'https://ince1127.github.io/r-d/training/media/walk-poster.jpg',
    video: 'https://ince1127.github.io/r-d/training/media/walk-promo.mp4',
    desc: '腳步有溫度，土地有故事。\n從油廠出發，步行約 2.8 公里走進左營海軍眷村文化園區，看老屋、逛巷弄，用台語認識在地地名與故事。\n備有在地美食文青風下午茶，錯過可惜！\n\n請穿好走的鞋、帶水壺與帽子。',
    meal: '是', status: '開放'
  });
}
