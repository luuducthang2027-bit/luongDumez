/**
 * TRẢ LƯƠNG NHÂN CÔNG DUMEZ — Backend Google Apps Script
 * Cách dùng:
 *  1. Tạo Google Sheet mới (vd: "Luong Dumez") → Tiện ích mở rộng → Apps Script
 *  2. Dán toàn bộ file này vào Code.gs → Lưu → chạy hàm setup() 1 lần (cấp quyền)
 *  3. Triển khai → Tùy chọn triển khai mới → Ứng dụng web
 *       Thực thi dưới dạng: Tôi | Người có quyền truy cập: Bất kỳ ai
 *  4. Tạo thêm file HTML tên "index" (Tệp → + → HTML) → dán toàn bộ nội dung index.html vào
 *  5. Triển khai lại → mở URL /exec là dùng được tool (chạy trên script.google.com, không bị cảnh báo)
 * Tài khoản ban đầu: admin, account (kế toán), pedro. Mật khẩu sinh ngẫu nhiên, xem ở Nhật ký thực thi khi chạy setup().
 * Quyền: admin | account (kế toán) | chamcong (chỉ điểm danh) | chamcong_t7 (chỉ điểm danh thứ 7–CN, vd pedro) | xem
 */

var SH = {
  WORKERS: 'NhanVien',
  LINES: 'BangLuong',
  USERS: 'Users',
  SETTINGS: 'CaiDat',
  LOG: 'NhatKy',
  ATT: 'DiemDanh',
  ATT_WE: 'LamT7CN',
  ATT_OUT: 'ThueNgoai',
  ROLL: 'DiemDanhGio'
};
var COLS = {
  NhanVien: ['id', 'name', 'aliases', 'group', 'status', 'phone', 'empId', 'idNo', 'address', 'rate', 'weekendRate', 'crew', 'hireDate', 'payMethod', 'bank', 'account', 'accountName', 'active', 'note', 'updatedAt'],
  BangLuong: ['id', 'month', 'type', 'period', 'workerId', 'name', 'days', 'dayList', 'rate', 'otHours', 'otRate', 'bonus', 'advance', 'deduction', 'gross', 'net', 'netManual',
    'sheetAmount', 'status', 'payMethod', 'bank', 'account', 'accountName', 'txRef', 'paidDate', 'paidBy', 'approvedBy', 'approvedAt', 'receiptId', 'receiptAt', 'receiptBy', 'receiptCheck', 'note', 'updatedAt', 'updatedBy'],
  Users: ['username', 'passHash', 'role', 'fullName', 'active', 'mustChange', 'lastLogin'],
  CaiDat: ['key', 'value'],
  NhatKy: ['time', 'user', 'action', 'detail'],
  DiemDanh: ['id', 'month', 'type', 'workerId', 'name', 'marks', 'otMarks', 'total', 'otTotal', 'updatedAt', 'updatedBy'],
  LamT7CN: ['id', 'month', 'type', 'workerId', 'name', 'marks', 'otMarks', 'total', 'otTotal', 'updatedAt', 'updatedBy'],
  ThueNgoai: ['id', 'month', 'type', 'workerId', 'name', 'marks', 'otMarks', 'total', 'otTotal', 'updatedAt', 'updatedBy'],
  DiemDanhGio: ['id', 'date', 'month', 'workerId', 'name', 'group', 's1', 't1', 's2', 't2', 's3', 't3', 'note', 'updatedAt', 'updatedBy']
};

var TEXT_COLS = ['idNo', 'hireDate', 'id', 'month', 'phone', 'account', 'empId', 'dayList', 'txRef', 'paidDate', 'passHash', 'workerId', 'username', 'key', 'value', 'approvedAt', 'updatedAt', 'marks', 'otMarks', 'receiptId', 'receiptAt', 'lastLogin', 'date', 't1', 't2', 't3', 's1', 's2', 's3'];

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(COLS).forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, COLS[n].length).setValues([COLS[n]]).setFontWeight('bold').setBackground('#c2410c').setFontColor('#fff');
      sh.setFrozenRows(1);
    }
  });
  var us = ss.getSheetByName(SH.USERS);
  if (us.getLastRow() < 2) {
    us.appendRow(['admin', firstPass_('admin'), 'admin', 'Quản trị (Phòng QLTS)', true, true, '']);
    us.appendRow(['account', firstPass_('account'), 'account', 'Accounting', true, true, '']);
    us.appendRow(['pedro', firstPass_('pedro'), 'chamcong_t7', 'Pedro', true, true, '']);
  }
  var d = ss.getSheetByName('Sheet1') || ss.getSheetByName('Trang tính1');
  if (d && ss.getSheets().length > 1 && d.getLastRow() === 0) ss.deleteSheet(d);
  return 'OK';
}

/* tạo sheet còn thiếu + đổi tài khoản ketoan cũ -> account */
function ensure_() {
  var cache = CacheService.getScriptCache();
  if (cache.get('ensure_v8')) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SH.USERS)) { setup(); return; }
  Object.keys(COLS).forEach(function (n) {
    if (!ss.getSheetByName(n)) {
      var sh = ss.insertSheet(n);
      sh.getRange(1, 1, 1, COLS[n].length).setValues([COLS[n]]).setFontWeight('bold').setBackground('#c2410c').setFontColor('#fff');
      sh.setFrozenRows(1);
    }
  });
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('mig_account')) {
    if (findRow_(SH.USERS, 'username', 'ketoan') && !findRow_(SH.USERS, 'username', 'account'))
      updateWhere_(SH.USERS, 'username', 'ketoan', { username: 'account', passHash: firstPass_('account'), role: 'account', fullName: 'Accounting' });
    props.setProperty('mig_account', '1');
  }
  if (!props.getProperty('mig_pedro')) {
    if (!findRow_(SH.USERS, 'username', 'pedro')) append_(SH.USERS, { username: 'pedro', passHash: firstPass_('pedro'), role: 'chamcong_t7', fullName: 'Pedro', active: true });
    props.setProperty('mig_pedro', '1');
  }
  addCols_(SH.USERS);
  cache.put('ensure_v8', '1', 21600);
}

function firstPass_(name) {
  var p = 'Nc' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  Logger.log('Mật khẩu ban đầu của ' + name + ': ' + p + ' (bắt buộc đổi khi đăng nhập lần đầu)');
  return hashStore_(sha256_(p));
}
function sha256_(s) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 0xff).toString(16)).slice(-2); }).join('');
}

/* ---------- BẢO MẬT: băm có muối + khoá bí mật, phiên đăng nhập có hạn ---------- */
var ROLES = ['admin', 'account', 'ketoan', 'chamcong', 'chamcong_t7', 'xem'];
var SESSION_TTL = 21600, SESSION_MAX = 12 * 3600 * 1000; // không dùng 6 giờ thì hết phiên; tối đa 12 giờ
var WEAK = ['admin123', 'account123', 'pedro123', 'ketoan123', '123456', '12345678', 'password', 'admin', '123456789', 'qwerty'];
function pepper_() {
  var P = PropertiesService.getScriptProperties(), k = P.getProperty('pepper');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); P.setProperty('pepper', k); }
  return k;
}
function hex_(b) { return b.map(function (x) { return ('0' + (x & 0xff).toString(16)).slice(-2); }).join(''); }
function hashStore_(clientHash, salt) {
  salt = salt || Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  var k = pepper_(), v = String(clientHash);
  for (var i = 0; i < 200; i++) v = hex_(Utilities.computeHmacSha256Signature(salt + ':' + v, k));
  return 'v2$' + salt + '$' + v;
}
function passOk_(stored, clientHash) {
  stored = String(stored || ''); clientHash = String(clientHash || '');
  if (!/^[0-9a-f]{64}$/.test(clientHash)) return false;
  if (stored.indexOf('v2$') === 0) { var p = stored.split('$'); return hashStore_(clientHash, p[1]) === stored; }
  return stored !== '' && stored === clientHash; // kiểu cũ: đúng thì nâng cấp ngay
}
function isWeak_(clientHash) { return WEAK.some(function (w) { return sha256_(w) === clientHash; }); }
function sv_(u) { var P = PropertiesService.getScriptProperties(); return (P.getProperty('sv:*') || '0') + '.' + (P.getProperty('sv:' + String(u).toLowerCase()) || '0'); }
function bumpSv_(u) { PropertiesService.getScriptProperties().setProperty('sv:' + (u === '*' ? '*' : String(u).toLowerCase()), Date.now().toString(36)); }
function newSession_(u) {
  var tok = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  CacheService.getScriptCache().put('S_' + tok, JSON.stringify({ u: u.username, sv: sv_(u.username), exp: Date.now() + SESSION_MAX }), SESSION_TTL);
  return tok;
}
function session_(tok) {
  if (!/^[0-9a-f]{64}$/.test(String(tok || ''))) return null;
  var c = CacheService.getScriptCache(), raw = c.get('S_' + tok); if (!raw) return null;
  var s = JSON.parse(raw); if (Date.now() > s.exp || s.sv !== sv_(s.u)) { c.remove('S_' + tok); return null; }
  var us = read_(SH.USERS), me = null;
  for (var i = 0; i < us.length; i++) if (String(us[i].username).toLowerCase() === String(s.u).toLowerCase()) me = us[i];
  if (!me || String(me.active) === 'false') return null;
  c.put('S_' + tok, raw, SESSION_TTL); // còn dùng thì gia hạn
  return me;
}
function truthy_(x) { return x === true || String(x).toLowerCase() === 'true'; }
function addCols_(n) { // thêm cột mới vào sheet cũ mà không đụng dữ liệu
  var sh = sheet_(n); if (!sh) return; var lc = Math.max(1, sh.getLastColumn());
  var h = sh.getRange(1, 1, 1, lc).getValues()[0].map(String);
  COLS[n].forEach(function (k) { if (h.indexOf(k) < 0) { h.push(k); sh.getRange(1, h.length, 1, 1).setValues([[k]]).setFontWeight('bold').setBackground('#c2410c').setFontColor('#fff'); } });
}
function safeCell_(x) { // chặn chèn công thức vào Sheet (=, +, @, -chữ)
  return typeof x === 'string' && (/^[=+@\t\r]/.test(x) || /^-[^0-9.\s]/.test(x)) ? "'" + x : x;
}
var PII = ['idNo', 'address', 'phone', 'account', 'accountName', 'bank'];

var UI_URL = 'https://raw.githubusercontent.com/luuducthang2027-bit/luongDumez/main/index.html';

function doGet(e) {
  if (e && e.parameter && e.parameter.ping) return json_({ ok: true, app: 'luong-dumez', time: new Date().toISOString() });
  // Giao diện: tự lấy bản mới nhất từ GitHub (cập nhật tự động); lỗi mạng → dùng file "index" trong dự án
  var out;
  try {
    var r = UrlFetchApp.fetch(UI_URL + '?t=' + Date.now(), { muteHttpExceptions: true });
    var html = r.getResponseCode() === 200 ? r.getContentText('UTF-8') : '';
    if (html.indexOf('<html') < 0) throw new Error('bad ui');
    out = HtmlService.createHtmlOutput(html);
  } catch (err) { out = HtmlService.createHtmlOutputFromFile('index'); }
  return out
    .setTitle('Dumez Workers Payroll')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT); // không cho trang lạ nhúng
}

function doPost(e) {
  return json_(run_(JSON.parse((e.postData && e.postData.contents) || '{}')));
}

/* gọi từ giao diện chạy trong Apps Script (google.script.run) */
function apiCall(body) {
  return JSON.stringify(run_(JSON.parse(body || '{}')));
}

function run_(req) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    ensure_();
    return handle_(req);
  } catch (err) {
    return { ok: false, error: String(err) };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function handle_(req) {
    var a = req.action, d = req.data || {}, fc = CacheService.getScriptCache(), me;
    if (a === 'login') { // Sai 10 lần thì khóa tài khoản đó 15 phút
      var un = String(req.user || '').trim().toLowerCase().slice(0, 40), fk = 'f_' + un, fails = Number(fc.get(fk) || 0);
      if (fails >= 10) { log_(un, 'loginLocked', ''); return ({ ok: false, error: 'LOCKED' }); }
      var us = read_(SH.USERS), u = null;
      for (var i = 0; i < us.length; i++) if (String(us[i].username).toLowerCase() === un) u = us[i];
      if (!u || String(u.active) === 'false' || !passOk_(u.passHash, req.pass)) { fc.put(fk, String(fails + 1), 900); log_(un, 'loginFail', 'lần ' + (fails + 1)); return ({ ok: false, error: 'AUTH' }); }
      fc.remove(fk);
      var must = truthy_(u.mustChange) || isWeak_(req.pass), patch = { lastLogin: new Date().toISOString() };
      if (must) patch.mustChange = true; // mật khẩu yếu/mặc định: khoá mọi thao tác tới khi đổi
      if (String(u.passHash).indexOf('v2$') !== 0) patch.passHash = hashStore_(req.pass); // nâng cấp kiểu băm cũ
      updateWhere_(SH.USERS, 'username', u.username, patch);
      log_(u.username, 'login', must ? 'phải đổi mật khẩu' : '');
      return ({ ok: true, token: newSession_(u), role: u.role, fullName: u.fullName, mustChange: must });
    }
    if (a === 'ssoLogin') { // Đăng nhập 1 lần từ AssetHome: tool chỉ dành cho admin trang chủ, hoặc người có tài khoản tool trùng tên đăng nhập
      var q = qltsUser_(d.portalToken, 'luong'); if (!q) return ({ ok: false, error: 'SSO' });
      var us2 = read_(SH.USERS).filter(function (x) { return String(x.active) !== 'false'; }), u2 = null;
      us2.forEach(function (x) { if (!u2 && String(x.username).toLowerCase() === q.user) u2 = x; });
      if (!u2 && q.role === 'admin') us2.forEach(function (x) { if (!u2 && x.role === 'admin') u2 = x; });
      if (!u2) { log_(q.user, 'ssoFail', 'không có tài khoản tool'); return ({ ok: false, error: 'SSO' }); }
      updateWhere_(SH.USERS, 'username', u2.username, { lastLogin: new Date().toISOString() });
      log_(u2.username, 'ssoLogin', 'AssetHome: ' + q.user);
      return ({ ok: true, token: newSession_(u2), user: u2.username, role: u2.role, fullName: u2.fullName, mustChange: false });
    }
    me = session_(req.token);
    if (!me) return ({ ok: false, error: 'SESSION' });
    if (a === 'logout') { fc.remove('S_' + req.token); return ({ ok: true }); }
    if (a === 'changePass') {
      if (!passOk_(me.passHash, d.oldHash)) { log_(me.username, 'changePassFail', ''); return ({ ok: false, error: 'OLDPASS' }); }
      if (!/^[0-9a-f]{64}$/.test(String(d.newHash || '')) || d.newHash === d.oldHash || isWeak_(d.newHash)) return ({ ok: false, error: 'WEAKPASS' });
      updateWhere_(SH.USERS, 'username', me.username, { passHash: hashStore_(d.newHash), mustChange: false });
      bumpSv_(me.username); fc.remove('S_' + req.token); // đăng xuất mọi máy khác
      log_(me.username, 'changePass', '');
      return ({ ok: true, token: newSession_(me) });
    }
    if (truthy_(me.mustChange) && a !== 'login') return ({ ok: false, error: 'MUSTCHANGE' });

    if (a === 'load' && (me.role === 'chamcong' || me.role === 'chamcong_t7')) { // chỉ thấy tên nhân công + điểm danh
      var ws = read_(SH.WORKERS).map(function (w) { return { id: w.id, name: w.name, group: w.group, status: w.status, active: w.active, rate: '', weekendRate: '' }; });
      var at = me.role === 'chamcong_t7' ? read_(SH.ATT_WE) : read_(SH.ATT).concat(read_(SH.ATT_WE), read_(SH.ATT_OUT));
      var mo1 = monthsOf_([], at);
      if (d.since) at = at.filter(function (r) { return String(r.month) >= String(d.since); });
      return ({ ok: true, role: me.role, workers: ws, lines: [], attendance: at, revs: revs_(), months: mo1, since: d.since || '', settings: {} });
    }
    if (a === 'load') {
      var L0 = read_(SH.LINES), A0 = read_(SH.ATT).concat(read_(SH.ATT_WE), read_(SH.ATT_OUT));
      var mo = monthsOf_(L0, A0);
      if (d.since) { // chỉ gửi các tháng từ mốc này trở đi (mặc định 12 tháng gần nhất) cho nhẹ
        var ss0 = String(d.since);
        L0 = L0.filter(function (r) { return String(r.month) >= ss0; });
        A0 = A0.filter(function (r) { return String(r.month) >= ss0; });
      }
      var R0 = read_(SH.ROLL); if (d.since) R0 = R0.filter(function (r) { return String(r.month) >= String(d.since); });
      var out = { ok: true, role: me.role, workers: read_(SH.WORKERS), lines: L0, attendance: A0, roll: R0, revs: revs_(), months: mo, since: d.since || '', settings: settings_() };
      if (!isEditor_(me)) out.workers = out.workers.map(function (w) { var o = {}; Object.keys(w).forEach(function (k) { if (PII.indexOf(k) < 0) o[k] = w[k]; }); return o; }); // tài khoản xem: ẩn giấy tờ, địa chỉ, SĐT
      if (me.role === 'admin') out.users = read_(SH.USERS).map(function (u) { return { username: u.username, role: u.role, fullName: u.fullName, active: u.active, mustChange: truthy_(u.mustChange), lastLogin: u.lastLogin }; });
      return (out);
    }
    if (a === 'pay') { // kế toán + admin: đánh dấu đã chuyển / huỷ
      if (me.role !== 'admin' && me.role !== 'account' && me.role !== 'ketoan') return ({ ok: false, error: 'ROLE' });
      var now = new Date().toISOString(), patches = {};
      (d.items || []).forEach(function (it) {
        var p = { status: it.status, txRef: it.txRef || '', paidDate: it.paidDate || '', paidBy: it.status === 'PAID' ? me.username : '', updatedAt: now, updatedBy: me.username };
        if (it.payMethod === 'Cash') { p.payMethod = 'Cash'; p.bank = ''; p.account = ''; }
        patches[it.id] = p;
      });
      var n = patchMany_(SH.LINES, 'id', patches, function (row) { return row.status !== 'DRAFT'; }); // chưa duyệt thì không cho trả
      log_(me.username, 'pay', n + ' dòng');
      return ({ ok: true, updated: n, revs: bump_(lineKeys_(Object.keys(patches))) });
    }
    if (a === 'uploadReceipt' || a === 'removeReceipt' || a === 'getReceipt') {
      if (me.role !== 'admin' && me.role !== 'account' && me.role !== 'ketoan') return ({ ok: false, error: 'ROLE' });
      if (a === 'getReceipt') {
        // chỉ mở đúng ảnh phiếu ký đang gắn với một dòng lương, không mở file Drive bất kỳ
        if (!d.fileId || !read_(SH.LINES).some(function (l) { return String(l.receiptId) === String(d.fileId); })) return ({ ok: false, error: 'FILE' });
        var fb = DriveApp.getFileById(d.fileId).getBlob();
        return ({ ok: true, dataUrl: 'data:' + fb.getContentType() + ';base64,' + Utilities.base64Encode(fb.getBytes()) });
      }
      if (a === 'removeReceipt') {
        if (me.role !== 'admin') return ({ ok: false, error: 'ROLE' });
        var pr = {}; (d.ids || []).forEach(function (id) { pr[id] = { receiptId: '', receiptAt: '', receiptBy: '', receiptCheck: '' }; });
        patchMany_(SH.LINES, 'id', pr);
        log_(me.username, 'removeReceipt', (d.ids || []).join(','));
        return ({ ok: true, revs: bump_(lineKeys_(d.ids || [])) });
      }
      var m = String(d.dataUrl || '').match(/^data:(image\/[a-z]+);base64,(.+)$/);
      if (!m) return ({ ok: false, error: 'IMG' });
      var month = String((d.ids || [''])[0]).split('|')[0];
      var file = receiptFolder_(month).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], (d.name || 'receipt') + '_' + Date.now() + '.jpg'));
      var at = new Date().toISOString(), pu = {};
      var fid = file.getId(), ck = d.checks || {};
      (d.ids || []).forEach(function (id) { pu[id] = { receiptId: fid, receiptAt: at, receiptBy: me.username, receiptCheck: ck[id] || '' }; });
      var n2 = patchMany_(SH.LINES, 'id', pu);
      log_(me.username, 'uploadReceipt', n2 + ' dòng ' + file.getId());
      return ({ ok: true, fileId: file.getId(), at: at, updated: n2, revs: bump_(lineKeys_(d.ids || [])) });
    }
    if (a === 'saveAttendance') { // admin + chấm công: thay toàn bộ điểm danh 1 tháng + loại
      if (!isEditor_(me) && me.role !== 'chamcong' && !(me.role === 'chamcong_t7' && d.type === 'WEEKEND')) return ({ ok: false, error: 'ROLE' });
      var kA = 'A|' + d.month + '|' + d.type; if (stale_(kA, d)) return ({ ok: false, error: 'CONFLICT' });
      var shA = d.type === 'WEEKEND' ? SH.ATT_WE : d.type === 'OUTSRC' ? SH.ATT_OUT : SH.ATT;
      var allA = read_(shA).filter(function (r) { return !(r.month === d.month && r.type === d.type); });
      writeAll_(shA, allA.concat(d.rows || []));
      log_(me.username, 'saveAttendance', d.month + ' ' + d.type + ' ' + (d.rows || []).length);
      return ({ ok: true, revs: bump_([kA]) });
    }
    if (a === 'saveRoll') { // điểm danh theo giờ (8:00 · 13:30 · 17:00): admin + kế toán
      if (!isEditor_(me)) return ({ ok: false, error: 'ROLE' });
      var dt = String(d.date || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(dt)) return ({ ok: false, error: 'DATE' });
      if (stale_('R|' + dt, d)) return ({ ok: false, error: 'CONFLICT' });
      var keepR = read_(SH.ROLL).filter(function (r) { return String(r.date) !== dt; });
      var nowR = new Date().toISOString();
      var rowsR = (d.rows || []).map(function (r) { r.date = dt; r.month = dt.slice(0, 7); r.id = dt + '|' + r.workerId; r.updatedAt = nowR; r.updatedBy = me.username; return r; });
      writeAll_(SH.ROLL, keepR.concat(rowsR));
      log_(me.username, 'saveRoll', dt + ' ' + rowsR.length);
      return ({ ok: true, revs: bump_(['R|' + dt]) });
    }
    // kế toán (account) làm toàn bộ quy trình, trừ duyệt — admin là người duyệt
    if (a === 'saveWorkers' || a === 'saveLines') { if (!isEditor_(me)) return ({ ok: false, error: 'ROLE' }); }
    else if (me.role !== 'admin') return ({ ok: false, error: 'ROLE' });
    if (a === 'saveWorkers') { if (stale_('W', d)) return ({ ok: false, error: 'CONFLICT' }); if (!(d.workers || []).length) return ({ ok: false, error: 'EMPTY' }); writeAll_(SH.WORKERS, d.workers || []); log_(me.username, 'saveWorkers', (d.workers || []).length); return ({ ok: true, revs: bump_(['W']) }); }
    if (a === 'saveLines') { // thay toàn bộ dòng của 1 tháng + loại, giữ nguyên dòng đã trả
      if (stale_('L|' + d.month, d)) return ({ ok: false, error: 'CONFLICT' });
      var all = read_(SH.LINES);
      var paid = {};
      all.forEach(function (l) { if (l.month === d.month && l.type === d.type && l.status === 'PAID') paid[l.id] = l; });
      var keep = all.filter(function (l) { return !(l.month === d.month && l.type === d.type); });
      var rc = {};
      all.forEach(function (l) { if (l.month === d.month && l.type === d.type && l.receiptId) rc[l.id] = l; });
      var srv = {}; all.forEach(function (l) { if (l.month === d.month && l.type === d.type) srv[l.id] = l; });
      var isAcc = me.role !== 'admin';
      var incoming = (d.lines || []).map(function (l) {
        var x = paid[l.id] || l;
        if (isAcc) { // kế toán không được duyệt / huỷ duyệt / sửa dòng đã duyệt
          var sv = srv[x.id];
          if (sv && sv.status !== 'DRAFT') x = sv;
          else if (x.status !== 'DRAFT') { x.status = 'DRAFT'; x.approvedBy = ''; x.approvedAt = ''; }
        }
        if (!x.receiptId && rc[x.id]) { x.receiptId = rc[x.id].receiptId; x.receiptAt = rc[x.id].receiptAt; x.receiptBy = rc[x.id].receiptBy; x.receiptCheck = rc[x.id].receiptCheck; }
        return x;
      });
      Object.keys(paid).forEach(function (id) { if (!incoming.some(function (l) { return l.id === id; })) incoming.push(paid[id]); });
      if (isAcc) Object.keys(srv).forEach(function (id) { if (srv[id].status === 'APPROVED' && !incoming.some(function (l) { return l.id === id; })) incoming.push(srv[id]); }); // không xoá được dòng đã duyệt
      writeAll_(SH.LINES, keep.concat(incoming));
      log_(me.username, 'saveLines', d.month + ' ' + d.type + ' ' + incoming.length);
      return ({ ok: true, revs: bump_(['L|' + d.month]) });
    }
    if (a === 'saveSettings') {
      var rows = Object.keys(d.settings || {}).map(function (k) { return { key: k, value: JSON.stringify(d.settings[k]) }; });
      writeAll_(SH.SETTINGS, rows);
      return ({ ok: true });
    }
    if (a === 'saveUser') {
      var u = d.user || {}, uname = String(u.username || '').trim();
      if (!/^[A-Za-z0-9._-]{3,30}$/.test(uname)) return ({ ok: false, error: 'USERNAME' });
      if (ROLES.indexOf(u.role) < 0) return ({ ok: false, error: 'ROLE' });
      var all = read_(SH.USERS), ex = null;
      all.forEach(function (x) { if (String(x.username).toLowerCase() === uname.toLowerCase()) ex = x; });
      var act = u.active !== false;
      if (String(uname).toLowerCase() === String(me.username).toLowerCase() && (u.role !== 'admin' || !act)) return ({ ok: false, error: 'SELF' });
      var admins = all.filter(function (x) { return x.role === 'admin' && String(x.active) !== 'false' && String(x.username).toLowerCase() !== uname.toLowerCase(); }).length + (u.role === 'admin' && act ? 1 : 0);
      if (admins < 1) return ({ ok: false, error: 'LASTADMIN' });
      var patch = { username: ex ? ex.username : uname, role: u.role, fullName: String(u.fullName || '').slice(0, 80), active: act };
      if (u.passHash) {
        if (!/^[0-9a-f]{64}$/.test(String(u.passHash)) || isWeak_(u.passHash)) return ({ ok: false, error: 'WEAKPASS' });
        patch.passHash = hashStore_(u.passHash); patch.mustChange = u.forceChange === true; // admin chọn có bắt đổi ở lần đăng nhập đầu hay không
      }
      if (ex) updateWhere_(SH.USERS, 'username', ex.username, patch);
      else { if (!u.passHash) return ({ ok: false, error: 'PASS' }); patch.lastLogin = ''; append_(SH.USERS, patch); }
      if (ex && (u.passHash || ex.role !== u.role || String(ex.active) !== String(act))) bumpSv_(ex.username); // đổi quyền/khoá → đăng xuất ngay
      fc.remove('f_' + uname.toLowerCase()); // admin lưu tài khoản = mở khoá đăng nhập sai nhiều lần
      log_(me.username, 'saveUser', uname + ' ' + u.role + (act ? '' : ' (khoá)') + (u.passHash ? ' đặt lại mật khẩu' : ''));
      return ({ ok: true });
    }
    if (a === 'revokeSessions') { // admin: đăng xuất 1 người hoặc tất cả (khoá khẩn cấp)
      var who = d.username === '*' ? '*' : String(d.username || '');
      if (!who) return ({ ok: false, error: 'USERNAME' });
      bumpSv_(who); log_(me.username, 'revokeSessions', who);
      return ({ ok: true, token: who === '*' || who.toLowerCase() === String(me.username).toLowerCase() ? newSession_(me) : undefined });
    }
    return ({ ok: false, error: 'ACTION' });
}

/* ---------- chống ghi đè lẫn nhau: mỗi phần dữ liệu có số phiên bản, người lưu sau mà dữ liệu đã đổi thì bị từ chối ---------- */
function revs_() { var a = PropertiesService.getScriptProperties().getProperties(), o = {}; Object.keys(a).forEach(function (k) { if (k.indexOf('rv:') === 0) o[k.slice(3)] = a[k]; }); return o; }
function stale_(k, d) { var cur = PropertiesService.getScriptProperties().getProperty('rv:' + k) || ''; return d.rev !== undefined && String(d.rev || '') !== cur; } // trang cũ chưa gửi rev thì vẫn cho lưu như trước
function bump_(keys) { var P = PropertiesService.getScriptProperties(), o = {}, v = Date.now().toString(36); keys.forEach(function (k) { if (o[k]) return; P.setProperty('rv:' + k, v); o[k] = v; }); return o; }
function lineKeys_(ids) { return ids.map(function (id) { return 'L|' + String(id).split('|')[0]; }); }

/* ---------- helpers ---------- */
function receiptFolder_(month) {
  var rootName = 'Luong Dumez - Giay ky nhan';
  var it = DriveApp.getFoldersByName(rootName);
  var root = it.hasNext() ? it.next() : DriveApp.createFolder(rootName);
  var it2 = root.getFoldersByName(month || 'khac');
  return it2.hasNext() ? it2.next() : root.createFolder(month || 'khac');
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function isEditor_(me) { return me.role === 'admin' || me.role === 'account' || me.role === 'ketoan'; }
function read_(n) {
  var sh = sheet_(n); if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var h = v[0];
  return v.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    var o = {}; h.forEach(function (k, i) { o[k] = r[i] instanceof Date ? Utilities.formatDate(r[i], 'America/Port-au-Prince', 'yyyy-MM-dd') : r[i]; }); return o;
  });
}
function writeAll_(n, rows) {
  var sh = sheet_(n), h = COLS[n];
  sh.getRange(1, 1, 1, h.length).setValues([h]); // luôn cập nhật tiêu đề khi thêm cột mới
  var old = sh.getLastRow(), wid = Math.max(sh.getLastColumn(), h.length);
  if (!rows.length) { if (old > 1) sh.getRange(2, 1, old - 1, wid).clearContent(); return; }
  var data = rows.map(function (o) { return h.map(function (k) { var x = o[k]; return x == null ? '' : (typeof x === 'object' ? JSON.stringify(x) : safeCell_(x)); }); });
  h.forEach(function (k, i) { if (TEXT_COLS.indexOf(k) >= 0) sh.getRange(2, i + 1, data.length, 1).setNumberFormat('@'); });
  // ghi bản mới trước, chỉ xóa phần dòng thừa sau cùng: lỗi giữa chừng cũng không mất dữ liệu cũ
  sh.getRange(2, 1, data.length, h.length).setValues(data);
  SpreadsheetApp.flush();
  if (old > data.length + 1) sh.getRange(data.length + 2, 1, old - data.length - 1, wid).clearContent();
}
function append_(n, o) {
  var sh = sheet_(n), h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  if (!h.join('')) h = COLS[n];
  sh.appendRow(h.map(function (k) { return o[k] == null ? '' : safeCell_(o[k]); }));
}
function findRow_(n, k, val) {
  var rows = read_(n);
  for (var i = 0; i < rows.length; i++) if (String(rows[i][k]) === String(val)) return { idx: i + 2, obj: rows[i] };
  return null;
}
function updateWhere_(n, k, val, patch) {
  var f = findRow_(n, k, val); if (!f) return false;
  var sh = sheet_(n), h = COLS[n];
  Object.keys(patch).forEach(function (p) { var c = h.indexOf(p); if (c >= 0) { var cell = sh.getRange(f.idx, c + 1); if (TEXT_COLS.indexOf(p) >= 0) cell.setNumberFormat('@'); cell.setValue(safeCell_(patch[p])); } });
  return true;
}
/* đọc 1 lần, sửa nhiều dòng trong bộ nhớ, ghi lại 1 lần — nhanh hơn nhiều so với sửa từng ô */
function patchMany_(n, key, patches, allow) {
  var sh = sheet_(n); if (!sh || sh.getLastRow() < 2) return 0;
  var h = COLS[n], lastCol = Math.max(sh.getLastColumn(), h.length);
  sh.getRange(1, 1, 1, h.length).setValues([h]);
  var rng = sh.getRange(2, 1, sh.getLastRow() - 1, lastCol), v = rng.getValues();
  var ki = h.indexOf(key), cnt = 0, touched = {};
  for (var r = 0; r < v.length; r++) {
    var id = String(v[r][ki]); var p = patches[id]; if (!p) continue;
    if (allow) { var obj = {}; h.forEach(function (k, i) { obj[k] = v[r][i]; }); if (!allow(obj)) continue; }
    Object.keys(p).forEach(function (k) { var c = h.indexOf(k); if (c >= 0) { v[r][c] = safeCell_(p[k]); touched[c] = 1; } });
    cnt++;
  }
  if (!cnt) return 0;
  Object.keys(touched).forEach(function (c) { if (TEXT_COLS.indexOf(h[c]) >= 0) sh.getRange(2, +c + 1, v.length, 1).setNumberFormat('@'); });
  rng.setValues(v);
  return cnt;
}
function monthsOf_(L, A) {
  var s = {}; L.concat(A).forEach(function (r) { if (r.month) s[String(r.month)] = 1; });
  return Object.keys(s).sort();
}
function settings_() {
  var o = {}; read_(SH.SETTINGS).forEach(function (r) { try { o[r.key] = JSON.parse(r.value); } catch (e) { o[r.key] = r.value; } }); return o;
}
function log_(u, a, d) { try { append_(SH.LOG, { time: new Date().toISOString(), user: u, action: a, detail: String(d) }); } catch (e) {} }

/* ===== Đăng nhập 1 lần qua AssetHome (29/12/2026) =====
   Trang của tool gửi phiên đăng nhập trang chủ; máy chủ tự đọc Sheet "Home Web" (cùng tài khoản chủ)
   để biết người đó là ai, có quyền tool này không. Không còn mật khẩu tool nào đi qua trình duyệt. */
var QLTS_HOME_ID = '1pU9gkyYcVsawNL8U0Ck2kvjwCp6wwWr9C7cMMxWSodM';
function qltsUser_(token, app) {
  token = String(token || '');
  if (token.length < 40 || token.length > 120) return null;
  var c = CacheService.getScriptCache(), k = 'qu_' + token, raw = c.get(k), u = null;
  if (raw) u = JSON.parse(raw);
  else {
    var ss = SpreadsheetApp.openById(QLTS_HOME_ID), s = ss.getSheetByName('Sessions').getDataRange().getValues(), name = '';
    for (var i = 1; i < s.length; i++) if (s[i][0] === token && new Date(s[i][3]) > new Date()) { name = String(s[i][1]).toLowerCase(); break; }
    if (!name) return null;
    ss.getSheetByName('Users').getDataRange().getValues().slice(1).forEach(function (r) {
      if (String(r[0]).toLowerCase() === name && !(r[7] === false || String(r[7]).toUpperCase() === 'FALSE')) u = { user: name, name: String(r[3] || name), role: String(r[4]), apps: String(r[5] || '') };
    });
    if (!u) return null;
    c.put(k, JSON.stringify(u), 300);
  }
  return u.role === 'admin' || u.apps === '*' || u.apps.split(',').indexOf(app) >= 0 ? u : null;
}
