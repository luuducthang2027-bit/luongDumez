/**
 * TRẢ LƯƠNG NHÂN CÔNG DUMEZ — Backend Google Apps Script
 * Cách dùng:
 *  1. Tạo Google Sheet mới (vd: "Luong Dumez") → Tiện ích mở rộng → Apps Script
 *  2. Dán toàn bộ file này vào Code.gs → Lưu → chạy hàm setup() 1 lần (cấp quyền)
 *  3. Triển khai → Tùy chọn triển khai mới → Ứng dụng web
 *       Thực thi dưới dạng: Tôi | Người có quyền truy cập: Bất kỳ ai
 *  4. Tạo thêm file HTML tên "index" (Tệp → + → HTML) → dán toàn bộ nội dung index.html vào
 *  5. Triển khai lại → mở URL /exec là dùng được tool (chạy trên script.google.com, không bị cảnh báo)
 * Tài khoản mặc định: admin / admin123  và  account / account123 (kế toán)  — đổi ngay sau khi đăng nhập
 * Quyền: admin | account (kế toán) | chamcong (chỉ điểm danh) | chamcong_t7 (chỉ điểm danh thứ 7–CN, vd pedro/pedro123) | xem
 */

var SH = {
  WORKERS: 'NhanVien',
  LINES: 'BangLuong',
  USERS: 'Users',
  SETTINGS: 'CaiDat',
  LOG: 'NhatKy',
  ATT: 'DiemDanh',
  ATT_WE: 'LamT7CN'
};
var COLS = {
  NhanVien: ['id', 'name', 'aliases', 'group', 'status', 'phone', 'empId', 'rate', 'weekendRate', 'payMethod', 'bank', 'account', 'accountName', 'active', 'note', 'updatedAt'],
  BangLuong: ['id', 'month', 'type', 'workerId', 'name', 'days', 'dayList', 'rate', 'otHours', 'otRate', 'bonus', 'advance', 'deduction', 'gross', 'net',
    'sheetAmount', 'status', 'payMethod', 'bank', 'account', 'accountName', 'txRef', 'paidDate', 'paidBy', 'approvedBy', 'approvedAt', 'receiptId', 'receiptAt', 'receiptBy', 'note', 'updatedAt', 'updatedBy'],
  Users: ['username', 'passHash', 'role', 'fullName', 'active'],
  CaiDat: ['key', 'value'],
  NhatKy: ['time', 'user', 'action', 'detail'],
  DiemDanh: ['id', 'month', 'type', 'workerId', 'name', 'marks', 'otMarks', 'total', 'otTotal', 'updatedAt', 'updatedBy'],
  LamT7CN: ['id', 'month', 'type', 'workerId', 'name', 'marks', 'otMarks', 'total', 'otTotal', 'updatedAt', 'updatedBy']
};

var TEXT_COLS = ['id', 'month', 'phone', 'account', 'empId', 'dayList', 'txRef', 'paidDate', 'passHash', 'workerId', 'username', 'key', 'value', 'approvedAt', 'updatedAt', 'marks', 'otMarks'];

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(COLS).forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, COLS[n].length).setValues([COLS[n]]).setFontWeight('bold').setBackground('#0f3d56').setFontColor('#fff');
      sh.setFrozenRows(1);
    }
  });
  var us = ss.getSheetByName(SH.USERS);
  if (us.getLastRow() < 2) {
    us.appendRow(['admin', sha256_('admin123'), 'admin', 'Quản trị (Phòng QLTS)', true]);
    us.appendRow(['account', sha256_('account123'), 'account', 'Accounting', true]);
    us.appendRow(['pedro', sha256_('pedro123'), 'chamcong_t7', 'Pedro', true]);
  }
  var d = ss.getSheetByName('Sheet1') || ss.getSheetByName('Trang tính1');
  if (d && ss.getSheets().length > 1 && d.getLastRow() === 0) ss.deleteSheet(d);
  return 'OK';
}

/* tạo sheet còn thiếu + đổi tài khoản ketoan cũ -> account/account123 */
function ensure_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SH.USERS)) { setup(); return; }
  Object.keys(COLS).forEach(function (n) {
    if (!ss.getSheetByName(n)) {
      var sh = ss.insertSheet(n);
      sh.getRange(1, 1, 1, COLS[n].length).setValues([COLS[n]]).setFontWeight('bold').setBackground('#0f3d56').setFontColor('#fff');
      sh.setFrozenRows(1);
    }
  });
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('mig_account')) {
    if (findRow_(SH.USERS, 'username', 'ketoan') && !findRow_(SH.USERS, 'username', 'account'))
      updateWhere_(SH.USERS, 'username', 'ketoan', { username: 'account', passHash: sha256_('account123'), role: 'account', fullName: 'Accounting' });
    props.setProperty('mig_account', '1');
  }
  if (!props.getProperty('mig_pedro')) {
    if (!findRow_(SH.USERS, 'username', 'pedro')) append_(SH.USERS, { username: 'pedro', passHash: sha256_('pedro123'), role: 'chamcong_t7', fullName: 'Pedro', active: true });
    props.setProperty('mig_pedro', '1');
  }
}

function sha256_(s) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 0xff).toString(16)).slice(-2); }).join('');
}

function doGet(e) {
  if (e && e.parameter && e.parameter.ping) return json_({ ok: true, app: 'luong-dumez', time: new Date().toISOString() });
  // Phát giao diện web app (file HTML tên "index" trong dự án Apps Script)
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Dumez Workers Payroll')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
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
    var me = auth_(req.user, req.pass);
    if (!me) return ({ ok: false, error: 'AUTH' });
    var a = req.action, d = req.data || {};
    if (a === 'login') return ({ ok: true, role: me.role, fullName: me.fullName });
    if (a === 'load' && (me.role === 'chamcong' || me.role === 'chamcong_t7')) { // chỉ thấy tên nhân công + điểm danh
      var ws = read_(SH.WORKERS).map(function (w) { return { id: w.id, name: w.name, group: w.group, status: w.status, active: w.active, rate: '', weekendRate: '' }; });
      var at = me.role === 'chamcong_t7' ? read_(SH.ATT_WE) : read_(SH.ATT).concat(read_(SH.ATT_WE));
      return ({ ok: true, role: me.role, workers: ws, lines: [], attendance: at, settings: {} });
    }
    if (a === 'load') {
      var out = { ok: true, role: me.role, workers: read_(SH.WORKERS), lines: read_(SH.LINES), attendance: read_(SH.ATT).concat(read_(SH.ATT_WE)), settings: settings_() };
      if (me.role === 'admin') out.users = read_(SH.USERS).map(function (u) { return { username: u.username, role: u.role, fullName: u.fullName, active: u.active }; });
      return (out);
    }
    if (a === 'changePass') {
      updateWhere_(SH.USERS, 'username', me.username, { passHash: d.newHash });
      log_(me.username, 'changePass', '');
      return ({ ok: true });
    }
    if (a === 'pay') { // kế toán + admin: đánh dấu đã chuyển / huỷ
      if (me.role !== 'admin' && me.role !== 'account' && me.role !== 'ketoan') return ({ ok: false, error: 'ROLE' });
      var n = 0;
      (d.items || []).forEach(function (it) {
        var cur = findRow_(SH.LINES, 'id', it.id);
        if (!cur) return;
        if (cur.obj.status === 'DRAFT') return; // chưa duyệt thì không cho trả
        updateWhere_(SH.LINES, 'id', it.id, {
          status: it.status, txRef: it.txRef || '', paidDate: it.paidDate || '', paidBy: it.status === 'PAID' ? me.username : '',
          updatedAt: new Date().toISOString(), updatedBy: me.username
        });
        if (it.payMethod === 'Cash') updateWhere_(SH.LINES, 'id', it.id, { payMethod: 'Cash', bank: '', account: '' });
        n++;
      });
      log_(me.username, 'pay', n + ' dòng');
      return ({ ok: true, updated: n });
    }
    if (a === 'uploadReceipt' || a === 'removeReceipt' || a === 'getReceipt') {
      if (me.role !== 'admin' && me.role !== 'account' && me.role !== 'ketoan') return ({ ok: false, error: 'ROLE' });
      if (a === 'getReceipt') {
        var fb = DriveApp.getFileById(d.fileId).getBlob();
        return ({ ok: true, dataUrl: 'data:' + fb.getContentType() + ';base64,' + Utilities.base64Encode(fb.getBytes()) });
      }
      if (a === 'removeReceipt') {
        if (me.role !== 'admin') return ({ ok: false, error: 'ROLE' });
        (d.ids || []).forEach(function (id) { updateWhere_(SH.LINES, 'id', id, { receiptId: '', receiptAt: '', receiptBy: '' }); });
        log_(me.username, 'removeReceipt', (d.ids || []).join(','));
        return ({ ok: true });
      }
      var m = String(d.dataUrl || '').match(/^data:(image\/[a-z]+);base64,(.+)$/);
      if (!m) return ({ ok: false, error: 'IMG' });
      var month = String((d.ids || [''])[0]).split('|')[0];
      var file = receiptFolder_(month).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], (d.name || 'receipt') + '_' + Date.now() + '.jpg'));
      var at = new Date().toISOString(), n2 = 0;
      (d.ids || []).forEach(function (id) { if (updateWhere_(SH.LINES, 'id', id, { receiptId: file.getId(), receiptAt: at, receiptBy: me.username })) n2++; });
      log_(me.username, 'uploadReceipt', n2 + ' dòng ' + file.getId());
      return ({ ok: true, fileId: file.getId(), at: at, updated: n2 });
    }
    if (a === 'saveAttendance') { // admin + chấm công: thay toàn bộ điểm danh 1 tháng + loại
      if (me.role !== 'admin' && me.role !== 'chamcong' && !(me.role === 'chamcong_t7' && d.type === 'WEEKEND')) return ({ ok: false, error: 'ROLE' });
      var shA = d.type === 'WEEKEND' ? SH.ATT_WE : SH.ATT;
      var allA = read_(shA).filter(function (r) { return !(r.month === d.month && r.type === d.type); });
      writeAll_(shA, allA.concat(d.rows || []));
      log_(me.username, 'saveAttendance', d.month + ' ' + d.type + ' ' + (d.rows || []).length);
      return ({ ok: true });
    }
    if (me.role !== 'admin') return ({ ok: false, error: 'ROLE' });
    if (a === 'saveWorkers') { writeAll_(SH.WORKERS, d.workers || []); log_(me.username, 'saveWorkers', (d.workers || []).length); return ({ ok: true }); }
    if (a === 'saveLines') { // thay toàn bộ dòng của 1 tháng + loại, giữ nguyên dòng đã trả
      var all = read_(SH.LINES);
      var paid = {};
      all.forEach(function (l) { if (l.month === d.month && l.type === d.type && l.status === 'PAID') paid[l.id] = l; });
      var keep = all.filter(function (l) { return !(l.month === d.month && l.type === d.type); });
      var rc = {};
      all.forEach(function (l) { if (l.month === d.month && l.type === d.type && l.receiptId) rc[l.id] = l; });
      var incoming = (d.lines || []).map(function (l) {
        var x = paid[l.id] || l;
        if (!x.receiptId && rc[x.id]) { x.receiptId = rc[x.id].receiptId; x.receiptAt = rc[x.id].receiptAt; x.receiptBy = rc[x.id].receiptBy; }
        return x;
      });
      Object.keys(paid).forEach(function (id) { if (!incoming.some(function (l) { return l.id === id; })) incoming.push(paid[id]); });
      writeAll_(SH.LINES, keep.concat(incoming));
      log_(me.username, 'saveLines', d.month + ' ' + d.type + ' ' + incoming.length);
      return ({ ok: true });
    }
    if (a === 'saveSettings') {
      var rows = Object.keys(d.settings || {}).map(function (k) { return { key: k, value: JSON.stringify(d.settings[k]) }; });
      writeAll_(SH.SETTINGS, rows);
      return ({ ok: true });
    }
    if (a === 'saveUser') {
      var u = d.user || {};
      var ex = findRow_(SH.USERS, 'username', u.username);
      var patch = { username: u.username, role: u.role, fullName: u.fullName || '', active: u.active !== false };
      if (u.passHash) patch.passHash = u.passHash;
      if (ex) updateWhere_(SH.USERS, 'username', u.username, patch);
      else { if (!u.passHash) return ({ ok: false, error: 'PASS' }); append_(SH.USERS, patch); }
      log_(me.username, 'saveUser', u.username);
      return ({ ok: true });
    }
    return ({ ok: false, error: 'ACTION' });
}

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
function auth_(user, pass) {
  var us = read_(SH.USERS);
  for (var i = 0; i < us.length; i++) {
    var u = us[i];
    if (String(u.username).toLowerCase() === String(user || '').toLowerCase() && u.passHash === pass && String(u.active) !== 'false') return u;
  }
  return null;
}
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
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), h.length)).clearContent();
  if (!rows.length) return;
  var data = rows.map(function (o) { return h.map(function (k) { var x = o[k]; return x == null ? '' : (typeof x === 'object' ? JSON.stringify(x) : x); }); });
  h.forEach(function (k, i) { if (TEXT_COLS.indexOf(k) >= 0) sh.getRange(2, i + 1, data.length, 1).setNumberFormat('@'); });
  sh.getRange(2, 1, data.length, h.length).setValues(data);
}
function append_(n, o) { sheet_(n).appendRow(COLS[n].map(function (k) { return o[k] == null ? '' : o[k]; })); }
function findRow_(n, k, val) {
  var rows = read_(n);
  for (var i = 0; i < rows.length; i++) if (String(rows[i][k]) === String(val)) return { idx: i + 2, obj: rows[i] };
  return null;
}
function updateWhere_(n, k, val, patch) {
  var f = findRow_(n, k, val); if (!f) return false;
  var sh = sheet_(n), h = COLS[n];
  Object.keys(patch).forEach(function (p) { var c = h.indexOf(p); if (c >= 0) { var cell = sh.getRange(f.idx, c + 1); if (TEXT_COLS.indexOf(p) >= 0) cell.setNumberFormat('@'); cell.setValue(patch[p]); } });
  return true;
}
function settings_() {
  var o = {}; read_(SH.SETTINGS).forEach(function (r) { try { o[r.key] = JSON.parse(r.value); } catch (e) { o[r.key] = r.value; } }); return o;
}
function log_(u, a, d) { try { append_(SH.LOG, { time: new Date().toISOString(), user: u, action: a, detail: String(d) }); } catch (e) {} }
