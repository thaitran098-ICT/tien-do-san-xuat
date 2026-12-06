/**
 * QUẢN LÝ TIẾN ĐỘ SẢN XUẤT - phần máy chủ (API cho web trên GitHub Pages)
 * Triển khai: Ứng dụng web | Thực thi bằng: Tôi | Quyền truy cập: Bất kỳ ai
 */
const SH = { ORDERS: 'DonHang', USERS: 'TaiKhoan', HISTORY: 'LichSu' };
const DONE = 'Hoàn thành';
const NOT_DONE = 'Chưa hoàn thành';
const MACHINES = ['G1', 'G2', 'Ko5'];
const STAGES = [
  { key: 'Truoc', label: 'Trước in' },
  { key: 'CheBan', label: 'Chế bản' },
  { key: 'In', label: 'In' },
  { key: 'SauIn', label: 'Sau in' }
];
const ROLES = ['Admin', 'ThanhVien', 'Khach'];
const KHAU = ['Trước in', 'Chế bản', 'In - G1', 'In - G2', 'In - Ko5', 'Sau in'];
const USER_COLS = ['TenDangNhap', 'MatKhauHash', 'Salt', 'VaiTro', 'KhauPhuTrach', 'TrangThai', 'NgayDangKy', 'SaiMK', 'KhoaDen'];
const HISTORY_COLS = ['ThoiGian', 'NguoiThucHien', 'SoLenhSX', 'TenBaiIn', 'CongDoan', 'TrangThaiCu', 'TrangThaiMoi'];
const ST = { PENDING: 'Chờ duyệt', ACTIVE: 'Hoạt động', LOCKED: 'Khóa' };
const SESSION_SECONDS = 3600;   // 1 giờ không thao tác thì hết phiên
const MAX_FAILS = 5;
const LOCK_MINUTES = 15;
const MAX_PENDING = 20;

function orderColumns_() {
  const cols = ['STT', 'SoLenhSX', 'SoHD', 'TenKhachHang', 'TenBaiIn', 'YeuCauKyThuat', 'MayIn'];
  STAGES.forEach(s => cols.push(s.key, s.key + '_NguoiBam', s.key + '_ThoiGian'));
  cols.push('NgayGiaoHang');
  MACHINES.forEach(m => cols.push('In_' + m, 'In_' + m + '_NguoiBam', 'In_' + m + '_ThoiGian'));
  cols.push('An');
  return cols;
}

/* ================= MENU TRÊN GOOGLE SHEET ================= */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Quản lý SX')
    .addItem('1. Cài đặt / cập nhật cấu trúc', 'menuCaiDat')
    .addItem('2. Tạo hoặc đặt lại Admin', 'menuTaoAdmin')
    .addSeparator()
    .addItem('Nhập LSX ngay', 'menuNhapLSX')
    .addItem('Bật tự quét 15 phút', 'menuBatTuQuet')
    .addToUi();
}

function menuCaiDat() {
  const ui = SpreadsheetApp.getUi();
  setup_();
  ui.alert('Đã cài đặt xong. Tiếp theo: tạo Admin.');
}

function menuTaoAdmin() {
  const ui = SpreadsheetApp.getUi();
  setup_();
  const n = ui.prompt('Tên đăng nhập Admin', ui.ButtonSet.OK_CANCEL);
  if (n.getSelectedButton() !== ui.Button.OK) return;
  const p = ui.prompt('Mật khẩu (từ 8 ký tự: hoa, thường, số, ký tự đặc biệt)', ui.ButtonSet.OK_CANCEL);
  if (p.getSelectedButton() !== ui.Button.OK) return;
  try {
    createAdmin_(n.getResponseText(), p.getResponseText());
    ui.alert('Đã lưu tài khoản Admin.');
  } catch (err) {
    ui.alert(err.message);
  }
}

function menuNhapLSX() {
  const ui = SpreadsheetApp.getUi();
  const r = importLSXFromFolder();
  ui.alert('Đã nhập ' + r.imported + ' file.' + (r.errors.length ? '\n\nLỗi:\n' + r.errors.join('\n') : ''));
}

function menuBatTuQuet() {
  const ui = SpreadsheetApp.getUi();
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'importLSXFromFolder');
  if (!exists) ScriptApp.newTrigger('importLSXFromFolder').timeBased().everyMinutes(15).create();
  ui.alert(exists ? 'Tự quét đã bật sẵn.' : 'Đã bật tự quét mỗi 15 phút.');
}

/* ================= CÀI ĐẶT ================= */
function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheet_(name, cols) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    sh.setFrozenRows(1);
    return sh;
  }
  const headers = headers_(sh);
  const missing = cols.filter(c => headers.indexOf(c) === -1);
  if (missing.length) {
    const start = headers.filter(String).length ? sh.getLastColumn() + 1 : 1;
    const need = start + missing.length - 1 - sh.getMaxColumns();
    if (need > 0) sh.insertColumnsAfter(sh.getMaxColumns(), need);
    sh.getRange(1, start, 1, missing.length).setValues([missing]);
  }
  return sh;
}

function setup_() {
  const dh = ss_().getSheetByName(SH.ORDERS);
  if (dh) {
    // Chấp nhận tiêu đề cũ "May In"
    const i = headers_(dh).indexOf('May In');
    if (i !== -1) dh.getRange(1, i + 1).setValue('MayIn');
  }
  ensureSheet_(SH.ORDERS, orderColumns_());
  const users = ensureSheet_(SH.USERS, USER_COLS);
  users.getRange(1, 1, users.getMaxRows(), USER_COLS.length).setNumberFormat('@');
  ensureSheet_(SH.HISTORY, HISTORY_COLS);
  secret_();
}

function secret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('SECRET', s);
  }
  return s;
}

/* ================= TIỆN ÍCH ================= */
function fail_(message, code) {
  const e = new Error(message);
  e.userError = true;
  e.code = code || 'ERROR';
  throw e;
}

function headers_(sh) {
  return sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(h => String(h || '').trim());
}

function table_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) fail_('Chưa có tab "' + name + '". IT cần chạy menu Quản lý SX > Cài đặt.');
  const headers = headers_(sh);
  const col = {};
  headers.forEach((h, i) => { if (h && !(h in col)) col[h] = i; });
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, headers.length).getValues() : [];
  return { sh, headers, col, rows };
}

function requireCols_(t, names) {
  const missing = names.filter(n => !(n in t.col));
  if (missing.length) fail_('Sheet thiếu cột: ' + missing.join(', ') + '. IT cần chạy menu Quản lý SX > Cài đặt.');
}

function str_(v) {
  return String(v === null || v === undefined ? '' : v).trim();
}

/** Chặn người dùng chèn công thức vào sheet */
function safe_(v) {
  return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v;
}

function writeCells_(t, rowNumber, obj) {
  Object.keys(obj).forEach(k => {
    if (k in t.col) t.sh.getRange(rowNumber, t.col[k] + 1).setValue(safe_(obj[k]));
  });
}

function appendObject_(t, obj) {
  t.sh.appendRow(t.headers.map(h => (h in obj ? safe_(obj[h]) : '')));
}

function tz_() {
  return Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';
}

function now_() {
  // Ghi dạng năm-tháng-ngày để sheet không đảo ngày với tháng
  return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm');
}

function showDate_(v, pattern) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), pattern || 'dd/MM/yyyy');
  const s = str_(v);
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(.*)$/);
  return m ? m[3] + '/' + m[2] + '/' + m[1] + m[4] : s;
}

/** "yyyy-MM-dd" hoặc "dd/MM/yyyy" -> Date để sheet không đảo ngày/tháng */
function toDate_(v) {
  if (v instanceof Date) return v;
  const s = str_(v);
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], 12);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], 12);
  return s;
}

function isDone_(v) {
  const s = str_(v).toLowerCase();
  return s === 'hoàn thành' || s === 'hoan thanh' || s === 'done' || s === 'xong';
}

/** "G1+G2", "G1, Ko5", "Máy KO 5" ... -> danh sách máy */
function parseMachines_(v) {
  const s = str_(v).toLowerCase();
  const found = [];
  if (/g\s*1(?!\d)/.test(s)) found.push('G1');
  if (/g\s*2(?!\d)/.test(s)) found.push('G2');
  if (/ko\s*5(?!\d)/.test(s)) found.push('Ko5');
  return found;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) fail_('Hệ thống đang bận, thử lại sau vài giây.');
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function history_(who, lsx, title, step, oldValue, newValue) {
  const t = table_(SH.HISTORY);
  appendObject_(t, {
    ThoiGian: now_(), NguoiThucHien: who, SoLenhSX: lsx, TenBaiIn: title,
    CongDoan: step, TrangThaiCu: oldValue, TrangThaiMoi: newValue
  });
}

/* ================= TÀI KHOẢN ================= */
function cleanName_(v) {
  return str_(v).normalize('NFC').replace(/\s+/g, ' ');
}

function nameKey_(v) {
  return cleanName_(v).toLowerCase();
}

function checkName_(name) {
  if (!/^[\p{L}\p{N}][\p{L}\p{N} ._\-]{1,29}$/u.test(name)) {
    fail_('Tên đăng nhập dài 2-30 ký tự, gồm chữ, số, dấu cách, chấm, gạch.');
  }
}

function checkPassword_(p) {
  const ok = typeof p === 'string' && p.length >= 8 && p.length <= 64 &&
    /\p{Lu}/u.test(p) && /\p{Ll}/u.test(p) && /\p{N}/u.test(p) && /[^\p{L}\p{N}\s]/u.test(p);
  if (!ok) fail_('Mật khẩu cần từ 8 ký tự, có chữ hoa, chữ thường, số và ký tự đặc biệt.');
}

function hash_(password, salt) {
  return Utilities.base64Encode(Utilities.computeHmacSha256Signature(salt + ':' + password, secret_(), Utilities.Charset.UTF_8));
}

function newCredential_(password) {
  const salt = Utilities.getUuid();
  return { Salt: salt, MatKhauHash: hash_(password, salt), SaiMK: '0', KhoaDen: '' };
}

function findUser_(name) {
  const t = table_(SH.USERS);
  requireCols_(t, USER_COLS);
  const key = nameKey_(name);
  for (let i = 0; i < t.rows.length; i++) {
    if (key && nameKey_(t.rows[i][t.col.TenDangNhap]) === key) {
      const u = { row: i + 2 };
      USER_COLS.forEach(c => { u[c] = str_(t.rows[i][t.col[c]]); });
      return { t, user: u };
    }
  }
  return { t, user: null };
}

function publicUser_(u) {
  return { name: u.TenDangNhap, role: u.VaiTro, khau: u.KhauPhuTrach };
}

function createAdmin_(rawName, password) {
  const name = cleanName_(rawName);
  checkName_(name);
  checkPassword_(password);
  withLock_(() => {
    const { t, user } = findUser_(name);
    const data = Object.assign(newCredential_(password), { VaiTro: 'Admin', KhauPhuTrach: '', TrangThai: ST.ACTIVE });
    if (user) writeCells_(t, user.row, data);
    else appendObject_(t, Object.assign(data, { TenDangNhap: name, NgayDangKy: now_() }));
  });
}

function register_(req) {
  const name = cleanName_(req.name);
  checkName_(name);
  checkPassword_(req.password);
  return withLock_(() => {
    const { t, user } = findUser_(name);
    if (user) fail_('Tên đăng nhập đã có người dùng.');
    const pending = t.rows.filter(r => str_(r[t.col.TrangThai]) === ST.PENDING).length;
    if (pending >= MAX_PENDING) fail_('Đang có quá nhiều tài khoản chờ duyệt. Hãy báo Admin.');
    appendObject_(t, Object.assign(newCredential_(req.password), {
      TenDangNhap: name, VaiTro: '', KhauPhuTrach: '', TrangThai: ST.PENDING, NgayDangKy: now_()
    }));
    return { ok: true, message: 'Đã đăng ký. Chờ Admin duyệt rồi đăng nhập.' };
  });
}

/** Kiểm tra mật khẩu, đếm số lần sai. Phải gọi bên trong withLock_ */
function verifyPassword_(name, password) {
  const { t, user } = findUser_(name);
  const wrong = 'Sai tên đăng nhập hoặc mật khẩu.';
  if (!user) fail_(wrong);
  const until = Number(user.KhoaDen) || 0;
  if (until > Date.now()) {
    fail_('Nhập sai nhiều lần. Thử lại sau ' + Math.ceil((until - Date.now()) / 60000) + ' phút.');
  }
  if (hash_(String(password || ''), user.Salt) !== user.MatKhauHash) {
    const fails = (Number(user.SaiMK) || 0) + 1;
    const lockNow = fails >= MAX_FAILS;
    writeCells_(t, user.row, {
      SaiMK: String(lockNow ? 0 : fails),
      KhoaDen: lockNow ? String(Date.now() + LOCK_MINUTES * 60000) : ''
    });
    fail_(lockNow ? 'Sai ' + MAX_FAILS + ' lần. Tạm khóa ' + LOCK_MINUTES + ' phút.' : wrong);
  }
  if (user.SaiMK !== '0' || user.KhoaDen) writeCells_(t, user.row, { SaiMK: '0', KhoaDen: '' });
  return { t, user };
}

function login_(req) {
  const user = withLock_(() => verifyPassword_(req.name, req.password).user);
  if (user.TrangThai === ST.PENDING) fail_('Tài khoản đang chờ Admin duyệt.');
  if (user.TrangThai !== ST.ACTIVE) fail_('Tài khoản đã bị khóa.');
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  saveSession_(token, user);
  return Object.assign({ ok: true, token }, ordersPayload_(user));
}

function saveSession_(token, user) {
  CacheService.getScriptCache().put('s_' + token,
    JSON.stringify({ n: user.TenDangNhap, v: user.MatKhauHash.slice(0, 12) }), SESSION_SECONDS);
}

/** Mỗi yêu cầu đều đọc lại tài khoản, nên khóa/đổi quyền có hiệu lực ngay */
function auth_(req) {
  const token = str_(req.token);
  const raw = token && CacheService.getScriptCache().get('s_' + token);
  if (!raw) fail_('Phiên đăng nhập đã hết. Mời đăng nhập lại.', 'AUTH');
  const s = JSON.parse(raw);
  const user = findUser_(s.n).user;
  if (!user || user.TrangThai !== ST.ACTIVE || user.MatKhauHash.slice(0, 12) !== s.v) {
    CacheService.getScriptCache().remove('s_' + token);
    fail_('Phiên đăng nhập không còn hiệu lực.', 'AUTH');
  }
  // Tự làm mới ngầm (active=false) không được tính là thao tác
  if (req.active !== false) saveSession_(token, user);
  return user;
}

function adminOnly_(user) {
  if (user.VaiTro !== 'Admin') fail_('Chỉ Admin được thực hiện.');
}

function logout_(req) {
  CacheService.getScriptCache().remove('s_' + str_(req.token));
  return { ok: true };
}

function changePassword_(req) {
  const me = auth_(req);
  checkPassword_(req.newPassword);
  return withLock_(() => {
    const { t, user } = verifyPassword_(me.TenDangNhap, req.oldPassword);
    const cred = newCredential_(req.newPassword);
    writeCells_(t, user.row, cred);
    saveSession_(str_(req.token), Object.assign(user, cred));
    return { ok: true, message: 'Đã đổi mật khẩu.' };
  });
}

function usersPayload_() {
  const t = table_(SH.USERS);
  const get = (r, c) => str_(r[t.col[c]]);
  return {
    ok: true,
    users: t.rows.filter(r => get(r, 'TenDangNhap')).map(r => ({
      name: get(r, 'TenDangNhap'), role: get(r, 'VaiTro'), khau: get(r, 'KhauPhuTrach'),
      status: get(r, 'TrangThai'), created: showDate_(r[t.col.NgayDangKy], 'dd/MM/yyyy HH:mm')
    }))
  };
}

function listUsers_(req) {
  adminOnly_(auth_(req));
  return usersPayload_();
}

/** op: save (duyệt/sửa quyền) | lock | reject | reset */
function manageUser_(req) {
  const me = auth_(req);
  adminOnly_(me);
  return withLock_(() => {
    const { t, user } = findUser_(req.name);
    if (!user) fail_('Không tìm thấy tài khoản.');
    const self = nameKey_(user.TenDangNhap) === nameKey_(me.TenDangNhap);
    if (self) fail_('Không tự sửa quyền của chính mình. Dùng "Đổi mật khẩu" nếu cần.');
    let note = '';
    if (req.op === 'save') {
      const role = str_(req.role);
      const khau = role === 'ThanhVien' ? str_(req.khau) : '';
      if (ROLES.indexOf(role) === -1) fail_('Hãy chọn vai trò.');
      if (role === 'ThanhVien' && KHAU.indexOf(khau) === -1) fail_('Hãy chọn khâu phụ trách.');
      writeCells_(t, user.row, { VaiTro: role, KhauPhuTrach: khau, TrangThai: ST.ACTIVE, SaiMK: '0', KhoaDen: '' });
      note = role + (khau ? ' - ' + khau : '');
    } else if (req.op === 'lock') {
      writeCells_(t, user.row, { TrangThai: ST.LOCKED });
      note = ST.LOCKED;
    } else if (req.op === 'reject') {
      if (user.TrangThai !== ST.PENDING) fail_('Chỉ từ chối được tài khoản đang chờ duyệt.');
      t.sh.deleteRow(user.row);
      note = 'Từ chối đăng ký';
    } else if (req.op === 'reset') {
      checkPassword_(req.newPassword);
      writeCells_(t, user.row, newCredential_(req.newPassword));
      note = 'Đặt lại mật khẩu';
    } else {
      fail_('Thao tác không hợp lệ.');
    }
    history_(me.TenDangNhap, '', user.TenDangNhap, 'Tài khoản', user.TrangThai, note);
    SpreadsheetApp.flush();
    return usersPayload_();
  });
}

/* ================= LỆNH SẢN XUẤT ================= */
function readOrder_(t, r) {
  const get = k => (k in t.col ? r[t.col[k]] : '');
  const machines = parseMachines_(get('MayIn'));
  // Dữ liệu cũ: chỉ có cột In, chưa tách theo máy
  const legacy = MACHINES.every(m => !str_(get('In_' + m)));
  const step = (stage, machine, prefix, done) => ({
    stage: stage.key, machine,
    label: machine ? 'In ' + machine : stage.label,
    done,
    by: done ? str_(get(prefix + '_NguoiBam')) : '',
    at: done ? showDate_(get(prefix + '_ThoiGian'), 'dd/MM HH:mm') : ''
  });
  const steps = [];
  STAGES.forEach(s => {
    if (s.key === 'In' && machines.length) {
      machines.forEach(m => {
        if (legacy && isDone_(get('In'))) steps.push(step(s, m, 'In', true));
        else steps.push(step(s, m, 'In_' + m, isDone_(get('In_' + m))));
      });
    } else {
      steps.push(step(s, '', s.key, isDone_(get(s.key))));
    }
  });
  return {
    lsx: str_(get('SoLenhSX')), contract: str_(get('SoHD')), customer: str_(get('TenKhachHang')),
    title: str_(get('TenBaiIn')), spec: str_(get('YeuCauKyThuat')),
    machines, machineText: machines.length ? machines.join(' + ') : str_(get('MayIn')),
    due: showDate_(get('NgayGiaoHang')),
    hidden: !!str_(get('An')),
    steps,
    done: steps.every(s => s.done)
  };
}

/** Trả về 'done' (được bấm Hoàn thành), 'undo' (được Hủy) hoặc '' kèm lý do */
function actionFor_(user, order, s) {
  const mine = user.VaiTro === 'Admin' || (user.VaiTro === 'ThanhVien' &&
    (s.stage === 'In' ? user.KhauPhuTrach === 'In - ' + s.machine
      : user.KhauPhuTrach === STAGES.filter(x => x.key === s.stage)[0].label));
  if (!mine) return { can: '', why: '', mine: false };
  if (s.stage === 'In' && !s.machine) return { can: '', why: 'Chưa gán máy in G1, G2 hoặc Ko5', mine: true };
  const idx = STAGES.findIndex(x => x.key === s.stage);
  const indexOf = x => STAGES.findIndex(y => y.key === x.stage);
  if (!s.done) {
    const before = order.steps.filter(x => indexOf(x) < idx && !x.done)[0];
    return before ? { can: '', why: 'Chờ ' + before.label, mine: true } : { can: 'done', why: '', mine: true };
  }
  const after = order.steps.filter(x => indexOf(x) > idx && x.done)[0];
  return after ? { can: '', why: after.label + ' đã xong nên không hủy được', mine: true } : { can: 'undo', why: '', mine: true };
}

function canSee_(user, order) {
  if (user.VaiTro === 'Admin') return true;
  if (order.hidden) return false;
  if (user.VaiTro === 'Khach') return true;
  if (user.VaiTro !== 'ThanhVien' || KHAU.indexOf(user.KhauPhuTrach) === -1) return false;
  const m = user.KhauPhuTrach.match(/^In - (.+)$/);
  return m ? order.machines.indexOf(m[1]) !== -1 : true;
}

function ordersPayload_(user) {
  const t = table_(SH.ORDERS);
  requireCols_(t, orderColumns_());
  const orders = t.rows.map(r => readOrder_(t, r))
    .filter(o => o.lsx && canSee_(user, o));
  orders.forEach(o => o.steps.forEach(s => Object.assign(s, actionFor_(user, o, s))));
  return { ok: true, user: publicUser_(user), orders };
}

function getOrders_(req) {
  return ordersPayload_(auth_(req));
}

/** Tìm lệnh theo Số LSX (không theo số dòng, nên sắp xếp/xóa dòng trên sheet vẫn đúng) */
function findOrder_(lsx) {
  const t = table_(SH.ORDERS);
  requireCols_(t, orderColumns_());
  const key = str_(lsx);
  const hits = [];
  t.rows.forEach((r, i) => { if (key && str_(r[t.col.SoLenhSX]) === key) hits.push(i); });
  if (!hits.length) fail_('Không tìm thấy lệnh ' + key + '. Hãy tải lại.');
  if (hits.length > 1) fail_('Số lệnh ' + key + ' bị trùng trên sheet. Báo IT kiểm tra.');
  return { t, row: hits[0] + 2, order: readOrder_(t, t.rows[hits[0]]) };
}

function setStep_(req) {
  const user = auth_(req);
  return withLock_(() => {
    const { t, row, order } = findOrder_(req.lsx);
    if (!canSee_(user, order)) fail_('Bạn không có quyền với lệnh này.');
    const s = order.steps.filter(x => x.stage === req.stage && x.machine === str_(req.machine))[0];
    if (!s) fail_('Công đoạn không còn tồn tại. Hãy tải lại.');
    const wantDone = req.done === true;
    if (s.done === wantDone) return ordersPayload_(user); // người khác đã bấm trước
    const a = actionFor_(user, order, s);
    if (a.can !== (wantDone ? 'done' : 'undo')) fail_(a.why || 'Bạn không phụ trách công đoạn này.');

    const stamp = (prefix, done) => ({
      [prefix]: done ? DONE : NOT_DONE,
      [prefix + '_NguoiBam']: done ? user.TenDangNhap : '',
      [prefix + '_ThoiGian']: done ? now_() : ''
    });
    let cells;
    if (s.stage === 'In') {
      cells = stamp('In_' + s.machine, wantDone);
      const others = order.steps.filter(x => x.stage === 'In' && x.machine !== s.machine);
      others.forEach(x => {
        cells['In_' + x.machine] = x.done ? DONE : NOT_DONE;
        // Giữ người bấm và thời gian của dữ liệu cũ khi tách theo máy
        if (x.done) {
          cells['In_' + x.machine + '_NguoiBam'] = x.by;
          const cur = t.rows[row - 2];
          const own = cur[t.col['In_' + x.machine + '_ThoiGian']];
          cells['In_' + x.machine + '_ThoiGian'] = own || cur[t.col.In_ThoiGian];
        }
      });
      Object.assign(cells, stamp('In', wantDone && others.every(x => x.done)));
    } else {
      cells = stamp(s.stage, wantDone);
    }
    writeCells_(t, row, cells);
    history_(user.TenDangNhap, order.lsx, order.title, s.label,
      s.done ? DONE : NOT_DONE, wantDone ? DONE : NOT_DONE);
    SpreadsheetApp.flush();
    return ordersPayload_(user);
  });
}

function nextStt_(t) {
  return t.rows.reduce((max, r) => Math.max(max, Number(r[t.col.STT]) || 0), 0) + 1;
}

function createOrder_(req) {
  const user = auth_(req);
  adminOnly_(user);
  const d = req.order || {};
  const lsx = str_(d.lsx);
  const title = str_(d.title);
  if (!lsx || !title) fail_('Cần nhập Số lệnh SX và Tên bài in.');
  const machines = (Array.isArray(d.machines) ? d.machines : []).filter(m => MACHINES.indexOf(m) !== -1);
  if (!machines.length) fail_('Hãy chọn ít nhất một máy in.');
  return withLock_(() => {
    const t = table_(SH.ORDERS);
    requireCols_(t, orderColumns_());
    if (t.rows.some(r => str_(r[t.col.SoLenhSX]) === lsx)) fail_('Số lệnh ' + lsx + ' đã tồn tại.');
    const row = {
      STT: nextStt_(t), SoLenhSX: lsx, SoHD: str_(d.contract), TenKhachHang: str_(d.customer),
      TenBaiIn: title, YeuCauKyThuat: str_(d.spec), MayIn: machines.join(' + '), NgayGiaoHang: toDate_(d.due)
    };
    STAGES.forEach(s => { row[s.key] = NOT_DONE; });
    machines.forEach(m => { row['In_' + m] = NOT_DONE; });
    appendObject_(t, row);
    history_(user.TenDangNhap, lsx, title, 'Lệnh SX', '', 'Tạo lệnh');
    SpreadsheetApp.flush();
    return ordersPayload_(user);
  });
}

function setHidden_(req) {
  const user = auth_(req);
  adminOnly_(user);
  return withLock_(() => {
    const { t, row, order } = findOrder_(req.lsx);
    const hide = req.hidden === true;
    writeCells_(t, row, { An: hide ? 'x' : '' });
    history_(user.TenDangNhap, order.lsx, order.title, 'Lệnh SX', '', hide ? 'Ẩn trên web' : 'Bỏ ẩn');
    SpreadsheetApp.flush();
    return ordersPayload_(user);
  });
}

function importNow_(req) {
  const user = auth_(req);
  adminOnly_(user);
  const summary = importLSXFromFolder();
  return Object.assign(ordersPayload_(user), { summary });
}

function getHistory_(req) {
  adminOnly_(auth_(req));
  const t = table_(SH.HISTORY);
  const get = (r, c) => (c in t.col ? r[t.col[c]] : '');
  const logs = t.rows.slice(-200).reverse().map(r => ({
    time: showDate_(get(r, 'ThoiGian'), 'dd/MM/yyyy HH:mm'),
    who: str_(get(r, 'NguoiThucHien')), lsx: str_(get(r, 'SoLenhSX')), title: str_(get(r, 'TenBaiIn')),
    step: str_(get(r, 'CongDoan')), from: str_(get(r, 'TrangThaiCu')), to: str_(get(r, 'TrangThaiMoi'))
  }));
  return { ok: true, logs };
}

/* ================= CỔNG API ================= */
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, service: 'tien-do-san-xuat' });
}

function doPost(e) {
  const actions = {
    register: register_, login: login_, logout: logout_, changePassword: changePassword_,
    getOrders: getOrders_, setStep: setStep_, createOrder: createOrder_, setHidden: setHidden_,
    importNow: importNow_, getHistory: getHistory_, listUsers: listUsers_, manageUser: manageUser_
  };
  try {
    const req = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(actions, req.action)) fail_('Yêu cầu không hợp lệ.');
    return json_(actions[req.action](req));
  } catch (err) {
    if (err.userError) return json_({ ok: false, code: err.code, message: err.message });
    console.error(err && err.stack ? err.stack : err);
    return json_({ ok: false, code: 'SERVER', message: 'Lỗi máy chủ. IT xem mục "Lần thực thi" trong Apps Script.' });
  }
}
