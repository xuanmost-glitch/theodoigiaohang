/**
 * ONDIA DIGITAL – THEO DÕI GIAO HÀNG (Google Apps Script Web App)
 * ---------------------------------------------------------------
 * Cơ sở dữ liệu: Google Sheet (xem SHEET_ID bên dưới)
 *   - GiaoHang : mỗi dòng = 1 hàng hoá NVGH trong 1 hoá đơn
 *                Nguon = "T11" (dữ liệu cố định tháng 11, không bao giờ bị sửa)
 *                Nguon = "KV"  (đồng bộ liên tục từ KiotViet, từ 01/12/2026)
 *   - NhanSu   : gán mã hàng NVGH -> tên nhân viên giao hàng
 *   - CauHinh  : cấu hình không bí mật
 *   - NhatKy   : nhật ký đồng bộ / thao tác
 * Bí mật (Client ID/Secret KiotViet, PIN quản trị) lưu trong Script Properties.
 */

var SHEET_ID = '1Iv4Yk5yn48HGF8MJEP6YPd4g194CB04erBTrml7fUaA';
var TZ = 'Asia/Ho_Chi_Minh';
var KV_TOKEN_URL = 'https://id.kiotviet.vn/connect/token';
var KV_API = 'https://public.kiotapi.com';

var SH_DATA = 'GiaoHang', SH_STAFF = 'NhanSu', SH_CFG = 'CauHinh', SH_LOG = 'NhatKy';
var H_DATA = ['Key', 'Nguon', 'MaHD', 'ThoiGian', 'ChiNhanh', 'MaHang', 'TenHang', 'SoLuong', 'TrangThai', 'CapNhat'];
var H_STAFF = ['MaHang', 'TenHang', 'TenNhanVien', 'DangHoatDong', 'GhiChu'];
var H_CFG = ['Khoa', 'GiaTri', 'MoTa'];
var H_LOG = ['ThoiGian', 'Loai', 'NoiDung'];

var DEFAULT_CFG = [
  ['KV_START', '2026-12-01', 'Ngày bắt đầu lấy dữ liệu KiotViet (yyyy-MM-dd). Dữ liệu trước ngày này chỉ lấy từ file tháng 11.'],
  ['NVGH_PREFIX', 'NVGH', 'Hàng hoá có tên bắt đầu bằng chữ này được coi là nhân viên giao hàng.'],
  ['COUNT_STATUS', 'Hoàn thành', 'Trạng thái hoá đơn được tính là đã giao. Nhiều trạng thái cách nhau dấu phẩy.'],
  ['SYNC_MINUTES', '5', 'Chu kỳ tự động đồng bộ KiotViet (phút): 1, 5, 10, 15 hoặc 30.']
];

/* ============================== WEB ============================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Ondia Digital – Theo dõi giao hàng')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============================ DATABASE =========================== */

function ss_() {
  try { return SpreadsheetApp.openById(SHEET_ID); }
  catch (e) {
    var a = SpreadsheetApp.getActiveSpreadsheet();
    if (a) return a;
    throw new Error('Không mở được Google Sheet cơ sở dữ liệu. Kiểm tra SHEET_ID và quyền truy cập. ' + e.message);
  }
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#0b1f3a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Tạo sheet + cấu hình mặc định nếu chưa có. Có thể chạy tay từ editor. */
function setupDatabase() {
  var ss = ss_();
  var data = ensureSheet_(ss, SH_DATA, H_DATA);
  data.getRange('A:A').setNumberFormat('@');
  data.getRange('C:D').setNumberFormat('@');
  data.getRange('F:G').setNumberFormat('@');
  ensureSheet_(ss, SH_STAFF, H_STAFF).getRange('A:C').setNumberFormat('@');
  var cfg = ensureSheet_(ss, SH_CFG, H_CFG);
  cfg.getRange('A:B').setNumberFormat('@');
  var have = {};
  if (cfg.getLastRow() > 1) cfg.getRange(2, 1, cfg.getLastRow() - 1, 1).getValues().forEach(function (r) { have[r[0]] = 1; });
  DEFAULT_CFG.forEach(function (r) { if (!have[r[0]]) cfg.appendRow(r); });
  ensureSheet_(ss, SH_LOG, H_LOG);
  var blank = ss.getSheetByName('Sheet1') || ss.getSheetByName('Trang tính 1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  return 'OK';
}

function ready_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('DB_READY') !== '1') {
    setupDatabase();
    loadT11Seed_();
    props.setProperty('DB_READY', '1');
  }
}

function getCfg_() {
  var sh = ss_().getSheetByName(SH_CFG), out = {};
  DEFAULT_CFG.forEach(function (r) { out[r[0]] = r[1]; });
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) out[r[0]] = String(r[1]); });
  }
  return out;
}

function setCfg_(key, value) {
  var sh = ss_().getSheetByName(SH_CFG);
  var last = sh.getLastRow();
  if (last > 1) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) if (keys[i][0] === key) { sh.getRange(i + 2, 2).setValue(String(value)); return; }
  }
  sh.appendRow([key, String(value), '']);
}

function log_(type, msg) {
  try { ss_().getSheetByName(SH_LOG).appendRow([now_(), type, String(msg).slice(0, 500)]); } catch (e) {}
}

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

/* ============================= BẢO MẬT =========================== */

function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'ondia|' + s));
}

function requireAdmin_(pin) {
  var h = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!h) return; // chưa đặt PIN -> cho phép (giao diện nhắc đặt PIN)
  if (!pin || hash_(pin) !== h) throw new Error('Sai mã PIN quản trị.');
}

function setAdminPin(oldPin, newPin) {
  if (!newPin || String(newPin).length < 4) throw new Error('PIN tối thiểu 4 ký tự.');
  requireAdmin_(oldPin);
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', hash_(String(newPin)));
  log_('PIN', 'Đã đổi PIN quản trị');
  return true;
}

function checkPin(pin) {
  requireAdmin_(pin);
  return true;
}

/* ============================ BOOTSTRAP ========================== */

function getBootstrap() {
  ready_();
  var p = PropertiesService.getScriptProperties();
  var cfg = getCfg_();
  return {
    cfg: cfg,
    hasPin: !!p.getProperty('ADMIN_PIN'),
    kvConfigured: !!(kvCred_('retailer') && kvCred_('clientId') && kvCred_('clientSecret')),
    kvRetailer: kvCred_('retailer'),
    lastSync: p.getProperty('LAST_SYNC') || '',
    lastSyncMsg: p.getProperty('LAST_SYNC_MSG') || '',
    syncDoneTo: p.getProperty('SYNC_DONE_TO') || '',
    triggerOn: hasTrigger_(),
    t11Rows: countSource_('T11'),
    staff: readStaff_(),
    sheetUrl: ss_().getUrl(),
    now: now_()
  };
}

/* ============================= NHÂN SỰ =========================== */

function stripPrefix_(name, prefix) {
  var n = String(name || '').trim();
  var re = new RegExp('^' + String(prefix).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '[\\s\\-_:.]*', 'i');
  return n.replace(re, '').trim() || n;
}

function readStaff_() {
  var sh = ss_().getSheetByName(SH_STAFF);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().map(function (r) {
    return { code: String(r[0]), product: String(r[1]), name: String(r[2]), active: r[3] === '' ? true : (r[3] === true || String(r[3]).toUpperCase() === 'TRUE'), note: String(r[4] || '') };
  }).filter(function (s) { return s.code; });
}

/** Ghi danh sách nhân sự (thay toàn bộ). */
function saveStaff(pin, list) {
  requireAdmin_(pin);
  var sh = ss_().getSheetByName(SH_STAFF);
  var seen = {}, rows = [];
  (list || []).forEach(function (s) {
    var code = String(s.code || '').trim();
    if (!code || seen[code]) return;
    seen[code] = 1;
    rows.push([code, String(s.product || ''), String(s.name || '').trim(), s.active !== false, String(s.note || '')]);
  });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 5).setValues(rows);
  log_('NHANSU', 'Lưu ' + rows.length + ' nhân sự');
  return readStaff_();
}

/** Thêm các mã NVGH mới phát hiện (chưa có trong NhanSu). */
function discoverStaff_(items) {
  var cfg = getCfg_();
  var sh = ss_().getSheetByName(SH_STAFF);
  var have = {};
  readStaff_().forEach(function (s) { have[s.code] = 1; });
  var add = [];
  items.forEach(function (it) {
    if (!it.code || have[it.code]) return;
    have[it.code] = 1;
    add.push([it.code, it.product, stripPrefix_(it.product, cfg.NVGH_PREFIX), true, 'Tự phát hiện ' + now_()]);
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 5).setValues(add);
  return add.length;
}

/* ============================= CẤU HÌNH ========================== */

function saveSettings(pin, s) {
  requireAdmin_(pin);
  if (s.NVGH_PREFIX !== undefined) {
    var pf = String(s.NVGH_PREFIX).trim();
    if (!pf) throw new Error('Tiền tố NVGH không được để trống.');
    setCfg_('NVGH_PREFIX', pf);
  }
  if (s.COUNT_STATUS !== undefined) setCfg_('COUNT_STATUS', String(s.COUNT_STATUS).trim() || 'Hoàn thành');
  if (s.KV_START !== undefined) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(s.KV_START)) throw new Error('Ngày bắt đầu KiotViet phải dạng yyyy-MM-dd.');
    setCfg_('KV_START', s.KV_START);
  }
  if (s.SYNC_MINUTES !== undefined) {
    if ([1, 5, 10, 15, 30].indexOf(Number(s.SYNC_MINUTES)) < 0) throw new Error('Chu kỳ phải là 1, 5, 10, 15 hoặc 30 phút.');
    setCfg_('SYNC_MINUTES', String(s.SYNC_MINUTES));
    if (hasTrigger_()) installTrigger(pin);
  }
  log_('CAUHINH', 'Cập nhật cấu hình');
  return getCfg_();
}

function saveKvCredentials(pin, c) {
  requireAdmin_(pin);
  var p = PropertiesService.getScriptProperties();
  if (c.retailer) p.setProperty('KV_RETAILER', String(c.retailer).trim());
  if (c.clientId) p.setProperty('KV_CLIENT_ID', String(c.clientId).trim());
  if (c.clientSecret) p.setProperty('KV_CLIENT_SECRET', String(c.clientSecret).trim());
  CacheService.getScriptCache().remove('KV_TOKEN');
  log_('KV', 'Cập nhật thông tin kết nối KiotViet');
  return true;
}

/** Kiểm tra kết nối KiotViet (lấy token + gọi thử 1 hoá đơn). */
function testKiotViet(pin) {
  requireAdmin_(pin);
  CacheService.getScriptCache().remove('KV_TOKEN');
  var res = kvGet_('/invoices', { pageSize: 1, currentItem: 0 });
  return 'Kết nối thành công. Tổng số hoá đơn trên KiotViet: ' + (res.total !== undefined ? res.total : '?');
}

/* =========================== NHẬP THÁNG 11 ======================= */

function countSource_(src) {
  var sh = ss_().getSheetByName(SH_DATA);
  if (!sh || sh.getLastRow() < 2) return 0;
  var n = 0;
  sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { if (r[0] === src) n++; });
  return n;
}

/**
 * Nhập dữ liệu tháng 11 (cố định). Chỉ cho nhập khi chưa có dữ liệu T11.
 * rows: [{mahd, thoigian('yyyy-MM-dd HH:mm:ss'), chinhanh, mahang, tenhang, soluong, trangthai}]
 */
function importT11(pin, rows) {
  requireAdmin_(pin);
  ready_();
  return importT11Rows_(rows);
}

/** Nạp dữ liệu tháng 11 có sẵn trong T11Seed.gs (tự chạy ở lần đầu, chỉ khi chưa có dòng T11). */
function loadT11Seed_() {
  if (typeof T11_SEED === 'undefined' || countSource_('T11') > 0) return 0;
  var rows = T11_SEED.map(function (a) {
    return { mahd: a[0], thoigian: a[1], chinhanh: a[2], mahang: a[3], tenhang: a[4], soluong: a[5], trangthai: a[6] };
  });
  return importT11Rows_(rows).imported;
}

function importT11Rows_(rows) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (countSource_('T11') > 0) throw new Error('Dữ liệu tháng 11 đã được nhập và bị khoá (cố định, không đổi). Muốn nhập lại phải xoá các dòng Nguon=T11 trong sheet GiaoHang.');
    var cfg = getCfg_();
    var seen = {}, out = [], disc = [], skipped = 0;
    (rows || []).forEach(function (r) {
      var name = String(r.tenhang || '').trim();
      if (name.toUpperCase().indexOf(String(cfg.NVGH_PREFIX).toUpperCase()) !== 0) return;
      var code = String(r.mahang || name).trim(), hd = String(r.mahd || '').trim();
      var tg = String(r.thoigian || '').slice(0, 19);
      if (!hd || !/^\d{4}-\d{2}-\d{2}/.test(tg)) { skipped++; return; }
      if (tg.slice(0, 7) !== '2026-11') { skipped++; return; }
      var key = 'T11|' + hd + '|' + code;
      if (seen[key]) return;
      seen[key] = 1;
      out.push([key, 'T11', hd, tg, String(r.chinhanh || ''), code, name, Number(r.soluong) || 1, String(r.trangthai || 'Hoàn thành'), now_()]);
      disc.push({ code: code, product: name });
    });
    if (!out.length) throw new Error('Không tìm thấy dòng hàng hoá NVGH hợp lệ (tháng 11) trong file.');
    var sh = ss_().getSheetByName(SH_DATA);
    sh.getRange(sh.getLastRow() + 1, 1, out.length, H_DATA.length).setValues(out);
    var added = discoverStaff_(disc);
    log_('T11', 'Nhập ' + out.length + ' dòng NVGH tháng 11, bỏ qua ' + skipped + ', mã mới ' + added);
    return { imported: out.length, skipped: skipped, newStaff: added };
  } finally { lock.releaseLock(); }
}

/* ============================ THỐNG KÊ =========================== */

function readData_() {
  var sh = ss_().getSheetByName(SH_DATA);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, H_DATA.length).getValues().map(function (r) {
    return { key: String(r[0]), src: r[1], hd: String(r[2]), time: String(r[3]), branch: String(r[4]), code: String(r[5]), product: String(r[6]), qty: r[7], status: String(r[8]) };
  });
}

function staffMap_() {
  var cfg = getCfg_(), m = {};
  readStaff_().forEach(function (s) { m[s.code] = s; });
  return { map: m, prefix: cfg.NVGH_PREFIX };
}

function displayName_(row, sm) {
  var s = sm.map[row.code];
  if (s && s.name) return s.name;
  return stripPrefix_(row.product, sm.prefix);
}

/**
 * q: {from:'yyyy-MM-dd', to:'yyyy-MM-dd', branch:'' }
 * Trả về thống kê theo nhân viên, theo ngày, theo chi nhánh.
 */
function getStats(q) {
  ready_();
  q = q || {};
  var cfg = getCfg_();
  var counted = String(cfg.COUNT_STATUS).split(',').map(function (x) { return x.trim().toLowerCase(); }).filter(String);
  var sm = staffMap_();
  var rows = readData_();
  var branches = {}, byStaff = {}, byDay = {}, totalInv = {}, cancelled = {}, other = {};
  rows.forEach(function (r) {
    var day = r.time.slice(0, 10);
    if (q.from && day < q.from) return;
    if (q.to && day > q.to) return;
    branches[r.branch] = 1;
    if (q.branch && r.branch !== q.branch) return;
    var st = r.status.toLowerCase();
    if (counted.indexOf(st) < 0) {
      if (st.indexOf('hủy') >= 0 || st.indexOf('huỷ') >= 0) cancelled[r.hd] = 1; else other[r.hd] = 1;
      return;
    }
    var name = displayName_(r, sm);
    var o = byStaff[name] || (byStaff[name] = { name: name, orders: {}, days: {}, branches: {}, codes: {} });
    if (o.orders[r.hd]) return; // 1 đơn chỉ tính 1 lần cho mỗi nhân viên
    o.orders[r.hd] = 1;
    o.codes[r.code] = 1;
    o.days[day] = 1;
    o.branches[r.branch] = (o.branches[r.branch] || 0) + 1;
    byDay[day] = byDay[day] || {};
    byDay[day][name] = (byDay[day][name] || 0) + 1;
    totalInv[r.hd] = 1;
  });
  var staff = Object.keys(byStaff).map(function (k) {
    var o = byStaff[k];
    return { name: o.name, count: Object.keys(o.orders).length, activeDays: Object.keys(o.days).length, branches: o.branches, codes: Object.keys(o.codes) };
  }).sort(function (a, b) { return b.count - a.count || a.name.localeCompare(b.name); });
  var daily = Object.keys(byDay).sort().map(function (d) {
    var t = 0; Object.keys(byDay[d]).forEach(function (n) { t += byDay[d][n]; });
    return { day: d, total: t, byStaff: byDay[d] };
  });
  var totalDeliveries = 0; staff.forEach(function (s) { totalDeliveries += s.count; });
  return {
    staff: staff, daily: daily, branches: Object.keys(branches).sort(),
    totalOrders: Object.keys(totalInv).length, totalDeliveries: totalDeliveries,
    cancelled: Object.keys(cancelled).length, other: Object.keys(other).length,
    lastSync: PropertiesService.getScriptProperties().getProperty('LAST_SYNC') || '', serverTime: now_()
  };
}

/** Chi tiết các đơn của 1 nhân viên (hoặc tất cả) trong kỳ. */
function getDetail(q) {
  ready_();
  q = q || {};
  var cfg = getCfg_();
  var counted = String(cfg.COUNT_STATUS).split(',').map(function (x) { return x.trim().toLowerCase(); }).filter(String);
  var sm = staffMap_(), out = [], seen = {};
  readData_().forEach(function (r) {
    var day = r.time.slice(0, 10);
    if (q.from && day < q.from) return;
    if (q.to && day > q.to) return;
    if (q.branch && r.branch !== q.branch) return;
    var name = displayName_(r, sm);
    if (q.staff && name !== q.staff) return;
    var dk = r.hd + '|' + name;
    if (seen[dk]) return; // nhiều mã cùng 1 tên trên cùng 1 đơn chỉ hiện 1 dòng
    seen[dk] = 1;
    out.push({ time: r.time, hd: r.hd, staff: name, branch: r.branch, status: r.status, src: r.src, counted: counted.indexOf(r.status.toLowerCase()) >= 0 });
  });
  out.sort(function (a, b) { return a.time < b.time ? 1 : -1; });
  return out.slice(0, 3000);
}

/* ============================ KIOTVIET =========================== */

/** Thông tin KiotViet: ưu tiên giá trị nhập trong giao diện (Script Properties), nếu trống dùng Config.gs. */
function kvCred_(name) {
  var map = { retailer: 'KV_RETAILER', clientId: 'KV_CLIENT_ID', clientSecret: 'KV_CLIENT_SECRET' };
  var v = PropertiesService.getScriptProperties().getProperty(map[name]);
  if (!v && typeof KV_CONFIG !== 'undefined' && KV_CONFIG[name]) v = KV_CONFIG[name];
  return v ? String(v).trim() : '';
}

function kvToken_() {
  var cache = CacheService.getScriptCache();
  var t = cache.get('KV_TOKEN');
  if (t) return t;
  var p = PropertiesService.getScriptProperties();
  var id = kvCred_('clientId'), sec = kvCred_('clientSecret');
  if (!id || !sec || !kvCred_('retailer')) throw new Error('Chưa cấu hình kết nối KiotViet (Cài đặt > KiotViet).');
  var res = UrlFetchApp.fetch(KV_TOKEN_URL, {
    method: 'post', muteHttpExceptions: true,
    payload: { scopes: 'PublicApi.Access', grant_type: 'client_credentials', client_id: id, client_secret: sec }
  });
  if (res.getResponseCode() !== 200) throw new Error('Lấy token KiotViet thất bại (' + res.getResponseCode() + '): ' + res.getContentText().slice(0, 200));
  var j = JSON.parse(res.getContentText());
  cache.put('KV_TOKEN', j.access_token, 3000); // cache 50 phút
  return j.access_token;
}

function kvGet_(path, params) {
  var p = PropertiesService.getScriptProperties();
  var qs = Object.keys(params || {}).map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]); }).join('&');
  var url = KV_API + path + (qs ? '?' + qs : '');
  for (var attempt = 0; attempt < 4; attempt++) {
    var res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      headers: { Retailer: kvCred_('retailer'), Authorization: 'Bearer ' + kvToken_() }
    });
    var code = res.getResponseCode();
    if (code === 200) return JSON.parse(res.getContentText());
    if (code === 401) { CacheService.getScriptCache().remove('KV_TOKEN'); continue; }
    if (code === 429 || code >= 500) { Utilities.sleep(1500 * (attempt + 1)); continue; }
    throw new Error('KiotViet trả lỗi ' + code + ': ' + res.getContentText().slice(0, 200));
  }
  throw new Error('Không gọi được KiotViet sau nhiều lần thử.');
}

var KV_STATUS = { 1: 'Hoàn thành', 2: 'Đã hủy', 3: 'Đang xử lý', 4: 'Không giao được', 5: 'Không giao được' };

function isoLocal_(d) { return Utilities.formatDate(d, TZ, "yyyy-MM-dd'T'HH:mm:ss"); }

/** Lấy hoá đơn trong [from, to] -> mảng dòng NVGH. */
function fetchInvoiceLines_(from, to, prefix) {
  var lines = [], cur = 0, total = 1;
  while (cur < total) {
    var j = kvGet_('/invoices', { pageSize: 100, currentItem: cur, fromPurchaseDate: isoLocal_(from), toPurchaseDate: isoLocal_(to), orderBy: 'createdDate' });
    total = Number(j.total) || 0;
    var data = j.data || [];
    if (!data.length) break;
    data.forEach(function (inv) {
      var status = inv.statusValue || KV_STATUS[inv.status] || String(inv.status || '');
      var tg = String(inv.purchaseDate || '').replace('T', ' ').slice(0, 19);
      (inv.invoiceDetails || []).forEach(function (d) {
        var pn = String(d.productName || '').trim().replace(/[\s.]+$/, ''); // KiotViet có thể thêm dấu "." cuối tên
        if (pn.toUpperCase().indexOf(prefix.toUpperCase()) !== 0) return;
        lines.push({ hd: String(inv.code), time: tg, branch: String(inv.branchName || ''), code: String(d.productCode || pn), product: pn, qty: Number(d.quantity) || 1, status: status });
      });
    });
    cur += data.length;
  }
  return lines;
}

function upsertKv_(lines) {
  var sh = ss_().getSheetByName(SH_DATA);
  var last = sh.getLastRow();
  var idx = {}, vals = [];
  if (last > 1) {
    vals = sh.getRange(2, 1, last - 1, H_DATA.length).getValues();
    vals.forEach(function (r, i) { if (r[1] === 'KV') idx[r[0]] = i; });
  }
  var add = [], upd = 0, seen = {};
  lines.forEach(function (l) {
    var key = 'KV|' + l.hd + '|' + l.code;
    if (seen[key]) return; seen[key] = 1;
    var row = [key, 'KV', l.hd, l.time, l.branch, l.code, l.product, l.qty, l.status, now_()];
    if (key in idx) {
      var o = vals[idx[key]];
      if (String(o[3]) !== l.time || String(o[4]) !== l.branch || String(o[8]) !== l.status || String(o[6]) !== l.product) {
        sh.getRange(idx[key] + 2, 1, 1, H_DATA.length).setValues([row]);
        upd++;
      }
    } else add.push(row);
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, H_DATA.length).setValues(add);
  discoverStaff_(lines.map(function (l) { return { code: l.code, product: l.product }; }));
  return { added: add.length, updated: upd };
}

/**
 * Đồng bộ KiotViet. full=true: lấy lại từ KV_START.
 * Có thể chạy lặp (tiếp tục từ SYNC_DONE_TO) nếu quá thời gian.
 */
function syncKiotViet(full) {
  ready_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, msg: 'Đang có tiến trình đồng bộ khác chạy.' };
  var started = Date.now();
  var p = PropertiesService.getScriptProperties();
  try {
    var cfg = getCfg_();
    var start = new Date(cfg.KV_START + 'T00:00:00+07:00');
    if (full) p.deleteProperty('SYNC_DONE_TO');
    var done = p.getProperty('SYNC_DONE_TO');
    var from = start;
    if (done) {
      var d = new Date(done);
      d = new Date(d.getTime() - 2 * 86400000); // gối đầu 2 ngày để bắt đơn bị sửa/hủy
      from = d > start ? d : start;
    }
    var end = new Date(), total = { added: 0, updated: 0 }, complete = true;
    while (from < end) {
      if (Date.now() - started > 4.5 * 60 * 1000) { complete = false; break; }
      var to = new Date(Math.min(from.getTime() + 3 * 86400000, end.getTime()));
      var r = upsertKv_(fetchInvoiceLines_(from, to, cfg.NVGH_PREFIX));
      total.added += r.added; total.updated += r.updated;
      p.setProperty('SYNC_DONE_TO', to.toISOString());
      from = to;
    }
    var msg = (complete ? 'Xong' : 'Chưa xong (chạy tiếp)') + ': +' + total.added + ' mới, ' + total.updated + ' cập nhật';
    p.setProperty('LAST_SYNC', now_());
    p.setProperty('LAST_SYNC_MSG', msg);
    log_('SYNC', msg);
    return { ok: true, complete: complete, msg: msg, lastSync: now_() };
  } catch (e) {
    p.setProperty('LAST_SYNC_MSG', 'Lỗi: ' + e.message);
    log_('LOI', e.message);
    return { ok: false, msg: e.message };
  } finally { lock.releaseLock(); }
}

/** Gọi từ giao diện: đồng bộ nhanh khi dữ liệu cũ hơn 2 phút. */
function syncIfStale() {
  var p = PropertiesService.getScriptProperties();
  if (!kvCred_('clientId')) return { ok: false, skipped: true, msg: 'Chưa kết nối KiotViet' };
  var last = p.getProperty('LAST_SYNC');
  if (last && (new Date().getTime() - new Date(last.replace(' ', 'T') + '+07:00').getTime()) < 120000) return { ok: true, skipped: true, lastSync: last };
  return syncKiotViet(false);
}

function syncNow(pin, full) {
  requireAdmin_(pin);
  return syncKiotViet(!!full);
}

/* ============================ TRIGGER ============================ */

function hasTrigger_() {
  return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'triggerSync'; });
}

function triggerSync() { syncKiotViet(false); }

function installTrigger(pin) {
  requireAdmin_(pin);
  removeTrigger(pin, true);
  var m = Number(getCfg_().SYNC_MINUTES) || 5;
  var b = ScriptApp.newTrigger('triggerSync').timeBased();
  if (m < 60) b.everyMinutes(m); else b.everyHours(1);
  b.create();
  log_('TRIGGER', 'Bật tự động đồng bộ mỗi ' + m + ' phút');
  return true;
}

function removeTrigger(pin, silent) {
  requireAdmin_(pin);
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'triggerSync') ScriptApp.deleteTrigger(t); });
  if (!silent) log_('TRIGGER', 'Tắt tự động đồng bộ');
  return true;
}

function getLogs() {
  var sh = ss_().getSheetByName(SH_LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  var n = Math.min(40, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, 3).getValues().reverse().map(function (r) { return { time: String(r[0]), type: r[1], msg: r[2] }; });
}
