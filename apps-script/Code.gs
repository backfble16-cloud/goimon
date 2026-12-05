/**
 * GọiMón – Backend (Google Apps Script), Phase 1
 *
 * Mỗi quán: 1 Google Sheet + 1 bản code này.
 * Cài đặt: xem apps-script/HUONG-DAN.md
 *
 * Dữ liệu (menu, bàn, nhân viên, STK) sửa trực tiếp trong Google Sheet.
 * App gọi vào đây qua link Web App: ?action=... (GET) hoặc POST JSON {action, ...}.
 */

const TZ = 'Asia/Ho_Chi_Minh';
const TOKEN_TTL = 21600; // 6 giờ (tối đa của CacheService). Hết hạn thì nhập lại PIN.

const SCHEMA = {
  Config: ['key', 'value', 'note'],
  Tables: ['id', 'name', 'area', 'status', 'orderId', 'openedAt', 'sort', 'active'],
  Categories: ['id', 'name', 'sort', 'active'],
  Menu: ['id', 'categoryId', 'name', 'description', 'price', 'priceType', 'unitsPerCase', 'refundUnitPrice', 'station', 'image', 'available', 'sort'],
  OptionGroups: ['id', 'name', 'itemIds', 'required', 'maxSelect', 'sort'],
  Options: ['id', 'groupId', 'name', 'price', 'sort'],
  Staff: ['id', 'name', 'pin', 'role', 'active'],
  Shifts: ['id', 'staffId', 'staffName', 'openedAt', 'closedAt', 'openingCash', 'cashSales', 'transferSales', 'momoSales', 'expenses', 'expectedCash', 'countedCash', 'diff', 'note', 'status'],
  Orders: ['id', 'code', 'type', 'tableId', 'tableName', 'status', 'payTiming', 'guests', 'createdAt', 'createdBy', 'shiftId', 'paidAt', 'paidBy', 'method', 'subtotal', 'refund', 'discount', 'surcharge', 'total', 'adjustNote', 'note'],
  OrderItems: ['id', 'orderId', 'itemId', 'name', 'qty', 'unitPrice', 'weightKg', 'optionsText', 'optionsPrice', 'note', 'lineTotal', 'status', 'source', 'station', 'priceType', 'createdAt', 'createdBy', 'returnedUnits', 'refundUnitPrice', 'cancelReason', 'cancelledBy'],
  Payments: ['id', 'orderId', 'shiftId', 'method', 'amount', 'cashReceived', 'change', 'receivedBy', 'createdAt'],
  Expenses: ['id', 'shiftId', 'amount', 'note', 'createdBy', 'createdAt'],
  Log: ['time', 'staff', 'action', 'orderId', 'detail']
};

/* =========================================================================
 * CÀI ĐẶT: chạy 1 lần setupCafe() hoặc setupNhau() từ trình sửa Apps Script
 * ========================================================================= */

function setupCafe() { setup_('cafe'); }
function setupNhau() { setup_('nhau'); }

function setup_(model) {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SCHEMA).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]).setFontWeight('bold').setBackground('#EEEEEE');
      sh.setFrozenRows(1);
    }
  });
  const first = ss.getSheets()[0];
  if (first.getName() !== 'Config' && first.getLastRow() === 0 && first.getLastColumn() === 0 && !SCHEMA[first.getName()]) {
    ss.deleteSheet(first);
  }

  if (sheet_('Config').getLastRow() === 1) {
    [
      ['shopName', model === 'cafe' ? 'Quán Cafe' : 'Quán Nhậu', 'Tên quán hiện trên app và menu khách'],
      ['model', model, 'cafe hoặc nhau'],
      ['bankBin', '', 'Mã ngân hàng VietQR, VD: 970436 (Vietcombank), 970422 (MB), 970407 (Techcombank)'],
      ['bankAccount', '', 'Số tài khoản nhận tiền'],
      ['accountName', '', 'Tên chủ tài khoản, viết HOA không dấu'],
      ['allowStaffDiscount', false, 'TRUE: nhân viên được giảm giá. FALSE: chỉ chủ quán'],
      ['defaultPayTiming', model === 'cafe' ? 'before' : 'after', 'before = trả trước, after = trả sau']
    ].forEach(function (r) { sheet_('Config').appendRow(r); });
  }

  if (sheet_('Tables').getLastRow() === 1) {
    for (let i = 1; i <= 10; i++) {
      append_('Tables', { id: 'B' + i, name: 'Bàn ' + i, area: '', status: 'free', orderId: '', openedAt: '', sort: i, active: true });
    }
  }

  if (sheet_('Staff').getLastRow() === 1) {
    append_('Staff', { id: 'NV1', name: 'Chủ quán', pin: '9999', role: 'owner', active: true });
    append_('Staff', { id: 'NV2', name: 'Nhân viên 1', pin: '1111', role: 'staff', active: true });
  }

  if (sheet_('Menu').getLastRow() === 1) {
    if (model === 'cafe') sampleCafe_(); else sampleNhau_();
  }

  // Ô tick và danh sách chọn cho dễ sửa tay
  checkboxCol_('Tables', 'active');
  checkboxCol_('Categories', 'active');
  checkboxCol_('Menu', 'available');
  checkboxCol_('Staff', 'active');
  checkboxCol_('OptionGroups', 'required');
  listCol_('Menu', 'priceType', ['fixed', 'kg', 'case']);
  listCol_('Menu', 'station', ['bar', 'bep']);
  listCol_('Staff', 'role', ['staff', 'owner']);
  sheet_('Staff').getRange(2, SCHEMA.Staff.indexOf('pin') + 1, 200, 1).setNumberFormat('@');

  const msg = 'Đã tạo xong dữ liệu mẫu cho quán ' + model + '. Nhớ đổi mã PIN trong tab Staff.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (err) { Logger.log(msg); }
}

function sampleCafe_() {
  const cats = [['C1', 'Cà phê'], ['C2', 'Trà'], ['C3', 'Bánh']];
  cats.forEach(function (c, i) { append_('Categories', { id: c[0], name: c[1], sort: i + 1, active: true }); });
  const items = [
    ['M1', 'C1', 'Cà phê đen đá', 'Phin truyền thống', 25000],
    ['M2', 'C1', 'Cà phê sữa đá', 'Phin truyền thống', 29000],
    ['M3', 'C1', 'Bạc xỉu', 'Nhiều sữa, ít cà phê', 32000],
    ['M4', 'C2', 'Trà đào cam sả', '', 35000],
    ['M5', 'C3', 'Bánh flan', '', 15000]
  ];
  items.forEach(function (m, i) {
    append_('Menu', { id: m[0], categoryId: m[1], name: m[2], description: m[3], price: m[4], priceType: 'fixed', unitsPerCase: '', refundUnitPrice: '', station: 'bar', image: '', available: true, sort: i + 1 });
  });
  append_('OptionGroups', { id: 'G1', name: 'Size', itemIds: 'M3,M4', required: true, maxSelect: 1, sort: 1 });
  append_('OptionGroups', { id: 'G2', name: 'Đường', itemIds: 'M1,M2,M3,M4', required: false, maxSelect: 1, sort: 2 });
  append_('OptionGroups', { id: 'G3', name: 'Đá', itemIds: 'M1,M2,M3,M4', required: false, maxSelect: 1, sort: 3 });
  append_('OptionGroups', { id: 'G4', name: 'Topping', itemIds: 'M3,M4', required: false, maxSelect: 2, sort: 4 });
  [
    ['O1', 'G1', 'S', 0], ['O2', 'G1', 'M', 3000], ['O3', 'G1', 'L', 7000],
    ['O4', 'G2', '0%', 0], ['O5', 'G2', '30%', 0], ['O6', 'G2', '50%', 0], ['O7', 'G2', '70%', 0], ['O8', 'G2', '100%', 0],
    ['O9', 'G3', 'Ít đá', 0], ['O10', 'G3', 'Đá vừa', 0], ['O11', 'G3', 'Nhiều đá', 0],
    ['O12', 'G4', 'Thạch cà phê', 8000], ['O13', 'G4', 'Kem cheese', 10000]
  ].forEach(function (o, i) { append_('Options', { id: o[0], groupId: o[1], name: o[2], price: o[3], sort: i + 1 }); });
}

function sampleNhau_() {
  const cats = [['C1', 'Bia & nước'], ['C2', 'Hải sản'], ['C3', 'Món nhậu'], ['C4', 'Lẩu']];
  cats.forEach(function (c, i) { append_('Categories', { id: c[0], name: c[1], sort: i + 1, active: true }); });
  const items = [
    ['M1', 'C1', 'Bia Tiger thùng 24 lon', '', 420000, 'case', 24, 'bar'],
    ['M2', 'C1', 'Bia Tiger lon lẻ', '', 20000, 'fixed', '', 'bar'],
    ['M3', 'C1', 'Nước suối', '', 10000, 'fixed', '', 'bar'],
    ['M4', 'C2', 'Ốc hương', 'Giá theo cân', 450000, 'kg', '', 'bep'],
    ['M5', 'C3', 'Mực nướng', '', 180000, 'fixed', '', 'bep'],
    ['M6', 'C3', 'Rau muống xào tỏi', '', 60000, 'fixed', '', 'bep'],
    ['M7', 'C4', 'Lẩu thái', '', 300000, 'fixed', '', 'bep']
  ];
  items.forEach(function (m, i) {
    append_('Menu', { id: m[0], categoryId: m[1], name: m[2], description: m[3], price: m[4], priceType: m[5], unitsPerCase: m[6], refundUnitPrice: '', station: m[7], image: '', available: true, sort: i + 1 });
  });
}

function checkboxCol_(name, col) {
  const c = SCHEMA[name].indexOf(col) + 1;
  sheet_(name).getRange(2, c, 200, 1).insertCheckboxes();
}

function listCol_(name, col, values) {
  const c = SCHEMA[name].indexOf(col) + 1;
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(values, true).build();
  sheet_(name).getRange(2, c, 200, 1).setDataValidation(rule);
}

/* =========================================================================
 * CỔNG VÀO API
 * ========================================================================= */

function doGet(e) { return handle_((e && e.parameter) || {}); }

function doPost(e) {
  let p = {};
  try { p = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { p = {}; }
  return handle_(p);
}

function handle_(p) {
  let res;
  try {
    const fn = ACTIONS[p.action];
    if (!fn) throw new Error('Không có thao tác: ' + p.action);
    res = { ok: true, data: fn(p) };
  } catch (err) {
    res = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

const ACTIONS = {
  ping: function () { return { shop: cfg_().shopName, time: new Date() }; },
  menu: publicMenu_,
  customerOrder: function (p) { return withLock_(function () { return customerOrder_(p); }); },
  login: function (p) { return withLock_(function () { return login_(p); }); },
  bootstrap: bootstrap_,
  state: state_,
  openShift: function (p) { return withLock_(function () { return openShift_(p); }); },
  openTable: function (p) { return withLock_(function () { return openTable_(p); }); },
  createTakeaway: function (p) { return withLock_(function () { return createTakeaway_(p); }); },
  addItems: function (p) { return withLock_(function () { return addItems_(p); }); },
  itemAction: function (p) { return withLock_(function () { return itemAction_(p); }); },
  moveTable: function (p) { return withLock_(function () { return moveTable_(p); }); },
  mergeOrders: function (p) { return withLock_(function () { return mergeOrders_(p); }); },
  splitItems: function (p) { return withLock_(function () { return splitItems_(p); }); },
  setAdjust: function (p) { return withLock_(function () { return setAdjust_(p); }); },
  checkout: function (p) { return withLock_(function () { return checkout_(p); }); },
  cancelOrder: function (p) { return withLock_(function () { return cancelOrder_(p); }); },
  addExpense: function (p) { return withLock_(function () { return addExpense_(p); }); },
  toggleAvailable: function (p) { return withLock_(function () { return toggleAvailable_(p); }); },
  closeShift: function (p) { return withLock_(function () { return closeShift_(p); }); },
  report: report_
};

/* =========================================================================
 * TIỆN ÍCH ĐỌC / GHI SHEET
 * ========================================================================= */

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Thiếu tab ' + name + '. Hãy chạy setupCafe hoặc setupNhau.');
  return sh;
}

function readAll_(name) {
  const values = sheet_(name).getDataRange().getValues();
  const head = values.shift() || [];
  const rows = [];
  values.forEach(function (r, i) {
    if (r[0] === '' || r[0] === null) return;
    const o = { _row: i + 2 };
    head.forEach(function (k, j) { o[k] = r[j]; });
    rows.push(o);
  });
  return rows;
}

function append_(name, obj) {
  sheet_(name).appendRow(SCHEMA[name].map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
}

function update_(name, row, obj) {
  const n = SCHEMA[name].length;
  const rg = sheet_(name).getRange(row, 1, 1, n);
  const cur = rg.getValues()[0];
  SCHEMA[name].forEach(function (k, j) { if (obj[k] !== undefined) cur[j] = obj[k]; });
  rg.setValues([cur]);
}

function find_(name, id) {
  const r = readAll_(name).filter(function (x) { return String(x.id) === String(id); })[0];
  if (!r) throw new Error('Không tìm thấy ' + name + ' ' + id);
  return r;
}

function clean_(o) {
  const c = {};
  Object.keys(o).forEach(function (k) { if (k !== '_row') c[k] = o[k]; });
  return c;
}

function bool_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function num_(v) { const n = Number(v); return isNaN(n) ? 0 : n; }
function uid_(prefix) { return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function fmtDate_(d, f) { return Utilities.formatDate(new Date(d), TZ, f); }

function cfg_() {
  const c = {};
  readAll_('Config').forEach(function (r) { c[r.key] = r.value; });
  c.allowStaffDiscount = bool_(c.allowStaffDiscount);
  return c;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('Hệ thống đang bận, thử lại sau vài giây');
  try { return fn(); } finally { lock.releaseLock(); }
}

function log_(staff, action, orderId, detail) {
  append_('Log', { time: new Date(), staff: staff, action: action, orderId: orderId || '', detail: detail || '' });
}

/* =========================================================================
 * ĐĂNG NHẬP BẰNG PIN
 * ========================================================================= */

function login_(p) {
  const cache = CacheService.getScriptCache();
  const fails = num_(cache.get('login_fails'));
  if (fails >= 10) throw new Error('Nhập sai PIN quá nhiều lần. Đợi 5 phút rồi thử lại.');
  const st = readAll_('Staff').filter(function (s) { return bool_(s.active) && String(s.pin) === String(p.pin); })[0];
  if (!st) {
    cache.put('login_fails', String(fails + 1), 300);
    throw new Error('Mã PIN không đúng');
  }
  const token = Utilities.getUuid();
  const session = { id: String(st.id), name: st.name, role: st.role };
  cache.put('tk_' + token, JSON.stringify(session), TOKEN_TTL);
  return { token: token, staff: session, shift: shiftInfo_(openShiftRow_()) };
}

function auth_(p, ownerOnly) {
  const raw = p.token && CacheService.getScriptCache().get('tk_' + p.token);
  if (!raw) throw new Error('AUTH: Phiên đăng nhập hết hạn, nhập lại mã PIN');
  const s = JSON.parse(raw);
  if (ownerOnly && s.role !== 'owner') throw new Error('Chỉ chủ quán được làm thao tác này');
  return s;
}

/* =========================================================================
 * MENU + DỮ LIỆU CHUNG
 * ========================================================================= */

function menuData_(includeHidden) {
  const sortFn = function (a, b) { return num_(a.sort) - num_(b.sort); };
  const categories = readAll_('Categories').filter(function (c) { return bool_(c.active); }).sort(sortFn).map(clean_);
  const items = readAll_('Menu').filter(function (m) { return includeHidden || bool_(m.available); }).sort(sortFn).map(function (m) {
    const o = clean_(m);
    o.available = bool_(m.available);
    o.price = num_(m.price);
    o.unitsPerCase = num_(m.unitsPerCase);
    o.refundUnitPrice = refundUnit_(m);
    return o;
  });
  const groups = readAll_('OptionGroups').sort(sortFn).map(function (g) {
    const o = clean_(g);
    o.required = bool_(g.required);
    o.maxSelect = num_(g.maxSelect) || 1;
    o.itemIds = String(g.itemIds || '').split(',').map(function (s) { return s.trim(); }).filter(String);
    return o;
  });
  const options = readAll_('Options').sort(sortFn).map(function (o) { const c = clean_(o); c.price = num_(o.price); return c; });
  return { categories: categories, items: items, groups: groups, options: options };
}

function refundUnit_(m) {
  if (num_(m.refundUnitPrice) > 0) return num_(m.refundUnitPrice);
  if (m.priceType === 'case' && num_(m.unitsPerCase) > 0) return Math.round(num_(m.price) / num_(m.unitsPerCase));
  return 0;
}

function publicMenu_(p) {
  const c = cfg_();
  const data = menuData_(false);
  let table = null;
  if (p.table) {
    const t = readAll_('Tables').filter(function (x) { return String(x.id) === String(p.table); })[0];
    if (t) table = { id: t.id, name: t.name, open: t.status !== 'free' && !!t.orderId };
  }
  data.items = data.items.map(function (i) { delete i.refundUnitPrice; delete i.unitsPerCase; return i; });
  return { shop: { name: c.shopName, model: c.model }, table: table, menu: data };
}

function bootstrap_(p) {
  const s = auth_(p);
  const c = cfg_();
  return {
    me: s,
    config: { shopName: c.shopName, model: c.model, bankBin: c.bankBin, bankAccount: c.bankAccount, accountName: c.accountName, allowStaffDiscount: c.allowStaffDiscount, defaultPayTiming: c.defaultPayTiming || 'after' },
    menu: menuData_(true),
    state: stateData_()
  };
}

function state_(p) { auth_(p); return stateData_(); }

function stateData_() {
  const tables = readAll_('Tables').filter(function (t) { return bool_(t.active); })
    .sort(function (a, b) { return num_(a.sort) - num_(b.sort); }).map(clean_);
  const orders = readAll_('Orders').filter(function (o) { return o.status === 'open'; });
  const ids = {};
  orders.forEach(function (o) { ids[o.id] = true; });
  const items = readAll_('OrderItems').filter(function (i) { return ids[i.orderId]; }).map(clean_);
  const shift = openShiftRow_();
  return {
    tables: tables,
    orders: orders.map(function (o) { const c = clean_(o); c.totals = totals_(o, items.filter(function (i) { return i.orderId === o.id; })); return c; }),
    items: items,
    shift: shiftInfo_(shift),
    serverTime: new Date()
  };
}

/* =========================================================================
 * CA LÀM VIỆC
 * ========================================================================= */

function openShiftRow_() {
  return readAll_('Shifts').filter(function (s) { return s.status === 'open'; })[0] || null;
}

function shiftInfo_(sh) {
  if (!sh) return null;
  const pays = readAll_('Payments').filter(function (x) { return x.shiftId === sh.id; });
  const exps = readAll_('Expenses').filter(function (x) { return x.shiftId === sh.id; });
  const sum = function (arr, m) { return arr.filter(function (x) { return !m || x.method === m; }).reduce(function (a, x) { return a + num_(x.amount); }, 0); };
  const cash = sum(pays, 'cash'), transfer = sum(pays, 'transfer'), momo = sum(pays, 'momo');
  const expenses = sum(exps);
  return {
    id: sh.id, staffId: sh.staffId, staffName: sh.staffName, openedAt: sh.openedAt, status: sh.status,
    openingCash: num_(sh.openingCash), cashSales: cash, transferSales: transfer, momoSales: momo,
    totalSales: cash + transfer + momo, orderCount: pays.length,
    expenses: expenses, expenseList: exps.map(clean_),
    expectedCash: num_(sh.openingCash) + cash - expenses
  };
}

function requireShift_(s) {
  const sh = openShiftRow_();
  if (!sh) throw new Error('Chưa mở ca. Mở ca trước khi thu tiền.');
  if (String(sh.staffId) !== String(s.id) && s.role !== 'owner') throw new Error('Ca đang mở là của ' + sh.staffName);
  return sh;
}

function openShift_(p) {
  const s = auth_(p);
  const cur = openShiftRow_();
  if (cur) {
    if (String(cur.staffId) === String(s.id)) return shiftInfo_(cur);
    throw new Error('Ca của ' + cur.staffName + ' đang mở. Cần kết ca đó trước.');
  }
  const id = uid_('CA');
  append_('Shifts', { id: id, staffId: s.id, staffName: s.name, openedAt: new Date(), openingCash: num_(p.openingCash), status: 'open' });
  log_(s.name, 'Mở ca', '', 'Tiền đầu ca ' + num_(p.openingCash));
  return shiftInfo_(find_('Shifts', id));
}

function addExpense_(p) {
  const s = auth_(p);
  const sh = requireShift_(s);
  const amount = num_(p.amount);
  if (amount <= 0) throw new Error('Số tiền chi phải lớn hơn 0');
  if (!p.note) throw new Error('Cần ghi nội dung chi');
  append_('Expenses', { id: uid_('PC'), shiftId: sh.id, amount: amount, note: p.note, createdBy: s.name, createdAt: new Date() });
  log_(s.name, 'Phiếu chi', '', amount + ' - ' + p.note);
  return shiftInfo_(find_('Shifts', sh.id));
}

function closeShift_(p) {
  const s = auth_(p);
  const sh = requireShift_(s);
  const info = shiftInfo_(sh);
  const counted = num_(p.countedCash);
  const diff = counted - info.expectedCash;
  if (diff !== 0 && !p.note) throw new Error('Có chênh lệch ' + diff + 'đ. Cần nhập lý do.');
  update_('Shifts', sh._row, {
    closedAt: new Date(), cashSales: info.cashSales, transferSales: info.transferSales, momoSales: info.momoSales,
    expenses: info.expenses, expectedCash: info.expectedCash, countedCash: counted, diff: diff, note: p.note || '', status: 'closed'
  });
  log_(s.name, 'Kết ca', '', 'Đếm ' + counted + ', chênh ' + diff);
  info.countedCash = counted; info.diff = diff; info.status = 'closed';
  info.openOrders = readAll_('Orders').filter(function (o) { return o.status === 'open'; }).length;
  return info;
}

/* =========================================================================
 * BÀN + ĐƠN
 * ========================================================================= */

function newCode_(suffix) {
  const today = fmtDate_(new Date(), 'yyMMdd');
  const n = readAll_('Orders').filter(function (o) { return fmtDate_(o.createdAt, 'yyMMdd') === today; }).length + 1;
  return 'GM' + fmtDate_(new Date(), 'ddMM') + '-' + ('00' + n).slice(-3) + (suffix || '');
}

function openTable_(p) {
  const s = auth_(p);
  const t = find_('Tables', p.tableId);
  if (t.status !== 'free') throw new Error(t.name + ' đang có khách');
  const id = uid_('DH');
  append_('Orders', {
    id: id, code: newCode_(), type: 'dine', tableId: t.id, tableName: t.name, status: 'open',
    payTiming: p.payTiming || cfg_().defaultPayTiming || 'after', guests: num_(p.guests) || '',
    createdAt: new Date(), createdBy: s.name, subtotal: 0, refund: 0, discount: 0, surcharge: 0, total: 0
  });
  update_('Tables', t._row, { status: 'open', orderId: id, openedAt: new Date() });
  log_(s.name, 'Mở bàn', id, t.name);
  return stateData_();
}

function createTakeaway_(p) {
  const s = auth_(p);
  const id = uid_('DH');
  const n = readAll_('Orders').filter(function (o) { return o.status === 'open' && o.type === 'takeaway'; }).length + 1;
  append_('Orders', {
    id: id, code: newCode_(), type: 'takeaway', tableId: '', tableName: 'Mang đi ' + n, status: 'open',
    payTiming: p.payTiming || 'before', createdAt: new Date(), createdBy: s.name,
    subtotal: 0, refund: 0, discount: 0, surcharge: 0, total: 0, note: p.note || ''
  });
  log_(s.name, 'Tạo đơn mang đi', id, '');
  return { orderId: id, state: stateData_() };
}

function openOrder_(orderId) {
  const o = find_('Orders', orderId);
  if (o.status !== 'open') throw new Error('Đơn ' + o.code + ' đã đóng');
  return o;
}

/** Tính 1 dòng món từ menu (giá luôn lấy ở server, không tin giá gửi lên). */
function buildLine_(menu, line) {
  const m = menu.items.filter(function (x) { return String(x.id) === String(line.itemId); })[0];
  if (!m) throw new Error('Không có món ' + line.itemId);
  if (!m.available) throw new Error(m.name + ' đã hết');
  const qty = Math.max(1, Math.min(50, Math.floor(num_(line.qty) || 1)));
  const chosen = (line.optionIds || []).map(String);
  const groups = menu.groups.filter(function (g) { return g.itemIds.indexOf(String(m.id)) >= 0; });
  const opts = [];
  groups.forEach(function (g) {
    const inGroup = menu.options.filter(function (o) { return o.groupId === g.id && chosen.indexOf(String(o.id)) >= 0; });
    if (g.required && inGroup.length === 0) throw new Error(m.name + ': cần chọn ' + g.name);
    if (inGroup.length > g.maxSelect) throw new Error(m.name + ': ' + g.name + ' chọn tối đa ' + g.maxSelect);
    inGroup.forEach(function (o) { opts.push(o); });
  });
  const optionsPrice = opts.reduce(function (a, o) { return a + num_(o.price); }, 0);
  const it = {
    id: uid_('MN'), itemId: m.id, name: m.name, qty: m.priceType === 'kg' ? 1 : qty,
    unitPrice: m.price, weightKg: m.priceType === 'kg' ? (num_(line.weightKg) || '') : '',
    optionsText: opts.map(function (o) { return o.name; }).join(', '), optionsPrice: optionsPrice,
    note: String(line.note || '').slice(0, 120), status: 'sent', station: m.station || 'bep',
    priceType: m.priceType || 'fixed', returnedUnits: 0,
    refundUnitPrice: m.priceType === 'case' ? m.refundUnitPrice : 0
  };
  it.lineTotal = lineTotal_(it);
  return it;
}

function lineTotal_(it) {
  if (it.status === 'cancelled') return 0;
  if (it.priceType === 'kg') return Math.round(num_(it.weightKg) * num_(it.unitPrice));
  return num_(it.qty) * (num_(it.unitPrice) + num_(it.optionsPrice));
}

function insertLines_(orderId, lines, source, by) {
  const menu = menuData_(true);
  if (!lines || !lines.length) throw new Error('Chưa chọn món');
  if (lines.length > 30) throw new Error('Tối đa 30 dòng một lần gửi');
  const built = lines.map(function (l) { return buildLine_(menu, l); });
  built.forEach(function (it) {
    it.orderId = orderId; it.source = source; it.createdAt = new Date(); it.createdBy = by;
    append_('OrderItems', it);
  });
  return built;
}

function addItems_(p) {
  const s = auth_(p);
  const o = openOrder_(p.orderId);
  const built = insertLines_(o.id, p.items, 'staff', s.name);
  log_(s.name, 'Gọi món', o.id, built.map(function (b) { return b.qty + 'x ' + b.name; }).join('; '));
  return stateData_();
}

function customerOrder_(p) {
  const t = readAll_('Tables').filter(function (x) { return String(x.id) === String(p.table); })[0];
  if (!t) throw new Error('Không tìm thấy bàn');
  if (t.status === 'free' || !t.orderId) throw new Error('Bàn chưa được mở. Vui lòng gọi nhân viên.');
  const built = insertLines_(t.orderId, p.items, 'qr', 'Khách ' + t.name);
  log_('Khách', 'Khách gọi món QR', t.orderId, built.map(function (b) { return b.qty + 'x ' + b.name; }).join('; '));
  return { ok: true, count: built.length, table: t.name };
}

function itemAction_(p) {
  const s = auth_(p);
  const it = find_('OrderItems', p.itemId);
  const o = openOrder_(it.orderId);
  const patch = {};
  if (p.op === 'done' || p.op === 'served' || p.op === 'sent') {
    patch.status = p.op;
  } else if (p.op === 'cancel') {
    if (!p.reason) throw new Error('Cần nhập lý do hủy món');
    patch.status = 'cancelled'; patch.cancelReason = p.reason; patch.cancelledBy = s.name; patch.lineTotal = 0;
    log_(s.name, 'Hủy món', o.id, it.qty + 'x ' + it.name + ' - ' + p.reason);
  } else if (p.op === 'weight') {
    if (it.priceType !== 'kg') throw new Error('Món này không tính theo cân');
    const w = num_(p.weightKg);
    if (w <= 0) throw new Error('Cân nặng phải lớn hơn 0');
    patch.weightKg = w;
    if (num_(p.unitPrice) > 0) patch.unitPrice = num_(p.unitPrice);
    log_(s.name, 'Nhập cân', o.id, it.name + ' ' + w + 'kg x ' + (patch.unitPrice || it.unitPrice));
  } else if (p.op === 'return') {
    if (it.priceType !== 'case') throw new Error('Món này không trả lại được');
    const per = num_(find_('Menu', it.itemId).unitsPerCase) || 24;
    const units = Math.floor(num_(p.units));
    if (units < 0 || units > num_(it.qty) * per) throw new Error('Số lon trả lại không hợp lệ (tối đa ' + num_(it.qty) * per + ')');
    patch.returnedUnits = units;
    log_(s.name, 'Trả bia', o.id, it.name + ': ' + units + ' lon');
  } else {
    throw new Error('Thao tác không hợp lệ');
  }
  const merged = Object.assign({}, it, patch);
  patch.lineTotal = lineTotal_(merged);
  update_('OrderItems', it._row, patch);
  return stateData_();
}

function moveTable_(p) {
  const s = auth_(p);
  const o = openOrder_(p.orderId);
  const to = find_('Tables', p.toTableId);
  if (to.status !== 'free') throw new Error(to.name + ' đang có khách. Dùng Gộp bàn.');
  if (o.tableId) {
    const from = find_('Tables', o.tableId);
    if (String(from.orderId) === String(o.id)) update_('Tables', from._row, { status: 'free', orderId: '', openedAt: '' });
  }
  update_('Tables', to._row, { status: 'open', orderId: o.id, openedAt: o.createdAt });
  update_('Orders', o._row, { tableId: to.id, tableName: to.name, type: 'dine' });
  log_(s.name, 'Chuyển bàn', o.id, (o.tableName || '') + ' → ' + to.name);
  return stateData_();
}

function mergeOrders_(p) {
  const s = auth_(p);
  const from = openOrder_(p.fromOrderId);
  const to = openOrder_(p.toOrderId);
  if (from.id === to.id) throw new Error('Chọn 2 bàn khác nhau');
  readAll_('OrderItems').filter(function (i) { return i.orderId === from.id; }).forEach(function (i) {
    update_('OrderItems', i._row, { orderId: to.id });
  });
  update_('Orders', from._row, { status: 'merged', note: 'Gộp vào ' + to.code });
  if (from.tableId) {
    const t = find_('Tables', from.tableId);
    if (String(t.orderId) === String(from.id)) update_('Tables', t._row, { status: 'free', orderId: '', openedAt: '' });
  }
  log_(s.name, 'Gộp bàn', to.id, from.tableName + ' → ' + to.tableName);
  return stateData_();
}

/** Tách các món đã chọn ra một bill riêng (để khách trả riêng). */
function splitItems_(p) {
  const s = auth_(p);
  const o = openOrder_(p.orderId);
  const ids = (p.itemIds || []).map(String);
  if (!ids.length) throw new Error('Chọn món cần tách');
  const items = readAll_('OrderItems').filter(function (i) { return i.orderId === o.id && ids.indexOf(String(i.id)) >= 0; });
  const id = uid_('DH');
  append_('Orders', {
    id: id, code: newCode_('T'), type: o.type, tableId: '', tableName: (o.tableName || '') + ' · tách', status: 'open',
    payTiming: o.payTiming, createdAt: new Date(), createdBy: s.name, subtotal: 0, refund: 0, discount: 0, surcharge: 0, total: 0,
    note: 'Tách từ ' + o.code
  });
  items.forEach(function (i) { update_('OrderItems', i._row, { orderId: id }); });
  log_(s.name, 'Tách bill', o.id, items.length + ' món → ' + id);
  return { orderId: id, state: stateData_() };
}

function setAdjust_(p) {
  const s = auth_(p);
  const o = openOrder_(p.orderId);
  const discount = Math.max(0, num_(p.discount));
  const surcharge = Math.max(0, num_(p.surcharge));
  if (discount > 0 && !cfg_().allowStaffDiscount && s.role !== 'owner') throw new Error('Nhân viên chưa được phép giảm giá');
  update_('Orders', o._row, { discount: discount, surcharge: surcharge, adjustNote: p.note || '' });
  log_(s.name, 'Giảm giá / phụ thu', o.id, 'Giảm ' + discount + ', phụ thu ' + surcharge + (p.note ? ' - ' + p.note : ''));
  return stateData_();
}

function totals_(o, items) {
  let subtotal = 0, refund = 0;
  const missingWeight = [];
  items.forEach(function (i) {
    if (i.status === 'cancelled') return;
    if (i.priceType === 'kg' && !(num_(i.weightKg) > 0)) missingWeight.push(i.name);
    subtotal += lineTotal_(i);
    refund += num_(i.returnedUnits) * num_(i.refundUnitPrice);
  });
  const total = Math.max(0, subtotal - refund - num_(o.discount) + num_(o.surcharge));
  return { subtotal: subtotal, refund: refund, discount: num_(o.discount), surcharge: num_(o.surcharge), total: total, missingWeight: missingWeight };
}

function checkout_(p) {
  const s = auth_(p);
  const sh = requireShift_(s);
  const o = openOrder_(p.orderId);
  if (['cash', 'transfer', 'momo'].indexOf(p.method) < 0) throw new Error('Chọn phương thức thanh toán');
  const items = readAll_('OrderItems').filter(function (i) { return i.orderId === o.id; });
  const t = totals_(o, items);
  if (t.missingWeight.length) throw new Error('Chưa nhập cân nặng: ' + t.missingWeight.join(', '));
  const cashReceived = p.method === 'cash' ? num_(p.cashReceived) || t.total : '';
  if (p.method === 'cash' && cashReceived < t.total) throw new Error('Tiền khách đưa ít hơn số phải trả');
  const change = p.method === 'cash' ? cashReceived - t.total : '';
  append_('Payments', { id: uid_('TT'), orderId: o.id, shiftId: sh.id, method: p.method, amount: t.total, cashReceived: cashReceived, change: change, receivedBy: s.name, createdAt: new Date() });
  update_('Orders', o._row, {
    status: 'paid', paidAt: new Date(), paidBy: s.name, shiftId: sh.id, method: p.method,
    subtotal: t.subtotal, refund: t.refund, discount: t.discount, surcharge: t.surcharge, total: t.total
  });
  items.forEach(function (i) { if (i.status !== 'cancelled' && i.status !== 'served') update_('OrderItems', i._row, { status: 'served' }); });
  if (o.tableId) {
    const tb = find_('Tables', o.tableId);
    if (String(tb.orderId) === String(o.id)) update_('Tables', tb._row, { status: 'free', orderId: '', openedAt: '' });
  }
  log_(s.name, 'Thu tiền', o.id, p.method + ' ' + t.total);
  return { code: o.code, total: t.total, change: change, state: stateData_() };
}

/** Hủy cả đơn (khách bỏ về, mở nhầm bàn). Chỉ khi chưa có món hoặc là chủ quán. */
function cancelOrder_(p) {
  const s = auth_(p);
  const o = openOrder_(p.orderId);
  const items = readAll_('OrderItems').filter(function (i) { return i.orderId === o.id && i.status !== 'cancelled'; });
  if (items.length && s.role !== 'owner') throw new Error('Đơn đã có món. Hủy từng món trước, hoặc nhờ chủ quán.');
  if (!p.reason) throw new Error('Cần nhập lý do');
  update_('Orders', o._row, { status: 'cancelled', note: p.reason });
  items.forEach(function (i) { update_('OrderItems', i._row, { status: 'cancelled', lineTotal: 0, cancelReason: p.reason, cancelledBy: s.name }); });
  if (o.tableId) {
    const tb = find_('Tables', o.tableId);
    if (String(tb.orderId) === String(o.id)) update_('Tables', tb._row, { status: 'free', orderId: '', openedAt: '' });
  }
  log_(s.name, 'Hủy đơn', o.id, p.reason);
  return stateData_();
}

function toggleAvailable_(p) {
  const s = auth_(p);
  const m = find_('Menu', p.itemId);
  update_('Menu', m._row, { available: !!p.available });
  log_(s.name, p.available ? 'Bật lại món' : 'Báo hết món', '', m.name);
  return menuData_(true);
}

/* =========================================================================
 * BÁO CÁO (chủ quán)
 * ========================================================================= */

function report_(p) {
  auth_(p, true);
  const from = p.from ? new Date(p.from + 'T00:00:00+07:00') : new Date(Date.now() - 6 * 864e5);
  const to = p.to ? new Date(p.to + 'T23:59:59+07:00') : new Date();
  const inRange = function (d) { const t = new Date(d).getTime(); return t >= from.getTime() && t <= to.getTime(); };

  const pays = readAll_('Payments').filter(function (x) { return inRange(x.createdAt); });
  const byDay = {};
  const byMethod = { cash: 0, transfer: 0, momo: 0 };
  pays.forEach(function (x) {
    const day = fmtDate_(x.createdAt, 'yyyy-MM-dd');
    byDay[day] = byDay[day] || { day: day, total: 0, orders: 0 };
    byDay[day].total += num_(x.amount); byDay[day].orders += 1;
    byMethod[x.method] = (byMethod[x.method] || 0) + num_(x.amount);
  });

  const paidIds = {};
  readAll_('Orders').filter(function (o) { return o.status === 'paid' && inRange(o.paidAt); }).forEach(function (o) { paidIds[o.id] = true; });
  const byItem = {};
  readAll_('OrderItems').filter(function (i) { return paidIds[i.orderId] && i.status !== 'cancelled'; }).forEach(function (i) {
    byItem[i.name] = byItem[i.name] || { name: i.name, qty: 0, revenue: 0 };
    byItem[i.name].qty += i.priceType === 'kg' ? num_(i.weightKg) : num_(i.qty);
    byItem[i.name].revenue += num_(i.lineTotal);
  });

  const shifts = readAll_('Shifts').filter(function (x) { return inRange(x.openedAt); }).map(clean_);
  const expenses = readAll_('Expenses').filter(function (x) { return inRange(x.createdAt); }).reduce(function (a, x) { return a + num_(x.amount); }, 0);
  const cancelled = readAll_('Log').filter(function (l) { return inRange(l.time) && (l.action === 'Hủy món' || l.action === 'Hủy đơn' || l.action === 'Giảm giá / phụ thu'); }).map(clean_);

  return {
    from: fmtDate_(from, 'yyyy-MM-dd'), to: fmtDate_(to, 'yyyy-MM-dd'),
    total: pays.reduce(function (a, x) { return a + num_(x.amount); }, 0),
    orders: pays.length,
    expenses: expenses,
    byMethod: byMethod,
    byDay: Object.keys(byDay).sort().map(function (k) { return byDay[k]; }),
    topItems: Object.keys(byItem).map(function (k) { return byItem[k]; }).sort(function (a, b) { return b.revenue - a.revenue; }).slice(0, 20),
    shifts: shifts,
    watchList: cancelled
  };
}
