// Chạy thử Code.gs trong Node bằng mock các dịch vụ Google.
const fs = require('fs');
const vm = require('vm');
const crypto = require('crypto');

function makeSheet(name) {
  const data = [];
  const width = () => Math.max(0, ...data.map(r => r.length));
  const sh = {
    getName: () => name,
    getLastRow: () => data.length,
    getLastColumn: () => width(),
    appendRow: (r) => { data.push(r.slice()); },
    setFrozenRows: () => {},
    getDataRange: () => ({ getValues: () => data.map(r => { const c = r.slice(); while (c.length < width()) c.push(''); return c; }) }),
    getRange: (row, col, nr = 1, nc = 1) => {
      const rg = {
        getValues: () => { const out = []; for (let i = 0; i < nr; i++) { const r = data[row - 1 + i] || []; const o = []; for (let j = 0; j < nc; j++) o.push(r[col - 1 + j] === undefined ? '' : r[col - 1 + j]); out.push(o); } return out; },
        setValues: (v) => { for (let i = 0; i < nr; i++) { while (data.length < row + i) data.push([]); for (let j = 0; j < nc; j++) data[row - 1 + i][col - 1 + j] = v[i][j]; } return rg; },
        setFontWeight: () => rg, setBackground: () => rg, insertCheckboxes: () => rg, setDataValidation: () => rg, setNumberFormat: () => rg
      };
      return rg;
    },
    _data: data
  };
  return sh;
}

const sheets = [makeSheet('Sheet1')];
const cache = {};
const ctx = {
  console,
  SpreadsheetApp: {
    getActive: () => ({
      getSheetByName: (n) => sheets.find(s => s.getName() === n) || null,
      insertSheet: (n) => { const s = makeSheet(n); sheets.push(s); return s; },
      getSheets: () => sheets,
      deleteSheet: (s) => sheets.splice(sheets.indexOf(s), 1)
    }),
    getUi: () => { throw new Error('no ui'); },
    newDataValidation: () => ({ requireValueInList: () => ({ build: () => ({}) }) })
  },
  Logger: { log: (m) => console.log('[Logger]', m) },
  Utilities: {
    getUuid: () => crypto.randomUUID(),
    formatDate: (d, tz, f) => {
      const x = new Date(new Date(d).getTime() + 7 * 3600e3);
      const p = (n) => String(n).padStart(2, '0');
      return f.replace('yyyy', x.getUTCFullYear()).replace('yy', String(x.getUTCFullYear()).slice(2))
        .replace('MM', p(x.getUTCMonth() + 1)).replace('dd', p(x.getUTCDate()));
    }
  },
  CacheService: { getScriptCache: () => ({ get: (k) => cache[k] || null, put: (k, v) => { cache[k] = v; } }) },
  LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
  ContentService: { createTextOutput: (s) => ({ s, setMimeType() { return this; } }), MimeType: { JSON: 'json' } }
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(process.argv[2], 'utf8'), ctx);

const call = (p) => { const r = JSON.parse(ctx.handle_(p).s); if (!r.ok) throw new Error(p.action + ': ' + r.error); return r.data; };
const expectErr = (p, re) => { const r = JSON.parse(ctx.handle_(p).s); if (r.ok || !re.test(r.error)) throw new Error('Expected error ' + re + ' for ' + p.action + ', got ' + JSON.stringify(r)); console.log('  ok (lỗi đúng):', r.error); };
const assert = (c, m) => { if (!c) throw new Error('ASSERT: ' + m); console.log('  ok:', m); };

console.log('--- setupNhau');
vm.runInContext('setupNhau()', ctx);
assert(!sheets.find(s => s.getName() === 'Sheet1'), 'xóa tab trống mặc định');
assert(call({ action: 'ping' }).shop === 'Quán Nhậu', 'ping');

console.log('--- menu công khai');
const pm = call({ action: 'menu', table: 'B5' });
assert(pm.menu.items.length === 7 && pm.table.open === false, 'menu 7 món, bàn 5 chưa mở');
expectErr({ action: 'customerOrder', table: 'B5', items: [{ itemId: 'M3', qty: 1 }] }, /chưa được mở/);

console.log('--- đăng nhập');
expectErr({ action: 'login', pin: '0000' }, /không đúng/);
const st = call({ action: 'login', pin: '1111' });
const tk = st.token;
const owner = call({ action: 'login', pin: '9999' }).token;
expectErr({ action: 'state', token: 'x' }, /AUTH/);

console.log('--- mở ca, mở bàn, gọi món');
expectErr({ action: 'checkout', token: tk, orderId: 'x', method: 'cash' }, /Chưa mở ca/);
call({ action: 'openShift', token: tk, openingCash: 500000 });
expectErr({ action: 'openShift', token: owner }, /đang mở/);
let s = call({ action: 'openTable', token: tk, tableId: 'B5', guests: 4 });
const ord = s.orders.find(o => o.tableId === 'B5');
assert(ord && ord.payTiming === 'after', 'bàn 5 mở, trả sau mặc định');
expectErr({ action: 'openTable', token: tk, tableId: 'B5' }, /đang có khách/);
s = call({ action: 'addItems', token: tk, orderId: ord.id, items: [{ itemId: 'M1', qty: 2 }, { itemId: 'M4', qty: 1 }, { itemId: 'M7', qty: 1, price: 1 }] });
call({ action: 'customerOrder', table: 'B5', items: [{ itemId: 'M3', qty: 6 }, { itemId: 'M5', qty: 1 }, { itemId: 'M6', qty: 1 }] });
s = call({ action: 'state', token: tk });
let items = s.items.filter(i => i.orderId === ord.id);
assert(items.length === 6, '6 dòng món (3 nhân viên + 3 khách QR)');
assert(items.find(i => i.name === 'Lẩu thái').lineTotal === 300000, 'giá lấy từ menu, bỏ qua giá client gửi');

console.log('--- cân, trả bia, hủy món');
const oc = items.find(i => i.itemId === 'M4');
expectErr({ action: 'checkout', token: tk, orderId: ord.id, method: 'cash' }, /Chưa nhập cân nặng/);
call({ action: 'itemAction', token: tk, itemId: oc.id, op: 'weight', weightKg: 0.8 });
const beer = items.find(i => i.itemId === 'M1');
expectErr({ action: 'itemAction', token: tk, itemId: beer.id, op: 'return', units: 49 }, /không hợp lệ/);
call({ action: 'itemAction', token: tk, itemId: beer.id, op: 'return', units: 7 });
const rau = items.find(i => i.itemId === 'M6');
expectErr({ action: 'itemAction', token: tk, itemId: rau.id, op: 'cancel' }, /lý do/);
call({ action: 'itemAction', token: tk, itemId: rau.id, op: 'cancel', reason: 'Khách đổi món' });
s = call({ action: 'state', token: tk });
let t = s.orders.find(o => o.id === ord.id).totals;
// 840000 + 360000 + 300000 + 60000 + 180000 = 1.740.000; trả 7 x 17.500 = 122.500
assert(t.subtotal === 1740000 && t.refund === 122500 && t.total === 1617500, 'tổng tiền đúng: ' + JSON.stringify(t));

console.log('--- giảm giá');
expectErr({ action: 'setAdjust', token: tk, orderId: ord.id, discount: 17500 }, /chưa được phép/);
call({ action: 'setAdjust', token: owner, orderId: ord.id, discount: 17500, note: 'Khách quen' });

console.log('--- chuyển, gộp, tách bàn');
call({ action: 'moveTable', token: tk, orderId: ord.id, toTableId: 'B6' });
s = call({ action: 'state', token: tk });
assert(s.tables.find(x => x.id === 'B5').status === 'free' && s.tables.find(x => x.id === 'B6').orderId === ord.id, 'chuyển bàn 5 → 6');
call({ action: 'openTable', token: tk, tableId: 'B1' });
s = call({ action: 'state', token: tk });
const o1 = s.orders.find(o => o.tableId === 'B1');
call({ action: 'addItems', token: tk, orderId: o1.id, items: [{ itemId: 'M2', qty: 3 }] });
call({ action: 'mergeOrders', token: tk, fromOrderId: o1.id, toOrderId: ord.id });
s = call({ action: 'state', token: tk });
assert(s.tables.find(x => x.id === 'B1').status === 'free', 'gộp bàn 1 vào bàn 6, bàn 1 trống');
t = s.orders.find(o => o.id === ord.id).totals;
assert(t.total === 1617500 - 17500 + 60000, 'tổng sau gộp + giảm giá = ' + t.total);
const lon = s.items.find(i => i.itemId === 'M2' && i.orderId === ord.id);
const sp = call({ action: 'splitItems', token: tk, orderId: ord.id, itemIds: [lon.id] });
assert(sp.state.orders.find(o => o.id === sp.orderId).totals.total === 60000, 'tách 3 lon lẻ ra bill riêng 60.000');

console.log('--- thanh toán');
expectErr({ action: 'checkout', token: tk, orderId: sp.orderId, method: 'cash', cashReceived: 50000 }, /ít hơn/);
const pay1 = call({ action: 'checkout', token: tk, orderId: sp.orderId, method: 'cash', cashReceived: 100000 });
assert(pay1.change === 40000, 'tiền thối 40.000');
const pay2 = call({ action: 'checkout', token: tk, orderId: ord.id, method: 'transfer' });
assert(pay2.total === 1600000, 'bàn 6 chuyển khoản 1.600.000');
s = call({ action: 'state', token: tk });
assert(s.tables.every(x => x.status === 'free'), 'tất cả bàn trống sau thanh toán');

console.log('--- mang đi, hết món, phiếu chi, kết ca');
const tw = call({ action: 'createTakeaway', token: tk });
call({ action: 'addItems', token: tk, orderId: tw.orderId, items: [{ itemId: 'M3', qty: 2 }] });
call({ action: 'checkout', token: tk, orderId: tw.orderId, method: 'momo' });
call({ action: 'toggleAvailable', token: tk, itemId: 'M5', available: false });
assert(call({ action: 'menu' }).menu.items.length === 6, 'món hết bị ẩn khỏi menu khách');
expectErr({ action: 'addItems', token: tk, orderId: 'x', items: [] }, /Không tìm thấy/);
const sh = call({ action: 'addExpense', token: tk, amount: 30000, note: 'Mua đá' });
assert(sh.expectedCash === 500000 + 60000 - 30000, 'tiền phải có trong két = ' + sh.expectedCash);
expectErr({ action: 'closeShift', token: tk, countedCash: 520000 }, /lý do/);
const cl = call({ action: 'closeShift', token: tk, countedCash: 520000, note: 'Thối nhầm' });
assert(cl.diff === -10000 && cl.totalSales === 60000 + 1600000 + 20000, 'kết ca: chênh -10.000, doanh thu 1.680.000');

console.log('--- báo cáo');
expectErr({ action: 'report', token: tk }, /Chỉ chủ quán/);
const rp = call({ action: 'report', token: owner });
assert(rp.total === 1680000 && rp.byMethod.transfer === 1600000 && rp.byMethod.cash === 60000 && rp.byMethod.momo === 20000, 'báo cáo theo phương thức');
assert(rp.topItems[0].name === 'Bia Tiger thùng 24 lon' && rp.watchList.length >= 2, 'món bán chạy + danh sách cần xem');

console.log('--- quán cafe: tùy chọn bắt buộc');
sheets.length = 0; sheets.push(makeSheet('Sheet1'));
vm.runInContext('setupCafe()', ctx);
const tk2 = call({ action: 'login', pin: '1111' }).token;
const tw2 = call({ action: 'createTakeaway', token: tk2 });
expectErr({ action: 'addItems', token: tk2, orderId: tw2.orderId, items: [{ itemId: 'M3', qty: 1 }] }, /cần chọn Size/);
expectErr({ action: 'addItems', token: tk2, orderId: tw2.orderId, items: [{ itemId: 'M3', qty: 1, optionIds: ['O1', 'O2'] }] }, /Size chọn tối đa 1/);
s = call({ action: 'addItems', token: tk2, orderId: tw2.orderId, items: [{ itemId: 'M3', qty: 2, optionIds: ['O2', 'O6', 'O12'], note: 'ít ngọt' }] });
const bx = s.items[0];
assert(bx.lineTotal === 2 * (32000 + 3000 + 8000) && bx.optionsText === 'M, 50%, Thạch cà phê', 'bạc xỉu size M + topping = ' + bx.lineTotal);
console.log('\nTẤT CẢ BÀI TEST ĐỀU QUA');
