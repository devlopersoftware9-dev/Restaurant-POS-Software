/* Run: node test/backend.test.js   (uses the in-memory mock, no Google account needed) */
const fs = require('fs'), vm = require('vm'), path = require('path'), assert = require('assert');
const ctx = vm.createContext({ console, Math, Date, JSON });
vm.runInContext(fs.readFileSync(path.join(__dirname, 'gas-mock.js'), 'utf8'), ctx);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8') + '\n;globalThis.__api = api; globalThis.__login = login; globalThis.__setup = setup;', ctx);
const api = (t, a, p) => ctx.__api(t, a, p);
const expectErr = (fn, re) => { try { fn(); } catch (e) { assert(re.test(e.message), 'wrong error: ' + e.message); return e.message; } throw new Error('expected error ' + re); };
let pass = 0; const ok = (c, m) => { assert(c, m); pass++; };

ctx.__setup();
const L = ctx.__login('admin', 'admin123');
const T = L.token;
ok(L.boot.me.role === 'Admin', 'admin login');
const BR = L.boot.branchId;
expectErr(() => ctx.__login('admin', 'x'), /Wrong username/);

// --- library import
const lib = api(T, 'getLibrary', {});
const imp = api(T, 'importLibrary', { items: lib.items.map(i => i.name), deals: lib.deals.map(d => d.name) });
ok(imp.added.items === lib.items.length && imp.added.deals === lib.deals.length, 'library imported ' + JSON.stringify(imp.added) + ' skipped ' + imp.skipped);
const again = api(T, 'importLibrary', { items: ['Zinger Burger'] });
ok(again.added.items === 0 && again.skipped.length === 1, 'no duplicate import');
let B = imp.boot;
const mat = n => B.materials.find(m => m.name === n);
const item = n => B.menu.find(m => m.name === n);

// --- vendor + purchase bill
const V = api(T, 'saveVendor', { name: 'Al-Madina Poultry', phone: '0300-1234567', opening: 2000 }).id;
const zingerMats = item('Zinger Burger').recipe.map(r => r.materialId);
const billLines = zingerMats.map(id => {
  const m = B.materials.find(x => x.id === id);
  if (m.unit === 'GRM') return { materialId: id, qty: 10, unit: 'KG', amount: 10 * 800 };
  if (m.unit === 'ML') return { materialId: id, qty: 5, unit: 'L', amount: 5 * 500 };
  return { materialId: id, qty: 50, unit: 'PCS', amount: 50 * 20 };
});
const bill = api(T, 'saveBill', { vendorId: V, billNo: 'A-1', date: '2026-12-01', lines: billLines, paidNow: 5000, payMethod: 'Cash' });
B = bill.boot;
ok(mat('Chicken Boneless').stock === 10000 && Math.abs(mat('Chicken Boneless').avg - 0.8) < 1e-9, 'KG converted to GRM, avg 0.8/GRM');
ok(mat('Burger Bun').stock === 50 && mat('Burger Bun').avg === 20, 'bun stock');
expectErr(() => api(T, 'saveBill', { vendorId: V, billNo: 'a-1', date: '2026-12-01', lines: billLines }), /already saved/);
const billTotal = billLines.reduce((s, l) => s + l.amount, 0);
ok(B.vendors.find(v => v.id === V).balance === 2000 + billTotal - 5000, 'vendor balance after bill');
ok(Math.abs(item('Zinger Burger').cost - (150 * 0.8 + 40 * 0.8 + 20 + 20 * 0.8 + 25 * 0.8 + 5 * 0.8 + 60 * 0.5 + 20)) < 0.01, 'recipe cost ' + item('Zinger Burger').cost);

// --- order -> cashier -> pay
const z = item('Zinger Burger').id;
const o1 = api(T, 'createOrder', { orderType: 'Dine-In', tableNo: '5', lines: [{ type: 'Item', id: z, qty: 2 }] });
ok(/^MAIN-1001$/.test(o1.orderNo) && o1.boot.pending.length === 1, 'order created ' + o1.orderNo);
ok(o1.boot.materials.find(m => m.name === 'Chicken Boneless').stock === 10000, 'pending order does not deduct');
const oid = o1.boot.pending[0].id;
expectErr(() => api(T, 'payOrder', { orderId: oid, payMethod: 'Cash', paidAmount: 10 }), /less than/);
const pay = api(T, 'payOrder', { orderId: oid, discount: 10, discType: '%', payMethod: 'Cash', paidAmount: 1000 });
B = pay.boot;
ok(pay.receipt.total === 990 && pay.receipt.change === 10, 'discount 10% -> 990, change 10');
ok(mat('Chicken Boneless').stock === 9700 && mat('Burger Bun').stock === 48, 'stock deducted on payment');
ok(Math.abs(pay.receipt.cost - 2 * item('Zinger Burger').cost) < 0.05, 'order cost recorded ' + pay.receipt.cost);

// --- shortage blocks (buns 48 -> 49 zingers impossible); reservation of pending orders
expectErr(() => api(T, 'createOrder', { lines: [{ type: 'Item', id: z, qty: 49 }] }), /Not enough stock/);
const o2 = api(T, 'createOrder', { lines: [{ type: 'Item', id: z, qty: 40 }] });
expectErr(() => api(T, 'createOrder', { lines: [{ type: 'Item', id: z, qty: 10 }] }), /pending/);
api(T, 'cancelOrder', { orderId: o2.boot.pending[0].id });
// a deal needs fries/drink materials that are not purchased -> blocked
const meal = B.deals.find(d => d.name === 'Zinger Meal').id;
expectErr(() => api(T, 'createOrder', { lines: [{ type: 'Deal', id: meal, qty: 1 }] }), /Potato/);

// --- pay now in one step
const pn = api(T, 'createOrder', { orderType: 'Takeaway', lines: [{ type: 'Item', id: z, qty: 1 }], payNow: true, payMethod: 'Card' });
ok(pn.receipt.status === 'Paid' && pn.receipt.method === 'Card' && pn.orderNo === 'MAIN-1003', 'pay now ' + pn.orderNo);
B = pn.boot;
ok(mat('Burger Bun').stock === 47, 'pay now deducted');

// --- void returns stock
api(T, 'voidOrder', { orderId: pn.receipt.id, reason: 'test' });
B = api(T, 'boot', {});
ok(mat('Burger Bun').stock === 48 && mat('Chicken Boneless').stock === 9700, 'void returns stock');

// --- edit item recipe (in KG unit)
const zi = item('Zinger Burger');
const rec = zi.recipe.map(r => r.materialId === mat('Chicken Boneless').id ? { materialId: r.materialId, qty: 0.2, unit: 'KG' } : r);
B = api(T, 'saveMenuItem', { id: zi.id, name: zi.name, category: zi.category, price: 600, recipe: rec }).boot;
ok(item('Zinger Burger').price === 600 && item('Zinger Burger').recipe.length === zi.recipe.length, 'recipe edited');
expectErr(() => api(T, 'saveMenuItem', { name: 'X', price: 10, recipe: [{ materialId: mat('Chicken Boneless').id, qty: 1, unit: 'PCS' }] }), /convert/);

// --- second branch + transfer
B = api(T, 'saveBranch', { code: 'dha', name: 'DHA Branch' }).boot;
const BR2 = B.branches.find(b => b.code === 'DHA').id;
api(T, 'stockTransfer', { toBranch: BR2, lines: [{ materialId: mat('Chicken Boneless').id, qty: 2000 }] });
B = api(T, 'boot', {});
ok(mat('Chicken Boneless').stock === 7700, 'transfer out');
const B2 = api(T, 'boot', { branchId: BR2 });
ok(B2.materials.find(m => m.name === 'Chicken Boneless').stock === 2000 && Math.abs(B2.materials.find(m => m.name === 'Chicken Boneless').avg - 0.8) < 1e-9, 'transfer in at same rate');
expectErr(() => api(T, 'createOrder', { branchId: BR2, lines: [{ type: 'Item', id: z, qty: 1 }] }), /Burger Bun/);   // DHA has no buns yet
api(T, 'stockAdjust', { branchId: BR2, mode: 'OPENING', lines: item('Zinger Burger').recipe.filter(r => r.materialId !== mat('Chicken Boneless').id).map(r => ({ materialId: r.materialId, qty: 1000, rate: 1 })) });
const o3 = api(T, 'createOrder', { branchId: BR2, lines: [{ type: 'Item', id: z, qty: 1 }], payNow: true });
ok(o3.orderNo === 'DHA-1001' && o3.receipt.branchId === BR2, 'branch order numbering');
ok(o3.boot.materials.find(m => m.name === 'Chicken Boneless').stock === 1800, 'DHA stock deducted (0.2 KG)');
B = api(T, 'boot', {});
ok(mat('Chicken Boneless').stock === 7700, 'MAIN untouched by DHA sale');

// --- wastage + count
api(T, 'stockAdjust', { mode: 'WASTAGE', lines: [{ materialId: mat('Burger Bun').id, qty: 3 }] });
api(T, 'stockAdjust', { mode: 'COUNT', lines: [{ materialId: mat('Burger Bun').id, qty: 40 }] });
B = api(T, 'boot', {});
ok(mat('Burger Bun').stock === 40, 'wastage+count');
expectErr(() => api(T, 'stockAdjust', { mode: 'WASTAGE', lines: [{ materialId: mat('Burger Bun').id, qty: 100 }] }), /Not enough stock/);

// --- bill delete blocked when stock already used; edit works
expectErr(() => api(T, 'deleteBill', { id: bill.id }), /Not enough stock/);
const bills = api(T, 'getBills', {});
ok(bills.length === 1 && bills[0].paidWithBill === 5000, 'bill list');
const ed = bills[0].lines.map(l => ({ materialId: l.materialId, qty: l.qty, unit: l.unit, amount: l.materialId === mat('Chicken Boneless').id ? 9000 : l.amount }));
B = api(T, 'saveBill', { id: bill.id, vendorId: V, billNo: 'A-1', date: '2026-12-01', lines: ed }).boot;
ok(mat('Chicken Boneless').stock === 7700, 'edit keeps qty');

// --- ledger & payments
api(T, 'savePayment', { vendorId: V, date: '2026-12-05', amount: 1000, method: 'Bank Transfer' });
const lg = api(T, 'getLedger', { vendorId: V });
const newTotal = billTotal + 1000;
ok(lg.opening === 2000 && lg.credit === newTotal && lg.debit === 6000 && lg.closing === 2000 + newTotal - 6000, 'ledger ' + JSON.stringify([lg.opening, lg.credit, lg.debit, lg.closing]));
ok(lg.rows[lg.rows.length - 1].balance === lg.closing, 'running balance');
const lg2 = api(T, 'getLedger', { vendorId: V, from: '2026-12-02' });
ok(lg2.opening === 2000 + newTotal - 5000 && lg2.rows.length === 1, 'ledger opening for date range');

// --- expenses + report
const td = ctx.today_();
api(T, 'saveExpense', { date: td, category: 'Rent', amount: 500 });
const rp = api(T, 'getReport', { from: td, to: td });
ok(rp.paidOrders === 1 && rp.sales === 990 && rp.expenses === 500 && rp.voided === 1 && rp.cancelled === 1, 'report ' + JSON.stringify([rp.paidOrders, rp.sales, rp.expenses, rp.voided, rp.cancelled]));
ok(Math.abs(rp.netProfit - (990 - rp.cost - 500 - rp.wastage)) < 0.01 && rp.wastage > 0, 'net profit');
const sr = api(T, 'getStockReport', { from: '2026-12-01', to: td });
B = api(T, 'boot', {});
sr.forEach(r => { const m = mat(r.name); ok(Math.abs(r.closing - m.stock) < 1e-6, 'stock report closing = stock for ' + r.name); });
const all = api(T, 'getStockReport', { branchId: 'ALL', from: '2026-12-01', to: td });
ok(all.find(r => r.name === 'Chicken Boneless').closing === 9500, 'ALL branches stock');

// --- users & permissions
api(T, 'saveUser', { username: 'cash1', name: 'Ali', password: '1234', role: 'Cashier', userBranch: BR2 });
const C = ctx.__login('cash1', '1234');
ok(C.boot.branchId === BR2 && !C.boot.users && C.boot.perms.includes('cashier'), 'cashier boot fixed to branch');
expectErr(() => api(C.token, 'saveMenuItem', { name: 'Hack', price: 1 }), /permission/);
expectErr(() => api(C.token, 'getReport', { from: td, to: td }), /permission/);
ok(api(C.token, 'boot', { branchId: BR }).branchId === BR2, 'cashier cannot switch branch');
expectErr(() => api('bad-token', 'boot', {}), /SESSION_EXPIRED/);
api(T, 'changePassword', { oldPassword: 'admin123', newPassword: 'newpass' });
ok(!!ctx.__login('admin', 'newpass').token, 'password changed');

console.log('ALL OK - ' + pass + ' checks passed');

// --- balance sheet must balance
api(T, 'saveSettings', { Opening_Cash: '50000', Opening_Bank: '20000' });
api(T, 'saveCapital', { type: 'Capital', date: td, amount: 10000, method: 'Bank' });
api(T, 'saveCapital', { type: 'Drawing', date: td, amount: 3000, method: 'Cash' });
api(T, 'createOrder', { lines: [{ type: 'Item', id: z, qty: 1 }], payNow: true, payMethod: 'Credit', paidAmount: 0 });
const bs = api(T, 'getBalanceSheet', { asOf: td });
const diff = bs.totalAssets - bs.totalLiabilities - bs.totalEquity;
ok(Math.abs(diff) < 0.02, 'balance sheet balances ' + JSON.stringify([bs.totalAssets, bs.totalLiabilities, bs.totalEquity]));
ok(bs.assets.find(a => a.name.startsWith('Customer receivable')).amount === 600, 'credit sale is receivable');
ok(bs.liabilities[0].amount === api(T, 'boot', {}).vendors.find(v => v.id === V).balance, 'payables = vendor balance');
const bsOld = api(T, 'getBalanceSheet', { asOf: '2026-11-30' });
ok(bsOld.totalAssets === 70000 + 0 && Math.abs(bsOld.totalAssets - bsOld.totalLiabilities - bsOld.totalEquity) < 0.02, 'balance sheet before start ' + JSON.stringify([bsOld.totalAssets, bsOld.totalLiabilities, bsOld.totalEquity]));
console.log('BS OK - ' + pass + ' checks');

// --- cash management
api(T, 'saveUser', { username: 'cash2', name: 'Bilal', password: '1234', role: 'Cashier', userBranch: BR });
const K = ctx.__login('cash2', '1234').token;
expectErr(() => api(K, 'createOrder', { lines: [{ type: 'Item', id: z, qty: 1 }], payNow: true }), /Open your cash drawer/);
B = api(K, 'openDrawer', { notes: { 5000: 1, 1000: 2, 100: 5 }, coins: 30 }).boot;
ok(B.session && B.session.opening === 7530, 'drawer opened with 7530');
expectErr(() => api(K, 'openDrawer', { notes: {} }), /already open/);
const s1 = api(K, 'createOrder', { lines: [{ type: 'Item', id: z, qty: 1 }], payNow: true, payMethod: 'Cash', paidAmount: 1000 });  // 600 cash
api(K, 'createOrder', { lines: [{ type: 'Item', id: z, qty: 1 }], payNow: true, payMethod: 'Card' });                              // card: not in drawer
api(K, 'cashMove', { type: 'Out', purpose: 'Expense', category: 'Misc', amount: 200, note: 'ice' });
api(K, 'cashMove', { type: 'In', purpose: 'Float', amount: 1000, note: 'change from manager' });
const dr = api(K, 'getDrawer', {});
ok(dr.session.moves.length === 2 && dr.session.expected === undefined && dr.session.sales === undefined, 'drawer hides sales/expected');
expectErr(() => api(K, 'getSessions', {}), /permission/);
// expected = 7530 + 600 - 200 + 1000 = 8930 ; count 8830 -> short 100, fine 100
const cl = api(K, 'closeDrawer', { notes: { 5000: 1, 1000: 3, 500: 1, 100: 3 }, coins: 30 });
ok(cl.closed && cl.counted === 8830 && cl.difference === undefined && cl.fine === undefined, 'blind close for cashier');
let ss = api(T, 'getSessions', {});
ok(ss[0].expected === 8930 && ss[0].difference === -100 && ss[0].fine === 100, 'session short 100 fined 100 ' + JSON.stringify([ss[0].expected, ss[0].difference, ss[0].fine]));
// second shift: excess 200 -> fine 100
api(K, 'openDrawer', { notes: { 1000: 5 } });
api(K, 'createOrder', { lines: [{ type: 'Item', id: z, qty: 1 }], payNow: true, payMethod: 'Cash' });   // 600 -> expected 5600
api(K, 'closeDrawer', { notes: { 1000: 5, 500: 1, 100: 3 } });                                          // 5800
ss = api(T, 'getSessions', {});
ok(ss[0].difference === 200 && ss[0].fine === 100, 'excess 200 fined 50% = 100');
const acc = api(T, 'getStaffAccounts', {}).find(a => a.username === 'cash2');
ok(acc.fines === 200 && acc.balance === 200 && acc.shifts === 2 && acc.short === 100 && acc.excess === 200, 'cashier account ' + JSON.stringify(acc));
const my = api(K, 'getStaffLedger', {});
ok(my.balance === 200 && my.rows.length === 2, 'cashier sees own account');
api(T, 'saveStaffEntry', { userId: acc.userId, type: 'Recovery', date: td, amount: 150, method: 'Cash', note: 'salary cut' });
expectErr(() => api(T, 'saveStaffEntry', { userId: acc.userId, type: 'Waive', date: td, amount: 100 }), /more than/);
api(T, 'saveStaffEntry', { userId: acc.userId, type: 'Waive', date: td, amount: 50 });
ok(api(T, 'getStaffLedger', { userId: acc.userId }).balance === 0, 'recovery + waive clears balance');
const bs2 = api(T, 'getBalanceSheet', { asOf: td });
ok(Math.abs(bs2.totalAssets - bs2.totalLiabilities - bs2.totalEquity) < 0.02, 'balance sheet still balances with cash sessions ' + JSON.stringify([bs2.totalAssets, bs2.totalLiabilities, bs2.totalEquity]));
const rp2 = api(T, 'getReport', { from: td, to: td });
ok(rp2.cashOverShort === 100 && rp2.cashierFines === 150, 'P&L over/short and fines ' + JSON.stringify([rp2.cashOverShort, rp2.cashierFines]));
// manager closes someone else's drawer
api(K, 'openDrawer', { notes: { 1000: 1 } });
const mc = api(T, 'closeDrawer', { sessionId: api(T, 'getSessions', { status: 'Open' })[0].id, notes: { 1000: 1 } });
ok(mc.difference === 0 && mc.fine === 0, 'manager close, no fine');
console.log('CASH OK - ' + pass + ' checks');
