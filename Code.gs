/**
 * Restaurant POS & ERP  -  Backend (Code.gs)  v3
 * ------------------------------------------------------------------
 * Google Apps Script + Google Sheets
 *
 * Modules
 *  - Branches (each branch has its own stock, orders, purchases, expenses)
 *  - POS / Order Taker / Cashier (dine-in, takeaway, delivery, discount, tax, payment methods)
 *  - Inventory: raw materials, per-branch stock, purchase bills, wastage, stock count
 *    adjustment, branch-to-branch transfer, full stock movement ledger
 *  - Menu, Recipes (BOM) and Deals. Selling an item deducts its recipe from the branch stock.
 *  - Standard Recipe Library (one click import, then customise)
 *  - Accounts: Vendors, Vendor Ledger, Vendor Payments, Expenses
 *  - Reports: sales, cost, profit, expenses, payment methods, top items, stock report
 *  - Users & roles (Admin, Manager, Cashier, Order Taker) with hashed passwords and session tokens
 *
 * FIRST TIME
 *  1. Create a NEW Google Sheet > Extensions > Apps Script.
 *  2. Paste this file as Code.gs and Index.html as an HTML file named "Index".
 *  3. Run  setup()  once from the editor and accept permissions.
 *  4. Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 *  5. Login: admin / admin123  (change it from Settings > Users).
 *  Old v2 data: Settings > Import, paste the old spreadsheet ID.
 */

const SPREADSHEET_ID = '';            // leave empty when the script is bound to the sheet
const DT_FMT = 'yyyy-MM-dd HH:mm:ss';
const SCHEMA_VERSION = 'v3.2';
const SESSION_SECONDS = 21600;        // 6 hours (CacheService maximum)
const EPS = 0.00001;

const SCHEMA = {
  Settings:        ['Key', 'Value'],
  Branches:        ['Branch_ID', 'Branch_Code', 'Branch_Name', 'Address', 'Phone', 'Active', 'Next_Order_No'],
  Users:           ['User_ID', 'Username', 'Full_Name', 'Password_Hash', 'Role', 'Branch_ID', 'Active', 'Created_At'],
  Units:           ['Unit_ID', 'Unit_Name', 'Base_Unit', 'Factor'],
  Materials:       ['Material_ID', 'Material_Name', 'Category', 'Unit', 'Reorder_Level', 'Active'],
  Branch_Stock:    ['Branch_ID', 'Material_ID', 'Current_Stock', 'Avg_Cost', 'Total_Value'],
  Stock_Moves:     ['Move_ID', 'Date', 'Branch_ID', 'Material_ID', 'Type', 'Qty', 'Rate', 'Value', 'Ref_ID', 'Note', 'User'],
  Menu_Items:      ['Item_ID', 'Item_Name', 'Category', 'Selling_Price', 'Active'],
  Recipes:         ['Recipe_ID', 'Item_ID', 'Material_ID', 'Qty', 'Unit'],
  Deals:           ['Deal_ID', 'Deal_Name', 'Selling_Price', 'Active'],
  Deal_Items:      ['Deal_ID', 'Item_ID', 'Qty'],
  Orders:          ['Order_ID', 'Order_No', 'Branch_ID', 'Date', 'Order_Type', 'Table_No', 'Customer', 'Phone',
                    'Subtotal', 'Discount', 'Tax', 'Total', 'Cost', 'Status', 'Pay_Method', 'Paid_Amount', 'Change_Due',
                    'Order_Taker', 'Cashier', 'Paid_At', 'Note', 'Session_ID'],
  Order_Details:   ['Detail_ID', 'Order_ID', 'Type', 'Ref_ID', 'Name', 'Qty', 'Price', 'Subtotal', 'Cost'],
  Vendors:         ['Vendor_ID', 'Vendor_Name', 'Phone', 'Address', 'Opening_Balance', 'Active', 'Note'],
  Purchase_Bills:  ['Bill_ID', 'Bill_No', 'Branch_ID', 'Vendor_ID', 'Bill_Date', 'Total', 'Note', 'Created_By', 'Created_At'],
  Purchase_Lines:  ['Line_ID', 'Bill_ID', 'Material_ID', 'Qty', 'Unit', 'Qty_Stock', 'Rate', 'Amount'],
  Vendor_Payments: ['Payment_ID', 'Vendor_ID', 'Branch_ID', 'Pay_Date', 'Amount', 'Method', 'Reference', 'Bill_ID', 'Note', 'Created_By', 'Created_At'],
  Expenses:        ['Expense_ID', 'Branch_ID', 'Exp_Date', 'Category', 'Amount', 'Method', 'Paid_To', 'Note', 'Created_By', 'Created_At'],
  Capital_Entries: ['Entry_ID', 'Entry_Date', 'Type', 'Amount', 'Method', 'Note', 'Created_By', 'Created_At'],
  Cash_Sessions:   ['Session_ID', 'Branch_ID', 'User_ID', 'Username', 'Opened_At', 'Opening_Cash', 'Opening_Notes', 'Status',
                    'Closed_At', 'Closed_By', 'Cash_Sales', 'Cash_In', 'Cash_Out', 'Expected_Cash', 'Counted_Cash', 'Closing_Notes',
                    'Difference', 'Fine', 'Note'],
  Cash_Moves:      ['Move_ID', 'Session_ID', 'Branch_ID', 'Date', 'Type', 'Purpose', 'Amount', 'Ref_ID', 'Note', 'User'],
  Staff_Ledger:    ['Entry_ID', 'User_ID', 'Branch_ID', 'Entry_Date', 'Type', 'Amount', 'Method', 'Ref_ID', 'Note', 'Created_By', 'Created_At']
};

const DEFAULT_SETTINGS = {
  Business_Name: 'My Restaurant',
  Currency: 'Rs',
  Tax_Percent: '0',
  Receipt_Footer: 'Thank you! Visit again.',
  Allow_Negative_Stock: 'No',
  Default_Reorder_Level: '1000',
  Order_Types: 'Dine-In,Takeaway,Delivery',
  Pay_Methods: 'Cash,Card,Online,Credit',
  Expense_Categories: 'Salaries,Rent,Electricity,Gas,Water,Maintenance,Fuel,Marketing,Misc',
  Opening_Cash: '0',          // cash in hand on the day the system was started (for the balance sheet)
  Opening_Bank: '0',          // bank balance on the day the system was started
  Denominations: '5000,1000,500,100,50,20,10',   // notes counted at drawer opening / closing (coins are one amount)
  Short_Fine_Percent: '100',  // cash SHORT at closing: this % of the shortage is charged to the cashier
  Excess_Fine_Percent: '50',  // cash EXCESS at closing: this % of the excess is charged to the cashier (the cash is still handed over)
  Require_Cash_Session: 'Yes' // a Cashier must open the cash drawer before taking payments
};

// [Unit_Name, Base_Unit, Factor]  Factor = how many BASE units are in 1 of this unit
const DEFAULT_UNITS = [
  ['GRM', 'GRM', 1], ['KG', 'GRM', 1000], ['LB', 'GRM', 453.592], ['OZ', 'GRM', 28.3495],
  ['ML', 'ML', 1], ['L', 'ML', 1000],
  ['PCS', 'PCS', 1], ['DZN', 'PCS', 12]
];

const ROLES = ['Admin', 'Manager', 'Cashier', 'Order Taker'];
const ROLE_PERMS = {
  'Admin':       ['*'],
  'Manager':     ['pos', 'cashier', 'orders', 'inventory', 'purchases', 'accounts', 'reports'],
  'Cashier':     ['pos', 'cashier', 'orders'],
  'Order Taker': ['pos']
};

/* ================================ WEB APP ================================== */
function doGet() {
  ensureSetup_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Restaurant POS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============================ SETUP / MIGRATION ============================ */
function ensureSetup_() {
  let props = null;
  try { props = PropertiesService.getScriptProperties(); if (props.getProperty('SCHEMA_VERSION') === SCHEMA_VERSION) return; } catch (e) { props = null; }
  setup();
  try { if (props) props.setProperty('SCHEMA_VERSION', SCHEMA_VERSION); } catch (e) {}
}

function setup() {
  const ss = ss_();
  Object.keys(SCHEMA).forEach(function (name) {
    let s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    if (s.getLastRow() === 0) {
      s.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]])
        .setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
      s.setFrozenRows(1);
    } else {
      const have = s.getRange(1, 1, 1, Math.max(s.getLastColumn(), 1)).getValues()[0].map(function (h) { return String(h).trim(); });
      SCHEMA[name].forEach(function (col) {
        if (have.indexOf(col) === -1) {
          s.getRange(1, have.length + 1).setValue(col).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
          have.push(col);
        }
      });
    }
  });
  C_ = {};
  // settings
  const have = {};
  read_('Settings').forEach(function (r) { have[r.Key] = true; });
  const add = [];
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { if (!have[k]) add.push({ Key: k, Value: DEFAULT_SETTINGS[k] }); });
  if (add.length) append_('Settings', add);
  // units
  if (!read_('Units').length) {
    append_('Units', DEFAULT_UNITS.map(function (u) { return { Unit_ID: genId_('UNT'), Unit_Name: u[0], Base_Unit: u[1], Factor: u[2] }; }));
  }
  // first branch
  if (!read_('Branches').length) {
    append_('Branches', [{ Branch_ID: genId_('BR'), Branch_Code: 'MAIN', Branch_Name: 'Main Branch', Address: '', Phone: '', Active: 'Yes', Next_Order_No: 1001 }]);
  }
  // first admin
  if (!read_('Users').length) {
    append_('Users', [{ User_ID: genId_('USR'), Username: 'admin', Full_Name: 'Administrator', Password_Hash: hash_('admin123'),
      Role: 'Admin', Branch_ID: '', Active: 'Yes', Created_At: now_() }]);
  }
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
}

/* ================================ HELPERS ================================== */
let C_ = {};
function ss_() {
  if (!C_.__ss) C_.__ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  return C_.__ss;
}
function sheet_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) throw new Error('Sheet "' + name + '" is missing. Run setup() once from the script editor.');
  return s;
}
function tz_() { if (!C_.__tz) C_.__tz = ss_().getSpreadsheetTimeZone(); return C_.__tz; }
function now_() { return Utilities.formatDate(new Date(), tz_(), DT_FMT); }
function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function r2_(v) { return Math.round(v * 100) / 100; }
function r4_(v) { return Math.round(v * 10000) / 10000; }
function r6_(v) { return Math.round(v * 1000000) / 1000000; }
function str_(v) { return String(v == null ? '' : v).trim(); }
function up_(v) { return str_(v).toUpperCase(); }
function low_(v) { return str_(v).toLowerCase(); }
function yes_(v) { const s = low_(v); return s === 'yes' || s === 'true' || s === '1' || s === 'y'; }
function genId_(prefix) { return prefix + '-' + Utilities.getUuid().replace(/-/g, '').substring(0, 10).toUpperCase(); }
function keyBy_(arr, k) { const m = {}; arr.forEach(function (o) { m[o[k]] = o; }); return m; }
function groupBy_(arr, k) { const m = {}; arr.forEach(function (o) { (m[o[k]] = m[o[k]] || []).push(o); }); return m; }
function dateOnly_(v) { return str_(v).substring(0, 10); }
function isDate_(v) { return /^\d{4}-\d{2}-\d{2}$/.test(str_(v)); }
function stamp_(d) { return d === today_() ? now_() : d + ' 12:00:00'; }   // date picked in a form -> timestamp
function hash_(pw) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'rpos3::' + pw, Utilities.Charset.UTF_8);
  return raw.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function headers_(name) {
  const k = '__h_' + name;
  if (!C_[k]) {
    const s = sheet_(name);
    C_[k] = s.getRange(1, 1, 1, Math.max(s.getLastColumn(), 1)).getValues()[0].map(function (h) { return str_(h); });
  }
  return C_[k];
}
// sheet -> array of objects (cached per request, each call returns copies)
function read_(name) {
  if (!C_[name]) {
    const s = sheet_(name);
    const last = s.getLastRow();
    const h = headers_(name), out = [];
    if (last > 1) {
      const v = s.getRange(2, 1, last - 1, h.length).getValues();
      for (let i = 0; i < v.length; i++) {
        if (v[i].every(function (c) { return c === ''; })) continue;
        const o = { _row: i + 2 };
        for (let j = 0; j < h.length; j++) {
          let c = v[i][j];
          if (c instanceof Date) c = Utilities.formatDate(c, tz_(), DT_FMT);
          o[h[j]] = c;
        }
        out.push(o);
      }
    }
    C_[name] = out;
  }
  return C_[name].map(function (o) { return Object.assign({}, o); });
}
// Strings that Sheets would auto-convert (dates, phone numbers with leading 0, bill numbers, formulas)
// get a leading apostrophe so they are stored exactly as typed. Numbers stay numbers.
function cell_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'string' && /^[0-9+\-=.\s]/.test(v)) return "'" + v;
  return v;
}
function rowOf_(name, obj) { return headers_(name).map(function (k) { return cell_(obj[k]); }); }
function append_(name, objs) {
  if (!objs.length) return;
  const s = sheet_(name), h = headers_(name);
  const rows = objs.map(function (o) { return rowOf_(name, o); });
  const start = s.getLastRow() + 1;
  if (start + rows.length - 1 > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), start + rows.length - 1 - s.getMaxRows());
  s.getRange(start, 1, rows.length, h.length).setValues(rows);
  delete C_[name];
}
function update_(name, row, changes) {
  const s = sheet_(name), h = headers_(name);
  Object.keys(changes).forEach(function (k) {
    const c = h.indexOf(k);
    if (c === -1) throw new Error('Column ' + k + ' missing in ' + name);
    s.getRange(row, c + 1).setValue(cell_(changes[k]));
  });
  delete C_[name];
}
function deleteRows_(name, rows) {
  const s = sheet_(name);
  rows.slice().sort(function (a, b) { return b - a; }).forEach(function (r) { s.deleteRow(r); });
  delete C_[name];
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { C_ = {}; return fn(); } finally { lock.releaseLock(); }
}
function settings_() {
  if (!C_.__set) {
    const s = Object.assign({}, DEFAULT_SETTINGS);
    read_('Settings').forEach(function (r) { s[str_(r.Key)] = str_(r.Value); });
    C_.__set = s;
  }
  return C_.__set;
}
function list_(csv) { return str_(csv).split(',').map(str_).filter(String); }

/* ============================ AUTH / API ================================== */
function login(username, password) {
  ensureSetup_();
  C_ = {};
  username = low_(username); password = str_(password);
  if (!username || !password) throw new Error('Enter username and password.');
  const u = read_('Users').find(function (x) { return low_(x.Username) === username; });
  if (!u || str_(u.Password_Hash) !== hash_(password)) throw new Error('Wrong username or password.');
  if (!yes_(u.Active)) throw new Error('This user is inactive. Please contact the admin.');
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, u.User_ID, SESSION_SECONDS);
  const ctx = makeCtx_(u, '');
  return { token: token, boot: boot_(ctx) };
}
function logout(token) { try { CacheService.getScriptCache().remove('tok_' + token); } catch (e) {} return true; }

function auth_(token) {
  if (!token) throw new Error('SESSION_EXPIRED');
  const cache = CacheService.getScriptCache();
  const uid = cache.get('tok_' + token);
  if (!uid) throw new Error('SESSION_EXPIRED');
  const u = read_('Users').find(function (x) { return x.User_ID === uid; });
  if (!u || !yes_(u.Active)) throw new Error('SESSION_EXPIRED');
  cache.put('tok_' + token, uid, SESSION_SECONDS);  // sliding expiry
  return u;
}
function can_(user, perm) {
  const p = ROLE_PERMS[user.Role] || [];
  return p.indexOf('*') !== -1 || p.indexOf(perm) !== -1;
}
function makeCtx_(u, wanted) {
  const branches = read_('Branches').filter(function (b) { return yes_(b.Active); });
  if (!branches.length) throw new Error('No active branch. Create one in Settings > Branches.');
  const fixed = u.Role !== 'Admin' && str_(u.Branch_ID);
  let bid = fixed ? str_(u.Branch_ID) : str_(wanted);
  if (bid === 'ALL' && fixed) bid = str_(u.Branch_ID);
  if (bid !== 'ALL' && !branches.some(function (b) { return b.Branch_ID === bid; })) bid = branches[0].Branch_ID;
  return { user: u, branchId: bid, canAll: !fixed };
}
function needBranch_(ctx) {
  if (ctx.branchId === 'ALL') throw new Error('Select a branch from the top bar first.');
  return ctx.branchId;
}

/**
 * Single entry point used by the web page:  google.script.run.api(token, action, payload)
 */
function api(token, action, p) {
  C_ = {};
  const user = auth_(token);
  const A = ACTIONS[action];
  if (!A) throw new Error('Unknown action: ' + action);
  if (A.perm && !can_(user, A.perm)) throw new Error('You do not have permission for this (' + user.Role + ').');
  p = p || {};
  const ctx = makeCtx_(user, p.branchId);
  const res = A.write ? withLock_(function () { return A.fn(p, ctx); }) : A.fn(p, ctx);
  return JSON.parse(JSON.stringify(res === undefined ? null : res));
}

const ACTIONS = {
  boot:            { fn: function (p, c) { return boot_(c); } },
  changePassword:  { write: true, fn: changePassword_ },
  // POS
  createOrder:     { perm: 'pos', write: true, fn: createOrder_ },
  payOrder:        { perm: 'cashier', write: true, fn: payOrder_ },
  cancelOrder:     { perm: 'cashier', write: true, fn: cancelOrder_ },
  voidOrder:       { perm: 'reports', write: true, fn: voidOrder_ },
  getOrders:       { perm: 'orders', fn: getOrders_ },
  // inventory
  saveMaterial:    { perm: 'inventory', write: true, fn: saveMaterial_ },
  deleteMaterial:  { perm: 'inventory', write: true, fn: deleteMaterial_ },
  stockAdjust:     { perm: 'inventory', write: true, fn: stockAdjust_ },
  stockTransfer:   { perm: 'inventory', write: true, fn: stockTransfer_ },
  getMoves:        { perm: 'inventory', fn: getMoves_ },
  // purchases
  getBills:        { perm: 'purchases', fn: getBills_ },
  saveBill:        { perm: 'purchases', write: true, fn: saveBill_ },
  deleteBill:      { perm: 'purchases', write: true, fn: deleteBill_ },
  // menu / recipes / deals
  saveMenuItem:    { perm: 'menu', write: true, fn: saveMenuItem_ },
  deleteMenuItem:  { perm: 'menu', write: true, fn: deleteMenuItem_ },
  saveDeal:        { perm: 'menu', write: true, fn: saveDeal_ },
  deleteDeal:      { perm: 'menu', write: true, fn: deleteDeal_ },
  getLibrary:      { perm: 'menu', fn: getLibrary_ },
  importLibrary:   { perm: 'menu', write: true, fn: importLibrary_ },
  // accounts
  saveVendor:      { perm: 'accounts', write: true, fn: saveVendor_ },
  deleteVendor:    { perm: 'accounts', write: true, fn: deleteVendor_ },
  getLedger:       { perm: 'accounts', fn: getLedger_ },
  savePayment:     { perm: 'accounts', write: true, fn: savePayment_ },
  deletePayment:   { perm: 'accounts', write: true, fn: deletePayment_ },
  getPayments:     { perm: 'accounts', fn: getPayments_ },
  saveExpense:     { perm: 'accounts', write: true, fn: saveExpense_ },
  deleteExpense:   { perm: 'accounts', write: true, fn: deleteExpense_ },
  getExpenses:     { perm: 'accounts', fn: getExpenses_ },
  // reports
  getReport:       { perm: 'reports', fn: getReport_ },
  getStockReport:  { perm: 'reports', fn: getStockReport_ },
  getBalanceSheet: { perm: 'reports', fn: getBalanceSheet_ },
  // cash management
  getDrawer:       { perm: 'cashier', fn: getDrawer_ },
  openDrawer:      { perm: 'cashier', write: true, fn: openDrawer_ },
  cashMove:        { perm: 'cashier', write: true, fn: cashMove_ },
  closeDrawer:     { perm: 'cashier', write: true, fn: closeDrawer_ },
  getSessions:     { perm: 'reports', fn: getSessions_ },
  getStaffAccounts:{ perm: 'reports', fn: getStaffAccounts_ },
  getStaffLedger:  { fn: getStaffLedger_ },
  saveStaffEntry:  { perm: 'admin', write: true, fn: saveStaffEntry_ },
  getCapital:      { perm: 'accounts', fn: getCapital_ },
  saveCapital:     { perm: 'admin', write: true, fn: saveCapital_ },
  deleteCapital:   { perm: 'admin', write: true, fn: deleteCapital_ },
  // admin
  saveBranch:      { perm: 'admin', write: true, fn: saveBranch_ },
  saveUser:        { perm: 'admin', write: true, fn: saveUser_ },
  saveUnit:        { perm: 'admin', write: true, fn: saveUnit_ },
  deleteUnit:      { perm: 'admin', write: true, fn: deleteUnit_ },
  saveSettings:    { perm: 'admin', write: true, fn: saveSettings_ },
  importOld:       { perm: 'admin', write: true, fn: importOld_ }
};

/* =============================== BOOTSTRAP ================================= */
function boot_(ctx) {
  const u = ctx.user, set = settings_();
  const perms = ROLE_PERMS[u.Role] || [];
  const all = perms.indexOf('*') !== -1;
  const bid = ctx.branchId;
  const units = units_();
  const stock = stockOf_(bid);
  const mats = read_('Materials').map(function (m) {
    const s = stock[m.Material_ID] || { qty: 0, avg: 0 };
    return { id: m.Material_ID, name: str_(m.Material_Name), category: str_(m.Category) || 'General', unit: str_(m.Unit),
      reorder: m.Reorder_Level === '' ? num_(set.Default_Reorder_Level) : num_(m.Reorder_Level),
      active: yes_(m.Active), stock: r4_(s.qty), avg: r6_(s.avg), value: r2_(s.qty * s.avg) };
  });
  const matById = keyBy_(mats, 'id');
  const recByItem = groupBy_(read_('Recipes'), 'Item_ID');
  const menu = read_('Menu_Items').map(function (m) {
    const recipe = (recByItem[m.Item_ID] || []).map(function (r) { return { materialId: r.Material_ID, qty: num_(r.Qty), unit: str_(r.Unit) }; });
    return { id: m.Item_ID, name: str_(m.Item_Name), category: str_(m.Category) || 'General', price: num_(m.Selling_Price),
      active: yes_(m.Active), recipe: recipe, cost: r2_(recipeCost_(recipe, matById, units)) };
  });
  const menuById = keyBy_(menu, 'id');
  const diByDeal = groupBy_(read_('Deal_Items'), 'Deal_ID');
  const deals = read_('Deals').map(function (d) {
    const items = (diByDeal[d.Deal_ID] || []).map(function (x) { return { itemId: x.Item_ID, qty: num_(x.Qty) }; });
    let cost = 0;
    items.forEach(function (x) { if (menuById[x.itemId]) cost += menuById[x.itemId].cost * x.qty; });
    return { id: d.Deal_ID, name: str_(d.Deal_Name), price: num_(d.Selling_Price), active: yes_(d.Active), items: items, cost: r2_(cost) };
  });
  const out = {
    version: SCHEMA_VERSION,
    me: { id: u.User_ID, username: str_(u.Username), name: str_(u.Full_Name) || str_(u.Username), role: u.Role, branchId: str_(u.Branch_ID), canAll: ctx.canAll },
    perms: all ? ['*'] : perms,
    settings: set,
    branchId: bid,
    branches: read_('Branches').map(function (b) {
      return { id: b.Branch_ID, code: str_(b.Branch_Code), name: str_(b.Branch_Name), address: str_(b.Address), phone: str_(b.Phone), active: yes_(b.Active) };
    }),
    units: units,
    materials: mats,
    menu: menu,
    deals: deals,
    pending: bid === 'ALL' ? [] : ordersList_(function (o) { return o.Status === 'Pending' && o.Branch_ID === bid; }),
    roles: ROLES,
    session: (function () { const x = openSessionOf_(u.User_ID); return x ? { id: x.Session_ID, branchId: x.Branch_ID, openedAt: x.Opened_At, opening: num_(x.Opening_Cash) } : null; })()
  };
  if (all || perms.indexOf('accounts') !== -1 || perms.indexOf('purchases') !== -1) out.vendors = vendorsWithBalance_();
  if (all) out.users = read_('Users').map(function (x) {
    return { id: x.User_ID, username: str_(x.Username), name: str_(x.Full_Name), role: x.Role, branchId: str_(x.Branch_ID), active: yes_(x.Active) };
  });
  return out;
}

function changePassword_(p, ctx) {
  const u = ctx.user;
  if (str_(u.Password_Hash) !== hash_(str_(p.oldPassword))) throw new Error('Current password is wrong.');
  if (str_(p.newPassword).length < 4) throw new Error('New password must be at least 4 characters.');
  update_('Users', u._row, { Password_Hash: hash_(str_(p.newPassword)) });
  return { ok: true };
}

/* ================================== UNITS ================================== */
function units_() {
  return read_('Units').map(function (u) { return { id: u.Unit_ID, name: up_(u.Unit_Name), base: up_(u.Base_Unit), factor: num_(u.Factor) }; });
}
function findUnit_(units, name) { const n = up_(name); return units.find(function (u) { return u.name === n; }); }
// how many `to` units are in 1 `from` unit (KG -> GRM = 1000)
function unitFactor_(units, from, to) {
  if (up_(from) === up_(to)) return 1;
  const f = findUnit_(units, from), t = findUnit_(units, to);
  if (!f || !t) throw new Error('Unit not found in the units list (' + from + ' / ' + to + ').');
  if (f.base !== t.base) throw new Error(f.name + ' cannot be converted to ' + t.name + ' (different unit types).');
  if (f.factor <= 0 || t.factor <= 0) throw new Error('Invalid factor in the units list.');
  return f.factor / t.factor;
}
function compatible_(units, a, b) { try { unitFactor_(units, a, b); return true; } catch (e) { return false; } }

function saveUnit_(p) {
  const name = up_(p.name);
  let base = up_(p.base), factor = num_(p.factor);
  if (!name) throw new Error('Enter the unit name.');
  const units = units_();
  if (units.some(function (u) { return u.name === name && u.id !== p.id; })) throw new Error('Unit "' + name + '" already exists.');
  const cur = p.id ? units.find(function (u) { return u.id === p.id; }) : null;
  if (p.id && !cur) throw new Error('Unit not found.');
  if (!base || base === name) { base = name; factor = 1; }
  else {
    const b = units.find(function (u) { return u.name === base; });
    if (!b || b.base !== b.name) throw new Error('"' + base + '" is not a base unit.');
    if (factor <= 0) throw new Error('Factor must be more than 0 (example: 1 KG = 1000 GRM, so factor 1000).');
  }
  if (cur) {
    const used = read_('Materials').some(function (m) { return up_(m.Unit) === cur.name; }) ||
                 read_('Recipes').some(function (r) { return up_(r.Unit) === cur.name; });
    if (used && (cur.name !== name || cur.base !== base || cur.factor !== factor))
      throw new Error(cur.name + ' is used by materials or recipes, so it cannot be changed.');
    const row = read_('Units').find(function (u) { return u.Unit_ID === p.id; })._row;
    update_('Units', row, { Unit_Name: name, Base_Unit: base, Factor: factor });
  } else {
    append_('Units', [{ Unit_ID: genId_('UNT'), Unit_Name: name, Base_Unit: base, Factor: factor }]);
  }
  return { units: units_() };
}
function deleteUnit_(p) {
  const u = read_('Units').find(function (x) { return x.Unit_ID === p.id; });
  if (!u) throw new Error('Unit not found.');
  const n = up_(u.Unit_Name);
  if (read_('Materials').some(function (m) { return up_(m.Unit) === n; }) || read_('Recipes').some(function (r) { return up_(r.Unit) === n; }))
    throw new Error(n + ' is in use and cannot be deleted.');
  if (read_('Units').some(function (x) { return x.Unit_ID !== p.id && up_(x.Base_Unit) === n; }))
    throw new Error('Other units depend on ' + n + '.');
  deleteRows_('Units', [u._row]);
  return { units: units_() };
}

/* ============================ STOCK ENGINE ================================= */
function stockOf_(branchId) {
  const out = {};
  read_('Branch_Stock').forEach(function (s) {
    if (branchId !== 'ALL' && s.Branch_ID !== branchId) return;
    const o = out[s.Material_ID] = out[s.Material_ID] || { qty: 0, val: 0, avg: 0 };
    o.qty += num_(s.Current_Stock);
    o.val += num_(s.Current_Stock) * num_(s.Avg_Cost);
    o.avg = branchId === 'ALL' ? (o.qty > 0 ? o.val / o.qty : num_(s.Avg_Cost)) : num_(s.Avg_Cost);
  });
  return out;
}

/**
 * A stock "book": load branch stock rows, apply moves in memory, check, then commit.
 *   const bk = book_();  bk.move({...});  bk.commit();
 * move: { branch, mat, qty (+in / -out, in material stock unit), rate (only for incoming), type, ref, note, date }
 */
function book_(user) {
  const rows = read_('Branch_Stock');
  const mats = keyBy_(read_('Materials'), 'Material_ID');
  const st = {}, moves = [], allowNeg = yes_(settings_().Allow_Negative_Stock);
  function key(b, m) { return b + '|' + m; }
  function state(b, m) {
    const k = key(b, m);
    if (!st[k]) {
      const r = rows.find(function (x) { return x.Branch_ID === b && x.Material_ID === m; });
      st[k] = { b: b, m: m, row: r ? r._row : 0, qty: r ? num_(r.Current_Stock) : 0, avg: r ? num_(r.Avg_Cost) : 0, start: r ? num_(r.Current_Stock) : 0, touched: false };
    }
    return st[k];
  }
  return {
    state: state,
    move: function (mv) {
      if (!mats[mv.mat]) throw new Error('Material not found (' + mv.mat + ').');
      const s = state(mv.branch, mv.mat), q = r4_(mv.qty);
      if (!q) return;
      let rate;
      if (q > 0 && mv.rate !== undefined && mv.rate !== null) {
        rate = num_(mv.rate);
        const base = Math.max(s.qty, 0);
        s.avg = base + q > 0 ? r6_((base * s.avg + q * rate) / (base + q)) : rate;
      } else rate = s.avg;
      s.qty = r4_(s.qty + q);
      s.touched = true;
      moves.push({ Move_ID: genId_('MV'), Date: mv.date || now_(), Branch_ID: mv.branch, Material_ID: mv.mat, Type: mv.type,
        Qty: q, Rate: r6_(rate), Value: r2_(q * rate), Ref_ID: mv.ref || '', Note: mv.note || '', User: user ? str_(user.Username) : '' });
      return rate;
    },
    // undo a move that is being deleted from the ledger (purchase edit/delete, order void)
    unmove: function (mv) {
      const s = state(mv.Branch_ID, mv.Material_ID), q = num_(mv.Qty), rate = num_(mv.Rate);
      const ns = r4_(s.qty - q);
      if (q > 0) {             // removing an incoming entry: fix the average cost
        const val = s.qty * s.avg - q * rate;
        if (ns > EPS && val > 0) s.avg = r6_(val / ns);
      } else if (ns > EPS) {   // putting back an outgoing entry at its original rate
        s.avg = r6_((Math.max(s.qty, 0) * s.avg + (-q) * rate) / (Math.max(s.qty, 0) + (-q)));
      }
      s.qty = ns; s.touched = true;
    },
    check: function () {
      if (allowNeg) return;
      const bad = Object.keys(st).map(function (k) { return st[k]; })
        .filter(function (s) { return s.touched && s.qty < -EPS && s.qty < s.start - EPS; });
      if (bad.length) {
        throw new Error('Not enough stock for this:\n' + bad.map(function (s) {
          const m = mats[s.m];
          return '• ' + m.Material_Name + ': ' + r4_(s.start) + ' ' + m.Unit + ' available, ' + r4_(s.start - s.qty) + ' ' + m.Unit + ' needed';
        }).join('\n'));
      }
    },
    commit: function () {
      this.check();
      const add = [];
      Object.keys(st).forEach(function (k) {
        const s = st[k];
        if (!s.touched) return;
        const vals = { Current_Stock: s.qty, Avg_Cost: s.avg, Total_Value: r2_(s.qty * s.avg) };
        if (s.row) update_('Branch_Stock', s.row, vals);
        else add.push(Object.assign({ Branch_ID: s.b, Material_ID: s.m }, vals));
      });
      append_('Branch_Stock', add);
      append_('Stock_Moves', moves);
      return moves;
    }
  };
}

/* ============================ MATERIALS ==================================== */
function saveMaterial_(p) {
  const name = str_(p.name);
  if (!name) throw new Error('Enter the material name.');
  const units = units_();
  const u = findUnit_(units, p.unit);
  if (!u) throw new Error('Select a unit from the list.');
  const all = read_('Materials');
  if (all.some(function (m) { return m.Material_ID !== p.id && low_(m.Material_Name) === low_(name); })) throw new Error('A material with this name already exists.');
  const rec = { Material_Name: name, Category: str_(p.category) || 'General', Unit: u.name,
    Reorder_Level: p.reorder === '' || p.reorder == null ? '' : num_(p.reorder), Active: p.active === false ? 'No' : 'Yes' };
  if (p.id) {
    const m = all.find(function (x) { return x.Material_ID === p.id; });
    if (!m) throw new Error('Material not found.');
    if (up_(m.Unit) !== u.name) {
      const used = read_('Stock_Moves').some(function (x) { return x.Material_ID === p.id; });
      if (used && !compatible_(units, m.Unit, u.name)) throw new Error('After stock entries the unit can only change within the same unit type.');
      if (used) throw new Error('This material has stock entries, so its unit cannot change. You can change name, category and reorder level.');
    }
    update_('Materials', m._row, rec);
  } else {
    append_('Materials', [Object.assign({ Material_ID: genId_('MAT') }, rec)]);
  }
  return {};
}
function deleteMaterial_(p) {
  const m = read_('Materials').find(function (x) { return x.Material_ID === p.id; });
  if (!m) throw new Error('Material not found.');
  const rec = read_('Recipes').filter(function (x) { return x.Material_ID === p.id; });
  if (rec.length) throw new Error('"' + m.Material_Name + '" is used in ' + rec.length + ' recipe(s). Remove it from those recipes first, or make the material Inactive.');
  if (read_('Stock_Moves').some(function (x) { return x.Material_ID === p.id; }))
    throw new Error('"' + m.Material_Name + '" has stock history. Make it Inactive instead of deleting.');
  deleteRows_('Materials', [m._row]);
  const bs = read_('Branch_Stock').filter(function (x) { return x.Material_ID === p.id; }).map(function (x) { return x._row; });
  if (bs.length) deleteRows_('Branch_Stock', bs);
  return {};
}

/**
 * Wastage / stock count / opening stock.
 * p = { mode: 'WASTAGE'|'COUNT'|'OPENING', date, note, lines: [{materialId, qty, rate}] }
 *   WASTAGE: qty is removed.  COUNT: qty is the physically counted stock (difference is posted).
 *   OPENING: qty is added at the given rate (for starting a branch).
 */
function stockAdjust_(p, ctx) {
  const bid = needBranch_(ctx);
  const mode = up_(p.mode);
  if (['WASTAGE', 'COUNT', 'OPENING'].indexOf(mode) === -1) throw new Error('Invalid adjustment type.');
  if (!p.lines || !p.lines.length) throw new Error('Add at least one material.');
  const date = isDate_(p.date) ? stamp_(p.date) : now_();
  const ref = genId_('ADJ'), bk = book_(ctx.user);
  const mats = keyBy_(read_('Materials'), 'Material_ID');
  p.lines.forEach(function (l, i) {
    const m = mats[l.materialId];
    if (!m) throw new Error('Line ' + (i + 1) + ': select a material.');
    const q = num_(l.qty);
    if (mode === 'COUNT') {
      if (q < 0) throw new Error(m.Material_Name + ': count cannot be negative.');
      const diff = r4_(q - bk.state(bid, l.materialId).qty);
      bk.move({ branch: bid, mat: l.materialId, qty: diff, type: 'COUNT', ref: ref, note: str_(p.note), date: date });
    } else {
      if (q <= 0) throw new Error(m.Material_Name + ': quantity must be more than 0.');
      if (mode === 'WASTAGE') bk.move({ branch: bid, mat: l.materialId, qty: -q, type: 'WASTAGE', ref: ref, note: str_(p.note), date: date });
      else bk.move({ branch: bid, mat: l.materialId, qty: q, rate: num_(l.rate), type: 'OPENING', ref: ref, note: str_(p.note), date: date });
    }
  });
  bk.commit();
  return { boot: boot_(ctx) };
}

/** p = { toBranch, date, note, lines:[{materialId, qty}] } (from = current branch) */
function stockTransfer_(p, ctx) {
  const from = needBranch_(ctx), to = str_(p.toBranch);
  if (!read_('Branches').some(function (b) { return b.Branch_ID === to && yes_(b.Active); })) throw new Error('Select the branch to send stock to.');
  if (to === from) throw new Error('Cannot transfer to the same branch.');
  if (!p.lines || !p.lines.length) throw new Error('Add at least one material.');
  const date = isDate_(p.date) ? stamp_(p.date) : now_();
  const ref = genId_('TRF'), bk = book_(ctx.user);
  const br = keyBy_(read_('Branches'), 'Branch_ID');
  p.lines.forEach(function (l) {
    const q = num_(l.qty);
    if (q <= 0) throw new Error('Quantity must be more than 0.');
    const rate = bk.move({ branch: from, mat: l.materialId, qty: -q, type: 'TRANSFER_OUT', ref: ref, note: 'To ' + br[to].Branch_Name + (p.note ? ' - ' + p.note : ''), date: date });
    bk.move({ branch: to, mat: l.materialId, qty: q, rate: rate, type: 'TRANSFER_IN', ref: ref, note: 'From ' + br[from].Branch_Name + (p.note ? ' - ' + p.note : ''), date: date });
  });
  bk.commit();
  return { boot: boot_(ctx) };
}

/** p = { from, to, materialId?, type? } */
function getMoves_(p, ctx) {
  const from = (isDate_(p.from) ? p.from : today_()) + ' 00:00:00', to = (isDate_(p.to) ? p.to : today_()) + ' 23:59:59';
  const mats = keyBy_(read_('Materials'), 'Material_ID'), br = keyBy_(read_('Branches'), 'Branch_ID');
  return read_('Stock_Moves').filter(function (m) {
    return (ctx.branchId === 'ALL' || m.Branch_ID === ctx.branchId) && m.Date >= from && m.Date <= to &&
      (!p.materialId || m.Material_ID === p.materialId) && (!p.type || m.Type === p.type);
  }).reverse().slice(0, 1500).map(function (m) {
    const mt = mats[m.Material_ID];
    return { date: m.Date, branch: br[m.Branch_ID] ? br[m.Branch_ID].Branch_Name : '', material: mt ? mt.Material_Name : '?', unit: mt ? mt.Unit : '',
      type: m.Type, qty: num_(m.Qty), rate: num_(m.Rate), value: num_(m.Value), ref: m.Ref_ID, note: m.Note, user: m.User };
  });
}

/* ========================= RECIPES / USAGE ================================= */
// recipe lines -> { materialId: qty in material stock unit } for `mult` portions
function recipeUsage_(recipe, mult, matById, units, into) {
  recipe.forEach(function (r) {
    const m = matById[r.materialId];
    if (!m) return;
    const f = unitFactor_(units, r.unit || m.unit, m.unit);
    into[r.materialId] = (into[r.materialId] || 0) + num_(r.qty) * f * mult;
  });
  return into;
}
function recipeCost_(recipe, matById, units) {
  const use = {};
  try { recipeUsage_(recipe, 1, matById, units, use); } catch (e) { return 0; }
  let c = 0;
  Object.keys(use).forEach(function (k) { c += use[k] * matById[k].avg; });
  return c;
}
// model for usage calculations (recipes are per item, deals expand to items)
function salesModel_() {
  const units = units_();
  const mats = {};
  read_('Materials').forEach(function (m) { mats[m.Material_ID] = { unit: str_(m.Unit), name: str_(m.Material_Name) }; });
  const rec = {};
  read_('Recipes').forEach(function (r) { (rec[r.Item_ID] = rec[r.Item_ID] || []).push({ materialId: r.Material_ID, qty: num_(r.Qty), unit: str_(r.Unit) }); });
  return { units: units, mats: mats, rec: rec, dealItems: groupBy_(read_('Deal_Items'), 'Deal_ID'),
    menu: keyBy_(read_('Menu_Items'), 'Item_ID'), deals: keyBy_(read_('Deals'), 'Deal_ID') };
}
function lineUsage_(M, type, id, qty, into) {
  if (type === 'Deal') {
    (M.dealItems[id] || []).forEach(function (x) { recipeUsage_(M.rec[x.Item_ID] || [], qty * num_(x.Qty), M.mats, M.units, into); });
  } else recipeUsage_(M.rec[id] || [], qty, M.mats, M.units, into);
  return into;
}

/* ============================== MENU / DEALS =============================== */
function cleanRecipe_(lines, units, mats) {
  const merged = {}, out = [];
  (lines || []).forEach(function (r, i) {
    if (!r.materialId) return;
    const m = mats[r.materialId];
    if (!m) throw new Error('Recipe line ' + (i + 1) + ': material not found.');
    const q = num_(r.qty);
    if (q <= 0) throw new Error('Recipe line ' + (i + 1) + ' (' + m.Material_Name + '): quantity must be more than 0.');
    const unit = up_(r.unit) || up_(m.Unit);
    if (!compatible_(units, unit, m.Unit)) throw new Error(m.Material_Name + ': ' + unit + ' cannot be converted to ' + m.Unit + '.');
    const k = r.materialId + '|' + unit;
    if (merged[k]) merged[k].qty += q;
    else { merged[k] = { materialId: r.materialId, qty: q, unit: unit }; out.push(merged[k]); }
  });
  return out;
}
/** p = { id?, name, category, price, active, recipe:[{materialId, qty, unit}] } */
function saveMenuItem_(p, ctx) {
  const name = str_(p.name), price = num_(p.price);
  if (!name) throw new Error('Enter the item name.');
  if (price <= 0) throw new Error('Selling price must be more than 0.');
  const units = units_(), mats = keyBy_(read_('Materials'), 'Material_ID');
  const recipe = cleanRecipe_(p.recipe, units, mats);
  const items = read_('Menu_Items');
  if (items.some(function (m) { return m.Item_ID !== p.id && low_(m.Item_Name) === low_(name); })) throw new Error('An item with this name already exists.');
  const rec = { Item_Name: name, Category: str_(p.category) || 'General', Selling_Price: price, Active: p.active === false ? 'No' : 'Yes' };
  let id = p.id;
  if (id) {
    const it = items.find(function (m) { return m.Item_ID === id; });
    if (!it) throw new Error('Item not found.');
    update_('Menu_Items', it._row, rec);
    const old = read_('Recipes').filter(function (r) { return r.Item_ID === id; }).map(function (r) { return r._row; });
    if (old.length) deleteRows_('Recipes', old);
  } else {
    id = genId_('ITM');
    append_('Menu_Items', [Object.assign({ Item_ID: id }, rec)]);
  }
  append_('Recipes', recipe.map(function (r) { return { Recipe_ID: genId_('RCP'), Item_ID: id, Material_ID: r.materialId, Qty: r.qty, Unit: r.unit }; }));
  return { boot: boot_(ctx) };
}
function deleteMenuItem_(p, ctx) {
  const it = read_('Menu_Items').find(function (m) { return m.Item_ID === p.id; });
  if (!it) throw new Error('Item not found.');
  const d = read_('Deal_Items').find(function (x) { return x.Item_ID === p.id; });
  if (d) throw new Error('This item is part of a deal. Remove it from the deal first, or make the item Inactive.');
  if (read_('Order_Details').some(function (x) { return x.Type === 'Item' && x.Ref_ID === p.id; })) {
    update_('Menu_Items', it._row, { Active: 'No' });       // keep history, just hide it
    return { boot: boot_(ctx), note: 'This item has sales history, so it was made Inactive instead of deleted.' };
  }
  deleteRows_('Menu_Items', [it._row]);
  const old = read_('Recipes').filter(function (r) { return r.Item_ID === p.id; }).map(function (r) { return r._row; });
  if (old.length) deleteRows_('Recipes', old);
  return { boot: boot_(ctx) };
}
/** p = { id?, name, price, active, items:[{itemId, qty}] } */
function saveDeal_(p, ctx) {
  const name = str_(p.name), price = num_(p.price);
  if (!name || price <= 0) throw new Error('Deal name and a price above 0 are required.');
  const menu = keyBy_(read_('Menu_Items'), 'Item_ID');
  const merged = {};
  (p.items || []).forEach(function (i) {
    if (!i.itemId) return;
    if (!menu[i.itemId]) throw new Error('Invalid item in deal.');
    if (num_(i.qty) <= 0) throw new Error('Deal item quantity must be more than 0.');
    merged[i.itemId] = (merged[i.itemId] || 0) + num_(i.qty);
  });
  if (!Object.keys(merged).length) throw new Error('Add at least one item to the deal.');
  const deals = read_('Deals');
  if (deals.some(function (d) { return d.Deal_ID !== p.id && low_(d.Deal_Name) === low_(name); })) throw new Error('A deal with this name already exists.');
  const rec = { Deal_Name: name, Selling_Price: price, Active: p.active === false ? 'No' : 'Yes' };
  let id = p.id;
  if (id) {
    const d = deals.find(function (x) { return x.Deal_ID === id; });
    if (!d) throw new Error('Deal not found.');
    update_('Deals', d._row, rec);
    const old = read_('Deal_Items').filter(function (x) { return x.Deal_ID === id; }).map(function (x) { return x._row; });
    if (old.length) deleteRows_('Deal_Items', old);
  } else {
    id = genId_('DL');
    append_('Deals', [Object.assign({ Deal_ID: id }, rec)]);
  }
  append_('Deal_Items', Object.keys(merged).map(function (k) { return { Deal_ID: id, Item_ID: k, Qty: merged[k] }; }));
  return { boot: boot_(ctx) };
}
function deleteDeal_(p, ctx) {
  const d = read_('Deals').find(function (x) { return x.Deal_ID === p.id; });
  if (!d) throw new Error('Deal not found.');
  if (read_('Order_Details').some(function (x) { return x.Type === 'Deal' && x.Ref_ID === p.id; })) {
    update_('Deals', d._row, { Active: 'No' });
    return { boot: boot_(ctx), note: 'This deal has sales history, so it was made Inactive instead of deleted.' };
  }
  deleteRows_('Deals', [d._row]);
  const old = read_('Deal_Items').filter(function (x) { return x.Deal_ID === p.id; }).map(function (x) { return x._row; });
  if (old.length) deleteRows_('Deal_Items', old);
  return { boot: boot_(ctx) };
}

/* ================================= ORDERS ================================== */
function pricing_(subtotal, discount, discType, taxPct) {
  let disc = num_(discount);
  if (discType === '%') disc = subtotal * Math.min(Math.max(disc, 0), 100) / 100;
  disc = r2_(Math.min(Math.max(disc, 0), subtotal));
  const tax = r2_((subtotal - disc) * Math.max(num_(taxPct), 0) / 100);
  return { subtotal: r2_(subtotal), discount: disc, tax: tax, total: r2_(subtotal - disc + tax) };
}
function shortages_(M, use, branchId, reserved) {
  if (yes_(settings_().Allow_Negative_Stock)) return [];
  const stock = stockOf_(branchId), out = [];
  Object.keys(use).forEach(function (mid) {
    const have = r4_((stock[mid] ? stock[mid].qty : 0) - ((reserved && reserved[mid]) || 0));
    const need = r4_(use[mid]);
    if (need > have + EPS) out.push('• ' + M.mats[mid].name + ': ' + need + ' ' + M.mats[mid].unit + ' needed, ' + Math.max(have, 0) + ' ' + M.mats[mid].unit + ' available');
  });
  return out;
}
function reserved_(M, branchId, exceptOrder) {
  const pend = {};
  read_('Orders').forEach(function (o) { if (o.Status === 'Pending' && o.Branch_ID === branchId && o.Order_ID !== exceptOrder) pend[o.Order_ID] = 1; });
  const res = {};
  read_('Order_Details').forEach(function (d) { if (pend[d.Order_ID]) lineUsage_(M, d.Type, d.Ref_ID, num_(d.Qty), res); });
  return res;
}

/**
 * p = { orderType, tableNo, customer, phone, note, lines:[{type:'Item'|'Deal', id, qty}],
 *       payNow?, discount?, discType?, payMethod?, paidAmount? }
 */
function createOrder_(p, ctx) {
  const bid = needBranch_(ctx);
  if (!p.lines || !p.lines.length) throw new Error('Cart is empty.');
  const M = salesModel_();
  const orderId = genId_('ORD'), details = [], use = {};
  let sub = 0;
  p.lines.forEach(function (l) {
    const qty = num_(l.qty), type = l.type === 'Deal' ? 'Deal' : 'Item';
    const src = type === 'Deal' ? M.deals[l.id] : M.menu[l.id];
    if (!src || qty <= 0 || !yes_(src.Active)) throw new Error('The order has an invalid or inactive item. Please refresh.');
    const price = num_(src.Selling_Price), s = r2_(price * qty);
    sub += s;
    lineUsage_(M, type, l.id, qty, use);
    details.push({ Detail_ID: genId_('DTL'), Order_ID: orderId, Type: type, Ref_ID: l.id,
      Name: type === 'Deal' ? str_(src.Deal_Name) : str_(src.Item_Name), Qty: qty, Price: price, Subtotal: s, Cost: '' });
  });
  const short = shortages_(M, use, bid, reserved_(M, bid, ''));
  if (short.length) throw new Error('Not enough stock for this order:\n' + short.join('\n') + '\n(Stock needed by pending orders is reserved.)');

  const brs = read_('Branches'), br = brs.find(function (b) { return b.Branch_ID === bid; });
  const n = Math.max(num_(br.Next_Order_No), 1001);
  update_('Branches', br._row, { Next_Order_No: n + 1 });
  const orderNo = (str_(br.Branch_Code) || 'ORD') + '-' + n;
  const pr = pricing_(sub, 0, '', settings_().Tax_Percent);
  append_('Orders', [{ Order_ID: orderId, Order_No: orderNo, Branch_ID: bid, Date: now_(), Order_Type: str_(p.orderType) || 'Dine-In',
    Table_No: str_(p.tableNo), Customer: str_(p.customer), Phone: str_(p.phone), Subtotal: pr.subtotal, Discount: 0, Tax: pr.tax,
    Total: pr.total, Cost: '', Status: 'Pending', Pay_Method: '', Paid_Amount: '', Change_Due: '', Order_Taker: str_(ctx.user.Username),
    Cashier: '', Paid_At: '', Note: str_(p.note) }]);
  append_('Order_Details', details);
  if (p.payNow) {
    if (!can_(ctx.user, 'cashier')) throw new Error('You do not have permission to take payments.');
    const r = payOrder_({ orderId: orderId, discount: p.discount, discType: p.discType, payMethod: p.payMethod, paidAmount: p.paidAmount }, ctx);
    r.orderNo = orderNo;
    return r;
  }
  return { orderNo: orderNo, boot: boot_(ctx) };
}

/** p = { orderId, discount, discType ('%'|'Rs'), payMethod, paidAmount } */
function payOrder_(p, ctx) {
  const order = read_('Orders').find(function (o) { return o.Order_ID === p.orderId; });
  if (!order) throw new Error('Order not found.');
  if (order.Status !== 'Pending') throw new Error('This order is already ' + order.Status + '.');
  if (ctx.user.Role !== 'Admin' && str_(ctx.user.Branch_ID) && order.Branch_ID !== str_(ctx.user.Branch_ID)) throw new Error('This order belongs to another branch.');
  const method = str_(p.payMethod) || 'Cash';
  const sess = openSessionOf_(ctx.user.User_ID);
  if (sess && sess.Branch_ID !== order.Branch_ID) throw new Error('Your cash drawer is open in another branch. Close it first.');
  if (!sess && ctx.user.Role === 'Cashier' && yes_(settings_().Require_Cash_Session)) throw new Error('Open your cash drawer (Cash Drawer page) before taking payments.');
  const details = read_('Order_Details').filter(function (d) { return d.Order_ID === order.Order_ID; });
  const M = salesModel_();
  const pr = pricing_(num_(order.Subtotal), p.discount, p.discType, settings_().Tax_Percent);
  const paid = p.paidAmount === '' || p.paidAmount == null ? pr.total : r2_(num_(p.paidAmount));
  if (method !== 'Credit' && paid + EPS < pr.total) throw new Error('Received amount is less than the total (' + pr.total + ').');

  // deduct stock line by line so each line gets its own cost
  const bk = book_(ctx.user), date = now_();
  let cost = 0;
  const lineCost = {};
  details.forEach(function (d) {
    const use = lineUsage_(M, d.Type, d.Ref_ID, num_(d.Qty), {});
    let c = 0;
    Object.keys(use).forEach(function (mid) {
      const rate = bk.move({ branch: order.Branch_ID, mat: mid, qty: -use[mid], type: 'SALE', ref: order.Order_ID, note: order.Order_No + ' ' + d.Name, date: date });
      c += use[mid] * num_(rate);
    });
    lineCost[d._row] = r2_(c); cost += c;
  });
  bk.commit();
  Object.keys(lineCost).forEach(function (row) { update_('Order_Details', Number(row), { Cost: lineCost[row] }); });
  update_('Orders', order._row, { Discount: pr.discount, Tax: pr.tax, Total: pr.total, Cost: r2_(cost), Status: 'Paid', Pay_Method: method,
    Paid_Amount: paid, Change_Due: r2_(Math.max(paid - pr.total, 0)), Cashier: str_(ctx.user.Username), Paid_At: date, Session_ID: sess ? sess.Session_ID : '' });
  const receipt = ordersList_(function (o) { return o.Order_ID === order.Order_ID; })[0];
  return { receipt: receipt, boot: boot_(ctx) };
}
function cancelOrder_(p, ctx) {
  const o = read_('Orders').find(function (x) { return x.Order_ID === p.orderId; });
  if (!o || o.Status !== 'Pending') throw new Error('Only pending orders can be cancelled.');
  update_('Orders', o._row, { Status: 'Cancelled', Cashier: str_(ctx.user.Username), Note: str_(o.Note) + (p.reason ? ' [Cancel: ' + str_(p.reason) + ']' : '') });
  return { boot: boot_(ctx) };
}
/** Void a PAID order: stock comes back, sale is removed from reports. */
function voidOrder_(p, ctx) {
  const o = read_('Orders').find(function (x) { return x.Order_ID === p.orderId; });
  if (!o || o.Status !== 'Paid') throw new Error('Only paid orders can be voided.');
  if (!str_(p.reason)) throw new Error('Enter a reason for the void.');
  const moves = read_('Stock_Moves').filter(function (m) { return m.Ref_ID === o.Order_ID && m.Type === 'SALE'; });
  const bk = book_(ctx.user);
  moves.forEach(function (m) { bk.unmove(m); });
  bk.commit();
  if (moves.length) deleteRows_('Stock_Moves', moves.map(function (m) { return m._row; }));
  update_('Orders', o._row, { Status: 'Void', Note: str_(o.Note) + ' [Void by ' + ctx.user.Username + ': ' + str_(p.reason) + ']' });
  return { ok: true };
}
function ordersList_(filter) {
  const orders = read_('Orders').filter(filter);
  if (!orders.length) return [];
  const ids = {};
  orders.forEach(function (o) { ids[o.Order_ID] = 1; });
  const det = groupBy_(read_('Order_Details').filter(function (d) { return ids[d.Order_ID]; }), 'Order_ID');
  const br = keyBy_(read_('Branches'), 'Branch_ID');
  return orders.map(function (o) {
    return {
      id: o.Order_ID, no: str_(o.Order_No), branchId: o.Branch_ID, branch: br[o.Branch_ID] ? str_(br[o.Branch_ID].Branch_Name) : '',
      date: o.Date, type: str_(o.Order_Type), table: str_(o.Table_No), customer: str_(o.Customer), phone: str_(o.Phone),
      subtotal: num_(o.Subtotal), discount: num_(o.Discount), tax: num_(o.Tax), total: num_(o.Total), cost: num_(o.Cost),
      status: o.Status, method: str_(o.Pay_Method), paid: num_(o.Paid_Amount), change: num_(o.Change_Due),
      taker: str_(o.Order_Taker), cashier: str_(o.Cashier), paidAt: o.Paid_At, note: str_(o.Note),
      lines: (det[o.Order_ID] || []).map(function (d) { return { type: d.Type, name: str_(d.Name), qty: num_(d.Qty), price: num_(d.Price), subtotal: num_(d.Subtotal) }; })
    };
  });
}
/** p = { from, to, status? } */
function getOrders_(p, ctx) {
  const from = (isDate_(p.from) ? p.from : today_()) + ' 00:00:00', to = (isDate_(p.to) ? p.to : today_()) + ' 23:59:59';
  return ordersList_(function (o) {
    return (ctx.branchId === 'ALL' || o.Branch_ID === ctx.branchId) && o.Date >= from && o.Date <= to && (!p.status || o.Status === p.status);
  }).reverse().slice(0, 1000);
}

/* ============================ PURCHASE BILLS =============================== */
/** p = { from, to, vendorId? } */
function getBills_(p, ctx) {
  const from = isDate_(p.from) ? p.from : '0000-00-00', to = isDate_(p.to) ? p.to : '9999-12-31';
  const mats = keyBy_(read_('Materials'), 'Material_ID'), vend = keyBy_(read_('Vendors'), 'Vendor_ID'), br = keyBy_(read_('Branches'), 'Branch_ID');
  const lines = groupBy_(read_('Purchase_Lines'), 'Bill_ID');
  const paidBy = {};
  read_('Vendor_Payments').forEach(function (x) { if (x.Bill_ID) paidBy[x.Bill_ID] = (paidBy[x.Bill_ID] || 0) + num_(x.Amount); });
  return read_('Purchase_Bills').filter(function (b) {
    const d = dateOnly_(b.Bill_Date);
    return (ctx.branchId === 'ALL' || b.Branch_ID === ctx.branchId) && d >= from && d <= to && (!p.vendorId || b.Vendor_ID === p.vendorId);
  }).map(function (b) {
    return { id: b.Bill_ID, billNo: str_(b.Bill_No), branchId: b.Branch_ID, branch: br[b.Branch_ID] ? str_(br[b.Branch_ID].Branch_Name) : '',
      vendorId: b.Vendor_ID, vendor: vend[b.Vendor_ID] ? str_(vend[b.Vendor_ID].Vendor_Name) : '?', date: dateOnly_(b.Bill_Date),
      total: num_(b.Total), paidWithBill: r2_(paidBy[b.Bill_ID] || 0), note: str_(b.Note), by: str_(b.Created_By), at: b.Created_At,
      lines: (lines[b.Bill_ID] || []).map(function (l) {
        const m = mats[l.Material_ID];
        return { materialId: l.Material_ID, material: m ? str_(m.Material_Name) : '(deleted)', qty: num_(l.Qty), unit: str_(l.Unit),
          qtyStock: num_(l.Qty_Stock), stockUnit: m ? str_(m.Unit) : '', rate: num_(l.Rate), amount: num_(l.Amount) };
      }) };
  }).sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : (a.at < b.at ? 1 : -1); }).slice(0, 500);
}

/**
 * Save / edit a purchase bill. Stock goes into the CURRENT branch.
 * p = { id?, billNo, vendorId, date, note, lines:[{materialId, qty, unit, amount}], paidNow?, payMethod? }
 */
function saveBill_(p, ctx) {
  const bid = needBranch_(ctx);
  const vendors = keyBy_(read_('Vendors'), 'Vendor_ID');
  if (!vendors[p.vendorId]) throw new Error('Select a vendor.');
  if (!isDate_(p.date)) throw new Error('Select the bill date.');
  if (!p.lines || !p.lines.length) throw new Error('Add at least one line to the bill.');
  const billNo = str_(p.billNo);
  const bills = read_('Purchase_Bills');
  const editing = p.id ? bills.find(function (b) { return b.Bill_ID === p.id; }) : null;
  if (p.id && !editing) throw new Error('Bill not found.');
  if (editing && editing.Branch_ID !== bid) throw new Error('This bill belongs to another branch. Select that branch at the top.');
  if (billNo && bills.some(function (b) { return b.Bill_ID !== p.id && up_(b.Bill_No) === up_(billNo) && b.Vendor_ID === p.vendorId; }))
    throw new Error('Bill # ' + billNo + ' of this vendor is already saved.');

  const units = units_(), mats = keyBy_(read_('Materials'), 'Material_ID');
  const bk = book_(ctx.user);
  let oldMoves = [];
  if (editing) {
    oldMoves = read_('Stock_Moves').filter(function (m) { return m.Ref_ID === p.id && m.Type === 'PURCHASE'; });
    oldMoves.forEach(function (m) { bk.unmove(m); });
  }
  const billId = editing ? p.id : genId_('BIL');
  const date = stamp_(p.date);
  const newLines = [];
  let total = 0;
  p.lines.forEach(function (l, i) {
    const m = mats[l.materialId], n = 'Line ' + (i + 1);
    if (!m) throw new Error(n + ': select a material.');
    const qty = num_(l.qty), amount = num_(l.amount);
    if (qty <= 0) throw new Error(n + ' (' + m.Material_Name + '): quantity must be more than 0.');
    if (amount < 0) throw new Error(n + ' (' + m.Material_Name + '): amount cannot be negative.');
    const unit = up_(l.unit) || up_(m.Unit);
    let f;
    try { f = unitFactor_(units, unit, m.Unit); } catch (e) { throw new Error(n + ' (' + m.Material_Name + '): ' + e.message); }
    const qs = r4_(qty * f);
    if (qs <= 0) throw new Error(n + ': quantity is too small.');
    const rate = r6_(amount / qs);
    bk.move({ branch: bid, mat: l.materialId, qty: qs, rate: rate, type: 'PURCHASE', ref: billId, note: (billNo ? 'Bill ' + billNo + ' ' : '') + str_(vendors[p.vendorId].Vendor_Name), date: date });
    total += amount;
    newLines.push({ Line_ID: genId_('PL'), Bill_ID: billId, Material_ID: l.materialId, Qty: qty, Unit: unit, Qty_Stock: qs, Rate: rate, Amount: r2_(amount) });
  });
  const paidNow = r2_(num_(p.paidNow));
  if (!editing && paidNow > total + EPS) throw new Error('Paid amount is more than the bill total.');
  bk.commit();   // throws (and nothing is written) when stock would go negative

  if (oldMoves.length) deleteRows_('Stock_Moves', oldMoves.map(function (m) { return m._row; }));
  if (editing) {
    const ol = read_('Purchase_Lines').filter(function (x) { return x.Bill_ID === p.id; }).map(function (x) { return x._row; });
    if (ol.length) deleteRows_('Purchase_Lines', ol);
    update_('Purchase_Bills', editing._row, { Bill_No: billNo, Vendor_ID: p.vendorId, Bill_Date: p.date, Total: r2_(total), Note: str_(p.note) });
    read_('Vendor_Payments').forEach(function (x) { if (x.Bill_ID === p.id && x.Vendor_ID !== p.vendorId) update_('Vendor_Payments', x._row, { Vendor_ID: p.vendorId }); });
  } else {
    append_('Purchase_Bills', [{ Bill_ID: billId, Bill_No: billNo, Branch_ID: bid, Vendor_ID: p.vendorId, Bill_Date: p.date, Total: r2_(total),
      Note: str_(p.note), Created_By: str_(ctx.user.Username), Created_At: now_() }]);
    if (paidNow > 0) append_('Vendor_Payments', [{ Payment_ID: genId_('PAY'), Vendor_ID: p.vendorId, Branch_ID: bid, Pay_Date: p.date, Amount: paidNow,
      Method: str_(p.payMethod) || 'Cash', Reference: billNo, Bill_ID: billId, Note: 'Paid with bill', Created_By: str_(ctx.user.Username), Created_At: now_() }]);
  }
  append_('Purchase_Lines', newLines);
  return { id: billId, boot: boot_(ctx) };
}
function deleteBill_(p, ctx) {
  const b = read_('Purchase_Bills').find(function (x) { return x.Bill_ID === p.id; });
  if (!b) throw new Error('Bill not found.');
  if (ctx.user.Role !== 'Admin' && str_(ctx.user.Branch_ID) && b.Branch_ID !== str_(ctx.user.Branch_ID)) throw new Error('This bill belongs to another branch.');
  const moves = read_('Stock_Moves').filter(function (m) { return m.Ref_ID === p.id && m.Type === 'PURCHASE'; });
  const bk = book_(ctx.user);
  moves.forEach(function (m) { bk.unmove(m); });
  bk.commit();
  if (moves.length) deleteRows_('Stock_Moves', moves.map(function (m) { return m._row; }));
  const pl = read_('Purchase_Lines').filter(function (x) { return x.Bill_ID === p.id; }).map(function (x) { return x._row; });
  if (pl.length) deleteRows_('Purchase_Lines', pl);
  const pays = read_('Vendor_Payments').filter(function (x) { return x.Bill_ID === p.id; }).map(function (x) { return x._row; });
  if (pays.length) deleteRows_('Vendor_Payments', pays);
  deleteRows_('Purchase_Bills', [read_('Purchase_Bills').find(function (x) { return x.Bill_ID === p.id; })._row]);
  return { boot: boot_(ctx) };
}

/* ======================= ACCOUNTS: VENDORS & LEDGER ======================== */
function vendorsWithBalance_() {
  const billed = {}, paid = {};
  read_('Purchase_Bills').forEach(function (b) { billed[b.Vendor_ID] = (billed[b.Vendor_ID] || 0) + num_(b.Total); });
  read_('Vendor_Payments').forEach(function (x) { paid[x.Vendor_ID] = (paid[x.Vendor_ID] || 0) + num_(x.Amount); });
  return read_('Vendors').map(function (v) {
    const ob = num_(v.Opening_Balance), b = billed[v.Vendor_ID] || 0, pd = paid[v.Vendor_ID] || 0;
    return { id: v.Vendor_ID, name: str_(v.Vendor_Name), phone: str_(v.Phone), address: str_(v.Address), opening: ob, active: yes_(v.Active),
      note: str_(v.Note), billed: r2_(b), paid: r2_(pd), balance: r2_(ob + b - pd) };
  }).sort(function (a, b) { return a.name.localeCompare(b.name); });
}
function saveVendor_(p) {
  const name = str_(p.name);
  if (!name) throw new Error('Enter the vendor name.');
  const all = read_('Vendors');
  if (all.some(function (v) { return v.Vendor_ID !== p.id && low_(v.Vendor_Name) === low_(name); })) throw new Error('A vendor with this name already exists.');
  const rec = { Vendor_Name: name, Phone: str_(p.phone), Address: str_(p.address), Opening_Balance: r2_(num_(p.opening)),
    Active: p.active === false ? 'No' : 'Yes', Note: str_(p.note) };
  let id = p.id;
  if (id) {
    const v = all.find(function (x) { return x.Vendor_ID === id; });
    if (!v) throw new Error('Vendor not found.');
    update_('Vendors', v._row, rec);
  } else { id = genId_('VEN'); append_('Vendors', [Object.assign({ Vendor_ID: id }, rec)]); }
  return { id: id, vendors: vendorsWithBalance_() };
}
function deleteVendor_(p) {
  const v = read_('Vendors').find(function (x) { return x.Vendor_ID === p.id; });
  if (!v) throw new Error('Vendor not found.');
  if (read_('Purchase_Bills').some(function (b) { return b.Vendor_ID === p.id; }) || read_('Vendor_Payments').some(function (x) { return x.Vendor_ID === p.id; }))
    throw new Error('This vendor has bills or payments. Make it Inactive instead of deleting.');
  deleteRows_('Vendors', [v._row]);
  return { vendors: vendorsWithBalance_() };
}
/**
 * Vendor ledger. Credit = bill (we owe more), Debit = payment. Balance = payable to vendor.
 * p = { vendorId, from, to }
 */
function getLedger_(p) {
  const v = read_('Vendors').find(function (x) { return x.Vendor_ID === p.vendorId; });
  if (!v) throw new Error('Select a vendor.');
  const from = isDate_(p.from) ? p.from : '0000-00-00', to = isDate_(p.to) ? p.to : '9999-12-31';
  const br = keyBy_(read_('Branches'), 'Branch_ID');
  const rows = [];
  read_('Purchase_Bills').forEach(function (b) {
    if (b.Vendor_ID !== p.vendorId) return;
    rows.push({ date: dateOnly_(b.Bill_Date), at: str_(b.Created_At), type: 'Bill', ref: str_(b.Bill_No) || b.Bill_ID, id: b.Bill_ID,
      branch: br[b.Branch_ID] ? str_(br[b.Branch_ID].Branch_Name) : '', note: str_(b.Note), debit: 0, credit: num_(b.Total) });
  });
  read_('Vendor_Payments').forEach(function (x) {
    if (x.Vendor_ID !== p.vendorId) return;
    rows.push({ date: dateOnly_(x.Pay_Date), at: str_(x.Created_At) + 'z', type: 'Payment', ref: str_(x.Reference) || x.Payment_ID, id: x.Payment_ID,
      branch: br[x.Branch_ID] ? str_(br[x.Branch_ID].Branch_Name) : '', note: (str_(x.Method) + ' ' + str_(x.Note)).trim(), debit: num_(x.Amount), credit: 0 });
  });
  rows.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (a.at < b.at ? -1 : a.at > b.at ? 1 : 0); });
  let bal = num_(v.Opening_Balance);
  const out = [];
  let opening = bal, tD = 0, tC = 0;
  rows.forEach(function (r) {
    bal = r2_(bal + r.credit - r.debit);
    if (r.date < from) { opening = bal; return; }
    if (r.date > to) return;
    tD += r.debit; tC += r.credit;
    r.balance = bal; delete r.at;
    out.push(r);
  });
  return { vendor: str_(v.Vendor_Name), phone: str_(v.Phone), opening: r2_(opening), rows: out, debit: r2_(tD), credit: r2_(tC),
    closing: r2_(opening + tC - tD) };
}
/** p = { id?, vendorId, date, amount, method, reference, note } */
function savePayment_(p, ctx) {
  const bid = ctx.branchId === 'ALL' ? (str_(ctx.user.Branch_ID) || read_('Branches')[0].Branch_ID) : ctx.branchId;
  if (!read_('Vendors').some(function (v) { return v.Vendor_ID === p.vendorId; })) throw new Error('Select a vendor.');
  if (!isDate_(p.date)) throw new Error('Select a date.');
  const amt = r2_(num_(p.amount));
  if (amt <= 0) throw new Error('Amount must be more than 0.');
  const rec = { Vendor_ID: p.vendorId, Pay_Date: p.date, Amount: amt, Method: str_(p.method) || 'Cash', Reference: str_(p.reference), Note: str_(p.note) };
  if (p.id) {
    const x = read_('Vendor_Payments').find(function (y) { return y.Payment_ID === p.id; });
    if (!x) throw new Error('Payment not found.');
    update_('Vendor_Payments', x._row, rec);
  } else {
    append_('Vendor_Payments', [Object.assign({ Payment_ID: genId_('PAY'), Branch_ID: bid, Bill_ID: '', Created_By: str_(ctx.user.Username), Created_At: now_() }, rec)]);
  }
  return { vendors: vendorsWithBalance_() };
}
function deletePayment_(p) {
  const x = read_('Vendor_Payments').find(function (y) { return y.Payment_ID === p.id; });
  if (!x) throw new Error('Payment not found.');
  deleteRows_('Vendor_Payments', [x._row]);
  return { vendors: vendorsWithBalance_() };
}
function getPayments_(p, ctx) {
  const from = isDate_(p.from) ? p.from : '0000-00-00', to = isDate_(p.to) ? p.to : '9999-12-31';
  const vend = keyBy_(read_('Vendors'), 'Vendor_ID'), br = keyBy_(read_('Branches'), 'Branch_ID');
  return read_('Vendor_Payments').filter(function (x) {
    const d = dateOnly_(x.Pay_Date);
    return (ctx.branchId === 'ALL' || x.Branch_ID === ctx.branchId) && d >= from && d <= to && (!p.vendorId || x.Vendor_ID === p.vendorId);
  }).map(function (x) {
    return { id: x.Payment_ID, vendorId: x.Vendor_ID, vendor: vend[x.Vendor_ID] ? str_(vend[x.Vendor_ID].Vendor_Name) : '?', date: dateOnly_(x.Pay_Date),
      amount: num_(x.Amount), method: str_(x.Method), reference: str_(x.Reference), billId: str_(x.Bill_ID), note: str_(x.Note),
      branch: br[x.Branch_ID] ? str_(br[x.Branch_ID].Branch_Name) : '', by: str_(x.Created_By) };
  }).sort(function (a, b) { return a.date < b.date ? 1 : -1; });
}

/* ================================ EXPENSES ================================= */
function saveExpense_(p, ctx) {
  const bid = needBranch_(ctx);
  if (!isDate_(p.date)) throw new Error('Select a date.');
  const amt = r2_(num_(p.amount));
  if (amt <= 0) throw new Error('Amount must be more than 0.');
  if (!str_(p.category)) throw new Error('Select a category.');
  const rec = { Exp_Date: p.date, Category: str_(p.category), Amount: amt, Method: str_(p.method) || 'Cash', Paid_To: str_(p.paidTo), Note: str_(p.note) };
  if (p.id) {
    const x = read_('Expenses').find(function (y) { return y.Expense_ID === p.id; });
    if (!x) throw new Error('Expense not found.');
    update_('Expenses', x._row, rec);
  } else append_('Expenses', [Object.assign({ Expense_ID: genId_('EXP'), Branch_ID: bid, Created_By: str_(ctx.user.Username), Created_At: now_() }, rec)]);
  return { ok: true };
}
function deleteExpense_(p) {
  const x = read_('Expenses').find(function (y) { return y.Expense_ID === p.id; });
  if (!x) throw new Error('Expense not found.');
  deleteRows_('Expenses', [x._row]);
  return { ok: true };
}
function getExpenses_(p, ctx) {
  const from = isDate_(p.from) ? p.from : today_(), to = isDate_(p.to) ? p.to : today_();
  const br = keyBy_(read_('Branches'), 'Branch_ID');
  return read_('Expenses').filter(function (x) {
    const d = dateOnly_(x.Exp_Date);
    return (ctx.branchId === 'ALL' || x.Branch_ID === ctx.branchId) && d >= from && d <= to;
  }).map(function (x) {
    return { id: x.Expense_ID, date: dateOnly_(x.Exp_Date), category: str_(x.Category), amount: num_(x.Amount), method: str_(x.Method),
      paidTo: str_(x.Paid_To), note: str_(x.Note), branch: br[x.Branch_ID] ? str_(br[x.Branch_ID].Branch_Name) : '', by: str_(x.Created_By) };
  }).sort(function (a, b) { return a.date < b.date ? 1 : -1; });
}

/* ================================= REPORTS ================================= */
/** p = { from, to }  ->  sales / profit summary for the selected branch (or ALL) */
function getReport_(p, ctx) {
  if (!isDate_(p.from) || !isDate_(p.to)) throw new Error('Select the dates.');
  if (p.from > p.to) throw new Error('Start date must be before the end date.');
  const from = p.from + ' 00:00:00', to = p.to + ' 23:59:59', bid = ctx.branchId;
  const inBr = function (b) { return bid === 'ALL' || b === bid; };
  const orders = read_('Orders').filter(function (o) { return inBr(o.Branch_ID) && o.Date >= from && o.Date <= to; });
  const paid = orders.filter(function (o) { return o.Status === 'Paid'; });
  const paidIds = {};
  let sales = 0, disc = 0, tax = 0, cost = 0, gross = 0;
  const methods = {}, types = {}, days = {};
  paid.forEach(function (o) {
    paidIds[o.Order_ID] = 1;
    sales += num_(o.Total); disc += num_(o.Discount); tax += num_(o.Tax); cost += num_(o.Cost); gross += num_(o.Subtotal);
    const m = str_(o.Pay_Method) || 'Cash';
    methods[m] = methods[m] || { name: m, count: 0, amount: 0 }; methods[m].count++; methods[m].amount += num_(o.Total);
    const t = str_(o.Order_Type) || 'Dine-In';
    types[t] = types[t] || { name: t, count: 0, amount: 0 }; types[t].count++; types[t].amount += num_(o.Total);
    const d = dateOnly_(o.Date);
    days[d] = days[d] || { date: d, orders: 0, sales: 0, cost: 0 }; days[d].orders++; days[d].sales += num_(o.Total); days[d].cost += num_(o.Cost);
  });
  const items = {};
  read_('Order_Details').forEach(function (d) {
    if (!paidIds[d.Order_ID]) return;
    const k = d.Type + '|' + d.Ref_ID;
    items[k] = items[k] || { name: str_(d.Name), type: d.Type, qty: 0, amount: 0, cost: 0 };
    items[k].qty += num_(d.Qty); items[k].amount += num_(d.Subtotal); items[k].cost += num_(d.Cost);
  });
  const exp = {}; let expTotal = 0;
  read_('Expenses').forEach(function (x) {
    const d = dateOnly_(x.Exp_Date);
    if (!inBr(x.Branch_ID) || d < p.from || d > p.to) return;
    exp[x.Category] = (exp[x.Category] || 0) + num_(x.Amount); expTotal += num_(x.Amount);
  });
  let purchases = 0, vpay = 0, wastage = 0;
  read_('Purchase_Bills').forEach(function (b) { const d = dateOnly_(b.Bill_Date); if (inBr(b.Branch_ID) && d >= p.from && d <= p.to) purchases += num_(b.Total); });
  read_('Vendor_Payments').forEach(function (x) { const d = dateOnly_(x.Pay_Date); if (inBr(x.Branch_ID) && d >= p.from && d <= p.to) vpay += num_(x.Amount); });
  read_('Stock_Moves').forEach(function (m) {
    if (inBr(m.Branch_ID) && m.Date >= from && m.Date <= to && (m.Type === 'WASTAGE' || m.Type === 'COUNT')) wastage -= num_(m.Value);
  });
  let overShort = 0, fines = 0;
  read_('Cash_Sessions').forEach(function (x) { const d = dateOnly_(x.Closed_At); if (x.Status === 'Closed' && inBr(x.Branch_ID) && d >= p.from && d <= p.to) overShort += num_(x.Difference); });
  read_('Staff_Ledger').forEach(function (x) { const d = dateOnly_(x.Entry_Date); if (inBr(x.Branch_ID) && d >= p.from && d <= p.to) fines += staffSign_(x.Type, 'income') * num_(x.Amount); });
  const rr = function (o) { Object.keys(o).forEach(function (k) { if (typeof o[k] === 'number') o[k] = r2_(o[k]); }); return o; };
  return {
    cashOverShort: r2_(overShort), cashierFines: r2_(fines),
    sales: r2_(sales), grossSales: r2_(gross), discount: r2_(disc), tax: r2_(tax), cost: r2_(cost),
    netSalesExTax: r2_(sales - tax),
    grossProfit: r2_(sales - tax - cost),
    grossMargin: sales - tax > 0 ? Math.round((sales - tax - cost) / (sales - tax) * 1000) / 10 : 0, expenses: r2_(expTotal), wastage: r2_(wastage),
    netProfit: r2_(sales - tax - cost - expTotal - wastage + overShort + fines),
    orders: orders.length, paidOrders: paid.length,
    cancelled: orders.filter(function (o) { return o.Status === 'Cancelled'; }).length,
    voided: orders.filter(function (o) { return o.Status === 'Void'; }).length,
    pending: orders.filter(function (o) { return o.Status === 'Pending'; }).length,
    avgTicket: paid.length ? r2_(sales / paid.length) : 0,
    purchases: r2_(purchases), vendorPayments: r2_(vpay),
    methods: Object.keys(methods).map(function (k) { return rr(methods[k]); }),
    types: Object.keys(types).map(function (k) { return rr(types[k]); }),
    days: Object.keys(days).sort().map(function (k) { return rr(days[k]); }),
    items: Object.keys(items).map(function (k) { return rr(items[k]); }).sort(function (a, b) { return b.amount - a.amount; }),
    expenseCats: Object.keys(exp).map(function (k) { return { name: k, amount: r2_(exp[k]) }; }).sort(function (a, b) { return b.amount - a.amount; })
  };
}
/** Stock report from the movement ledger: opening, in, out, closing for each material. p = { from, to } */
function getStockReport_(p, ctx) {
  if (!isDate_(p.from) || !isDate_(p.to)) throw new Error('Select the dates.');
  const from = p.from + ' 00:00:00', to = p.to + ' 23:59:59', bid = ctx.branchId;
  const R = {};
  read_('Stock_Moves').forEach(function (m) {
    if (bid !== 'ALL' && m.Branch_ID !== bid) return;
    if (m.Date > to) return;
    const r = R[m.Material_ID] = R[m.Material_ID] || { opening: 0, purchase: 0, transferIn: 0, sold: 0, wastage: 0, adjust: 0, transferOut: 0 };
    const q = num_(m.Qty);
    if (m.Date < from) { r.opening += q; return; }
    if (m.Type === 'PURCHASE' || m.Type === 'OPENING') r.purchase += q;
    else if (m.Type === 'TRANSFER_IN') r.transferIn += q;
    else if (m.Type === 'TRANSFER_OUT') r.transferOut -= q;
    else if (m.Type === 'SALE') r.sold -= q;
    else if (m.Type === 'WASTAGE') r.wastage -= q;
    else r.adjust += q;
  });
  const stock = stockOf_(bid);
  return read_('Materials').map(function (m) {
    const r = R[m.Material_ID] || { opening: 0, purchase: 0, transferIn: 0, sold: 0, wastage: 0, adjust: 0, transferOut: 0 };
    const closing = r.opening + r.purchase + r.transferIn - r.sold - r.wastage + r.adjust - r.transferOut;
    const avg = stock[m.Material_ID] ? stock[m.Material_ID].avg : 0;
    const o = { name: str_(m.Material_Name), category: str_(m.Category), unit: str_(m.Unit), closing: r4_(closing), value: r2_(closing * avg) };
    Object.keys(r).forEach(function (k) { o[k] = r4_(r[k]); });
    return o;
  }).sort(function (a, b) { return a.name.localeCompare(b.name); });
}

/* ============================ BALANCE SHEET ================================ */
/*
 * Company-wide balance sheet (all branches) as on a date.
 *  Cash / Bank   = opening balance + capital - drawings + sales received - vendor payments - expenses
 *                  (method "Cash" goes to Cash; Card, Online, Bank Transfer, Cheque ... go to Bank; "Credit" sales are receivable)
 *  Inventory     = value of all stock movements up to the date (weighted average cost)
 *  Payables      = vendor opening balances + purchase bills - vendor payments
 *  Tax payable   = tax collected on sales
 *  Equity        = opening balances (cash + bank + opening stock - vendor opening balances) + capital - drawings + profit to date
 */
function isCash_(m) { return low_(m || 'Cash') === 'cash'; }
function getBalanceSheet_(p) {
  const asOf = isDate_(p.asOf) ? p.asOf : today_(), end = asOf + ' 23:59:59', set = settings_();
  const oc = num_(set.Opening_Cash), ob = num_(set.Opening_Bank);
  let cashIn = 0, bankIn = 0, receivable = 0, tax = 0, sales = 0;
  read_('Orders').forEach(function (o) {
    if (o.Status !== 'Paid' || dateOnly_(o.Paid_At || o.Date) > asOf) return;
    const t = num_(o.Total);
    sales += t; tax += num_(o.Tax);
    if (low_(o.Pay_Method) === 'credit') receivable += t; else if (isCash_(o.Pay_Method)) cashIn += t; else bankIn += t;
  });
  let vpCash = 0, vpBank = 0;
  read_('Vendor_Payments').forEach(function (x) { if (dateOnly_(x.Pay_Date) > asOf) return; if (isCash_(x.Method)) vpCash += num_(x.Amount); else vpBank += num_(x.Amount); });
  let exCash = 0, exBank = 0, expenses = 0;
  read_('Expenses').forEach(function (x) { if (dateOnly_(x.Exp_Date) > asOf) return; expenses += num_(x.Amount); if (isCash_(x.Method)) exCash += num_(x.Amount); else exBank += num_(x.Amount); });
  let capital = 0, drawings = 0, capCash = 0, capBank = 0;
  read_('Capital_Entries').forEach(function (x) {
    if (dateOnly_(x.Entry_Date) > asOf) return;
    const a = num_(x.Amount), sign = x.Type === 'Drawing' ? -1 : 1;
    if (sign > 0) capital += a; else drawings += a;
    if (isCash_(x.Method)) capCash += sign * a; else capBank += sign * a;
  });
  let inventory = 0, openingStock = 0, cogs = 0, loss = 0;
  read_('Stock_Moves').forEach(function (m) {
    if (m.Date > end) return;
    const v = num_(m.Value);
    inventory += v;
    if (m.Type === 'OPENING') openingStock += v;
    else if (m.Type === 'SALE') cogs -= v;
    else if (m.Type === 'WASTAGE' || m.Type === 'COUNT') loss -= v;
  });
  let vendorOpening = 0, bills = 0;
  read_('Vendors').forEach(function (v) { vendorOpening += num_(v.Opening_Balance); });
  read_('Purchase_Bills').forEach(function (b) { if (dateOnly_(b.Bill_Date) <= asOf) bills += num_(b.Total); });
  let overShort = 0, fines = 0, staffRec = 0, recCash = 0, recBank = 0;
  read_('Cash_Sessions').forEach(function (x) { if (x.Status === 'Closed' && dateOnly_(x.Closed_At) <= asOf) overShort += num_(x.Difference); });
  read_('Staff_Ledger').forEach(function (x) {
    if (dateOnly_(x.Entry_Date) > asOf) return;
    const a = num_(x.Amount);
    fines += staffSign_(x.Type, 'income') * a;
    staffRec += staffSign_(x.Type, 'balance') * a;
    if (x.Type === 'Recovery') { if (isCash_(x.Method)) recCash += a; else recBank += a; }
  });
  const cash = oc + capCash + cashIn - vpCash - exCash + overShort + recCash, bank = ob + capBank + bankIn - vpBank - exBank + recBank;
  const payables = vendorOpening + bills - vpCash - vpBank;
  const profit = sales - tax - cogs - expenses - loss + overShort + fines;
  const openingEquity = oc + ob + openingStock - vendorOpening;
  const assets = cash + bank + receivable + staffRec + inventory, liab = payables + tax;
  const rounding = r2_(assets - liab - (openingEquity + capital - drawings + profit));
  const out = {
    asOf: asOf,
    assets: [['Cash in hand', cash], ['Bank / card / online', bank], ['Customer receivable (credit sales)', receivable], ['Cashier fines receivable', staffRec], ['Inventory (raw material at weighted average cost)', inventory]],
    liabilities: [['Vendor payables', payables], ['Tax payable', tax]],
    equity: [['Opening balance equity', openingEquity], ['Owner capital added', capital], ['Owner drawings', -drawings], ['Retained profit to date', profit]].concat(Math.abs(rounding) >= 0.01 ? [['Rounding (purchase rates)', rounding]] : []),
    profit: { sales: r2_(sales - tax), cogs: r2_(cogs), expenses: r2_(expenses), loss: r2_(loss), overShort: r2_(overShort), fines: r2_(fines), net: r2_(profit) }
  };
  ['assets', 'liabilities', 'equity'].forEach(function (k) { out[k] = out[k].map(function (r) { return { name: r[0], amount: r2_(r[1]) }; }); });
  out.totalAssets = r2_(assets); out.totalLiabilities = r2_(liab);
  out.totalEquity = r2_(out.equity.reduce(function (s, r) { return s + r.amount; }, 0));
  return out;
}
function getCapital_() {
  return read_('Capital_Entries').map(function (x) {
    return { id: x.Entry_ID, date: dateOnly_(x.Entry_Date), type: x.Type, amount: num_(x.Amount), method: str_(x.Method), note: str_(x.Note), by: str_(x.Created_By) };
  }).sort(function (a, b) { return a.date < b.date ? 1 : -1; });
}
/** p = { type: 'Capital'|'Drawing', date, amount, method, note } */
function saveCapital_(p, ctx) {
  if (['Capital', 'Drawing'].indexOf(p.type) === -1) throw new Error('Select Capital or Drawing.');
  if (!isDate_(p.date)) throw new Error('Select a date.');
  const amt = r2_(num_(p.amount));
  if (amt <= 0) throw new Error('Amount must be more than 0.');
  append_('Capital_Entries', [{ Entry_ID: genId_('CAP'), Entry_Date: p.date, Type: p.type, Amount: amt, Method: str_(p.method) || 'Cash', Note: str_(p.note),
    Created_By: str_(ctx.user.Username), Created_At: now_() }]);
  return { list: getCapital_() };
}
function deleteCapital_(p) {
  const x = read_('Capital_Entries').find(function (y) { return y.Entry_ID === p.id; });
  if (!x) throw new Error('Entry not found.');
  deleteRows_('Capital_Entries', [x._row]);
  return { list: getCapital_() };
}

/* ============================ CASH MANAGEMENT ============================== */
/*
 * A cashier OPENS the drawer with the notes in it, takes payments during the shift, records cash
 * paid in / paid out, and CLOSES it by counting notes again. The cashier never sees sales totals
 * or the expected cash (blind closing).
 *   Expected cash = opening + cash sales of the shift + paid in - paid out
 *   Difference    = counted - expected   (negative = SHORT, positive = EXCESS)
 *   Fine          = SHORT  x Short_Fine_Percent  /100   (default 100%)
 *                   EXCESS x Excess_Fine_Percent /100   (default 50%, all excess cash is still handed over)
 * Fines go to the cashier's account (Staff_Ledger). Admin records recoveries or waives them.
 */
function openSessionOf_(userId) {
  return read_('Cash_Sessions').find(function (x) { return x.User_ID === userId && x.Status === 'Open'; }) || null;
}
// how a staff ledger entry affects (income = P&L) or (balance = amount the cashier owes)
function staffSign_(type, what) {
  if (type === 'Fine') return 1;
  if (type === 'Waive') return -1;
  if (type === 'Recovery') return what === 'balance' ? -1 : 0;
  return 0;
}
function denoms_() { return list_(settings_().Denominations).map(Number).filter(function (n) { return n > 0; }).sort(function (a, b) { return b - a; }); }
function countNotes_(notes, coins) {
  let total = 0;
  const clean = {};
  denoms_().forEach(function (d) {
    const n = Math.floor(num_(notes && notes[d]));
    if (n < 0) throw new Error('Note count cannot be negative.');
    if (n) { clean[d] = n; total += n * d; }
  });
  const c = r2_(num_(coins));
  if (c < 0) throw new Error('Coins cannot be negative.');
  if (c) clean.coins = c;
  return { total: r2_(total + c), json: JSON.stringify(clean) };
}
function sessionTotals_(x) {
  let sales = 0, cin = 0, cout = 0;
  read_('Orders').forEach(function (o) { if (o.Session_ID === x.Session_ID && o.Status === 'Paid' && isCash_(o.Pay_Method)) sales += num_(o.Total); });
  read_('Cash_Moves').forEach(function (m) { if (m.Session_ID === x.Session_ID) { if (m.Type === 'In') cin += num_(m.Amount); else cout += num_(m.Amount); } });
  return { sales: r2_(sales), cin: r2_(cin), cout: r2_(cout), expected: r2_(num_(x.Opening_Cash) + sales + cin - cout) };
}
/** Cashier's own drawer: no sales figures are returned. */
function getDrawer_(p, ctx) {
  const x = openSessionOf_(ctx.user.User_ID);
  const br = keyBy_(read_('Branches'), 'Branch_ID');
  return {
    denominations: denoms_(),
    session: x ? { id: x.Session_ID, branch: br[x.Branch_ID] ? str_(br[x.Branch_ID].Branch_Name) : '', branchId: x.Branch_ID, openedAt: x.Opened_At,
      opening: num_(x.Opening_Cash), notes: JSON.parse(str_(x.Opening_Notes) || '{}'),
      moves: read_('Cash_Moves').filter(function (m) { return m.Session_ID === x.Session_ID; }).map(function (m) {
        return { date: m.Date, type: m.Type, purpose: str_(m.Purpose), amount: num_(m.Amount), note: str_(m.Note) };
      }) } : null,
    vendors: read_('Vendors').filter(function (v) { return yes_(v.Active); }).map(function (v) { return { id: v.Vendor_ID, name: str_(v.Vendor_Name) }; })
  };
}
/** p = { notes: {5000: n, 1000: n, ...}, coins } */
function openDrawer_(p, ctx) {
  const bid = needBranch_(ctx);
  if (openSessionOf_(ctx.user.User_ID)) throw new Error('Your cash drawer is already open.');
  const c = countNotes_(p.notes, p.coins);
  append_('Cash_Sessions', [{ Session_ID: genId_('CS'), Branch_ID: bid, User_ID: ctx.user.User_ID, Username: str_(ctx.user.Username),
    Opened_At: now_(), Opening_Cash: c.total, Opening_Notes: c.json, Status: 'Open' }]);
  return { drawer: getDrawer_(p, ctx), boot: boot_(ctx) };
}
/** p = { type: 'In'|'Out', purpose: 'Expense'|'Vendor'|'Float'|'Other', amount, category, vendorId, note } */
function cashMove_(p, ctx) {
  const x = openSessionOf_(ctx.user.User_ID);
  if (!x) throw new Error('Open your cash drawer first.');
  const type = p.type === 'In' ? 'In' : 'Out', amt = r2_(num_(p.amount));
  if (amt <= 0) throw new Error('Amount must be more than 0.');
  if (!str_(p.note) && p.purpose !== 'Vendor') throw new Error('Write a reason / note.');
  let ref = '', purpose = str_(p.purpose) || 'Other';
  if (type === 'Out' && purpose === 'Expense') {
    if (!str_(p.category)) throw new Error('Select an expense category.');
    ref = genId_('EXP');
    append_('Expenses', [{ Expense_ID: ref, Branch_ID: x.Branch_ID, Exp_Date: today_(), Category: str_(p.category), Amount: amt, Method: 'Cash',
      Paid_To: '', Note: 'Paid from cash drawer: ' + str_(p.note), Created_By: str_(ctx.user.Username), Created_At: now_() }]);
  } else if (type === 'Out' && purpose === 'Vendor') {
    const v = read_('Vendors').find(function (y) { return y.Vendor_ID === p.vendorId; });
    if (!v) throw new Error('Select a vendor.');
    ref = genId_('PAY');
    append_('Vendor_Payments', [{ Payment_ID: ref, Vendor_ID: v.Vendor_ID, Branch_ID: x.Branch_ID, Pay_Date: today_(), Amount: amt, Method: 'Cash',
      Reference: 'Cash drawer', Bill_ID: '', Note: str_(p.note), Created_By: str_(ctx.user.Username), Created_At: now_() }]);
    purpose = 'Vendor: ' + str_(v.Vendor_Name);
  }
  append_('Cash_Moves', [{ Move_ID: genId_('CM'), Session_ID: x.Session_ID, Branch_ID: x.Branch_ID, Date: now_(), Type: type, Purpose: purpose,
    Amount: amt, Ref_ID: ref, Note: str_(p.note), User: str_(ctx.user.Username) }]);
  return { drawer: getDrawer_(p, ctx) };
}
/**
 * Blind closing. p = { notes, coins, note, sessionId? }
 * A manager/admin can close another cashier's drawer by giving sessionId (they count the cash).
 */
function closeDrawer_(p, ctx) {
  let x;
  if (p.sessionId) {
    if (!can_(ctx.user, 'reports')) throw new Error('Only a manager or admin can close another drawer.');
    x = read_('Cash_Sessions').find(function (y) { return y.Session_ID === p.sessionId && y.Status === 'Open'; });
  } else x = openSessionOf_(ctx.user.User_ID);
  if (!x) throw new Error('No open cash drawer.');
  const c = countNotes_(p.notes, p.coins), t = sessionTotals_(x), set = settings_();
  const diff = r2_(c.total - t.expected);
  const fine = diff < 0 ? r2_(-diff * num_(set.Short_Fine_Percent) / 100) : r2_(diff * num_(set.Excess_Fine_Percent) / 100);
  const date = now_();
  update_('Cash_Sessions', x._row, { Status: 'Closed', Closed_At: date, Closed_By: str_(ctx.user.Username), Cash_Sales: t.sales, Cash_In: t.cin, Cash_Out: t.cout,
    Expected_Cash: t.expected, Counted_Cash: c.total, Closing_Notes: c.json, Difference: diff, Fine: fine, Note: str_(p.note) });
  if (fine > 0) append_('Staff_Ledger', [{ Entry_ID: genId_('SL'), User_ID: x.User_ID, Branch_ID: x.Branch_ID, Entry_Date: date.substring(0, 10), Type: 'Fine',
    Amount: fine, Method: '', Ref_ID: x.Session_ID, Note: (diff < 0 ? 'Cash short ' : 'Cash excess ') + Math.abs(diff) + ' at closing', Created_By: 'System', Created_At: date }]);
  const res = { closed: true, counted: c.total, boot: boot_(ctx) };
  if (can_(ctx.user, 'reports')) { res.expected = t.expected; res.difference = diff; res.fine = fine; }   // cashiers do not see these
  return res;
}
/** p = { from, to, status? } */
function getSessions_(p, ctx) {
  const from = isDate_(p.from) ? p.from : today_(), to = isDate_(p.to) ? p.to : today_();
  const br = keyBy_(read_('Branches'), 'Branch_ID');
  return read_('Cash_Sessions').filter(function (x) {
    const d = dateOnly_(x.Opened_At);
    return (ctx.branchId === 'ALL' || x.Branch_ID === ctx.branchId) && (x.Status === 'Open' || (d >= from && d <= to)) && (!p.status || x.Status === p.status);
  }).map(function (x) {
    const t = x.Status === 'Open' ? sessionTotals_(x) : { sales: num_(x.Cash_Sales), cin: num_(x.Cash_In), cout: num_(x.Cash_Out), expected: num_(x.Expected_Cash) };
    return { id: x.Session_ID, branch: br[x.Branch_ID] ? str_(br[x.Branch_ID].Branch_Name) : '', cashier: str_(x.Username), status: x.Status,
      openedAt: x.Opened_At, closedAt: x.Closed_At, closedBy: str_(x.Closed_By), opening: num_(x.Opening_Cash), sales: t.sales, cashIn: t.cin, cashOut: t.cout,
      expected: t.expected, counted: x.Status === 'Closed' ? num_(x.Counted_Cash) : null, difference: x.Status === 'Closed' ? num_(x.Difference) : null,
      fine: num_(x.Fine), note: str_(x.Note), openingNotes: JSON.parse(str_(x.Opening_Notes) || '{}'), closingNotes: JSON.parse(str_(x.Closing_Notes) || '{}'),
      moves: read_('Cash_Moves').filter(function (m) { return m.Session_ID === x.Session_ID; }).map(function (m) { return { date: m.Date, type: m.Type, purpose: str_(m.Purpose), amount: num_(m.Amount), note: str_(m.Note) }; }) };
  }).sort(function (a, b) { return a.openedAt < b.openedAt ? 1 : -1; });
}
function staffBalance_(userId) {
  let fines = 0, rec = 0, waived = 0;
  read_('Staff_Ledger').forEach(function (x) {
    if (x.User_ID !== userId) return;
    if (x.Type === 'Fine') fines += num_(x.Amount); else if (x.Type === 'Recovery') rec += num_(x.Amount); else if (x.Type === 'Waive') waived += num_(x.Amount);
  });
  return { fines: r2_(fines), recovered: r2_(rec), waived: r2_(waived), balance: r2_(fines - rec - waived) };
}
function getStaffAccounts_() {
  const br = keyBy_(read_('Branches'), 'Branch_ID');
  const sess = {};
  read_('Cash_Sessions').forEach(function (x) {
    const s = sess[x.User_ID] = sess[x.User_ID] || { shifts: 0, short: 0, excess: 0 };
    if (x.Status !== 'Closed') return;
    s.shifts++;
    if (num_(x.Difference) < 0) s.short += -num_(x.Difference); else s.excess += num_(x.Difference);
  });
  return read_('Users').filter(function (u) { return u.Role === 'Cashier' || sess[u.User_ID]; }).map(function (u) {
    const s = sess[u.User_ID] || { shifts: 0, short: 0, excess: 0 };
    return Object.assign({ userId: u.User_ID, username: str_(u.Username), name: str_(u.Full_Name), role: u.Role, branch: br[u.Branch_ID] ? str_(br[u.Branch_ID].Branch_Name) : 'All',
      shifts: s.shifts, short: r2_(s.short), excess: r2_(s.excess) }, staffBalance_(u.User_ID));
  });
}
/** p = { userId? } : without userId (or without permission) a user sees only their own account. */
function getStaffLedger_(p, ctx) {
  const uid = p.userId && can_(ctx.user, 'reports') ? p.userId : ctx.user.User_ID;
  const u = read_('Users').find(function (x) { return x.User_ID === uid; });
  if (!u) throw new Error('User not found.');
  let bal = 0;
  const rows = read_('Staff_Ledger').filter(function (x) { return x.User_ID === uid; })
    .sort(function (a, b) { return str_(a.Created_At) < str_(b.Created_At) ? -1 : 1; })
    .map(function (x) {
      bal = r2_(bal + staffSign_(x.Type, 'balance') * num_(x.Amount));
      return { date: dateOnly_(x.Entry_Date), type: x.Type, amount: num_(x.Amount), method: str_(x.Method), note: str_(x.Note), by: str_(x.Created_By), balance: bal };
    });
  return Object.assign({ username: str_(u.Username), name: str_(u.Full_Name), rows: rows.reverse() }, staffBalance_(uid));
}
/** p = { userId, type: 'Fine'|'Recovery'|'Waive', date, amount, method, note } */
function saveStaffEntry_(p, ctx) {
  const u = read_('Users').find(function (x) { return x.User_ID === p.userId; });
  if (!u) throw new Error('Select a user.');
  if (['Fine', 'Recovery', 'Waive'].indexOf(p.type) === -1) throw new Error('Select an entry type.');
  if (!isDate_(p.date)) throw new Error('Select a date.');
  const amt = r2_(num_(p.amount));
  if (amt <= 0) throw new Error('Amount must be more than 0.');
  if (p.type !== 'Fine' && amt > staffBalance_(u.User_ID).balance + EPS) throw new Error('Amount is more than the cashier\'s balance.');
  const bid = str_(u.Branch_ID) || (ctx.branchId !== 'ALL' ? ctx.branchId : read_('Branches')[0].Branch_ID);
  append_('Staff_Ledger', [{ Entry_ID: genId_('SL'), User_ID: u.User_ID, Branch_ID: bid, Entry_Date: p.date, Type: p.type, Amount: amt,
    Method: p.type === 'Recovery' ? (str_(p.method) || 'Cash') : '', Ref_ID: '', Note: str_(p.note), Created_By: str_(ctx.user.Username), Created_At: now_() }]);
  return getStaffLedger_({ userId: u.User_ID }, ctx);
}

/* ============================ ADMIN: SETTINGS ============================== */
function saveBranch_(p, ctx) {
  const name = str_(p.name), code = up_(p.code).replace(/[^A-Z0-9]/g, '');
  if (!name || !code) throw new Error('Enter branch name and code (example: MAIN, DHA).');
  const all = read_('Branches');
  if (all.some(function (b) { return b.Branch_ID !== p.id && up_(b.Branch_Code) === code; })) throw new Error('This branch code already exists.');
  const rec = { Branch_Code: code, Branch_Name: name, Address: str_(p.address), Phone: str_(p.phone), Active: p.active === false ? 'No' : 'Yes' };
  if (p.id) {
    const b = all.find(function (x) { return x.Branch_ID === p.id; });
    if (!b) throw new Error('Branch not found.');
    if (p.active === false && all.filter(function (x) { return yes_(x.Active); }).length <= 1 && yes_(b.Active)) throw new Error('At least one branch must stay active.');
    update_('Branches', b._row, rec);
  } else append_('Branches', [Object.assign({ Branch_ID: genId_('BR'), Next_Order_No: 1001 }, rec)]);
  return { boot: boot_(ctx) };
}
function saveUser_(p, ctx) {
  const username = str_(p.username);
  if (!username) throw new Error('Enter a username.');
  if (ROLES.indexOf(p.role) === -1) throw new Error('Select a role.');
  const all = read_('Users');
  if (all.some(function (u) { return u.User_ID !== p.id && low_(u.Username) === low_(username); })) throw new Error('This username already exists.');
  if (p.userBranch && !read_('Branches').some(function (b) { return b.Branch_ID === p.userBranch; })) throw new Error('Branch not found.');
  if (p.role !== 'Admin' && p.role !== 'Manager' && !p.userBranch) throw new Error(p.role + ' must be assigned to a branch.');
  const rec = { Username: username, Full_Name: str_(p.name), Role: p.role, Branch_ID: str_(p.userBranch), Active: p.active === false ? 'No' : 'Yes' };
  if (str_(p.password)) {
    if (str_(p.password).length < 4) throw new Error('Password must be at least 4 characters.');
    rec.Password_Hash = hash_(str_(p.password));
  }
  if (p.id) {
    const u = all.find(function (x) { return x.User_ID === p.id; });
    if (!u) throw new Error('User not found.');
    if (u.User_ID === ctx.user.User_ID && (p.role !== 'Admin' || p.active === false)) throw new Error('You cannot remove your own Admin role or deactivate yourself.');
    update_('Users', u._row, rec);
  } else {
    if (!rec.Password_Hash) throw new Error('Enter a password for the new user.');
    append_('Users', [Object.assign({ User_ID: genId_('USR'), Created_At: now_() }, rec)]);
  }
  return { boot: boot_(ctx) };
}
function saveSettings_(p, ctx) {
  const rows = read_('Settings');
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
    if (p[k] === undefined) return;
    const r = rows.find(function (x) { return x.Key === k; });
    if (r) update_('Settings', r._row, { Value: str_(p[k]) });
    else append_('Settings', [{ Key: k, Value: str_(p[k]) }]);
  });
  C_.__set = null;
  return { boot: boot_(ctx) };
}

/* ======================= STANDARD RECIPE LIBRARY =========================== */
// Materials: [name, unit, category]
const LIB_MATERIALS = [
  ['Chicken Boneless', 'GRM', 'Meat'], ['Chicken With Bone', 'GRM', 'Meat'], ['Chicken Wings', 'GRM', 'Meat'],
  ['Beef Mince', 'GRM', 'Meat'], ['Mutton', 'GRM', 'Meat'],
  ['Burger Bun', 'PCS', 'Bakery'], ['Pita Bread', 'PCS', 'Bakery'], ['Sandwich Bread Slice', 'PCS', 'Bakery'],
  ['Maida (Flour)', 'GRM', 'Dry Store'], ['Atta (Wheat Flour)', 'GRM', 'Dry Store'], ['Breading Mix', 'GRM', 'Dry Store'],
  ['Basmati Rice', 'GRM', 'Dry Store'], ['Daal Mash', 'GRM', 'Dry Store'], ['Sugar', 'GRM', 'Dry Store'], ['Salt', 'GRM', 'Dry Store'],
  ['Tea Leaves', 'GRM', 'Dry Store'], ['Yeast', 'GRM', 'Dry Store'],
  ['Mixed Spices', 'GRM', 'Spices'], ['Biryani Masala', 'GRM', 'Spices'], ['Ginger Garlic Paste', 'GRM', 'Spices'],
  ['Cooking Oil', 'ML', 'Oil & Ghee'], ['Butter', 'GRM', 'Dairy'], ['Milk', 'ML', 'Dairy'], ['Yogurt', 'GRM', 'Dairy'],
  ['Mozzarella Cheese', 'GRM', 'Dairy'], ['Cheese Slice', 'PCS', 'Dairy'], ['Eggs', 'PCS', 'Dairy'],
  ['Mayonnaise', 'GRM', 'Sauces'], ['Ketchup', 'GRM', 'Sauces'], ['Garlic Sauce', 'GRM', 'Sauces'], ['Pizza Sauce', 'GRM', 'Sauces'],
  ['Potato', 'GRM', 'Vegetables'], ['Onion', 'GRM', 'Vegetables'], ['Tomato', 'GRM', 'Vegetables'], ['Lettuce / Cabbage', 'GRM', 'Vegetables'],
  ['Cucumber', 'GRM', 'Vegetables'], ['Capsicum', 'GRM', 'Vegetables'], ['Green Chili', 'GRM', 'Vegetables'], ['Coriander / Mint', 'GRM', 'Vegetables'],
  ['Black Olives', 'GRM', 'Vegetables'],
  ['Soft Drink 345ml', 'PCS', 'Beverages'], ['Mineral Water 500ml', 'PCS', 'Beverages'],
  ['Burger Box', 'PCS', 'Packaging'], ['Fries Box', 'PCS', 'Packaging'], ['Shawarma Wrapper', 'PCS', 'Packaging'],
  ['Pizza Box Small', 'PCS', 'Packaging'], ['Pizza Box Medium', 'PCS', 'Packaging'], ['Pizza Box Large', 'PCS', 'Packaging'],
  ['Takeaway Box', 'PCS', 'Packaging'], ['Disposable Cup', 'PCS', 'Packaging']
];
// Items: [name, category, suggested price, [[material, qty, unit], ...]]   (quantities are for ONE serving)
const LIB_ITEMS = [
  ['Zinger Burger', 'Burgers', 550, [['Chicken Boneless', 150, 'GRM'], ['Breading Mix', 40, 'GRM'], ['Burger Bun', 1, 'PCS'], ['Lettuce / Cabbage', 20, 'GRM'], ['Mayonnaise', 25, 'GRM'], ['Mixed Spices', 5, 'GRM'], ['Cooking Oil', 60, 'ML'], ['Burger Box', 1, 'PCS']]],
  ['Zinger Cheese Burger', 'Burgers', 650, [['Chicken Boneless', 150, 'GRM'], ['Breading Mix', 40, 'GRM'], ['Burger Bun', 1, 'PCS'], ['Cheese Slice', 1, 'PCS'], ['Lettuce / Cabbage', 20, 'GRM'], ['Mayonnaise', 25, 'GRM'], ['Mixed Spices', 5, 'GRM'], ['Cooking Oil', 60, 'ML'], ['Burger Box', 1, 'PCS']]],
  ['Chicken Patty Burger', 'Burgers', 450, [['Chicken Boneless', 120, 'GRM'], ['Burger Bun', 1, 'PCS'], ['Lettuce / Cabbage', 20, 'GRM'], ['Mayonnaise', 20, 'GRM'], ['Ketchup', 10, 'GRM'], ['Mixed Spices', 4, 'GRM'], ['Cooking Oil', 20, 'ML'], ['Burger Box', 1, 'PCS']]],
  ['Beef Burger', 'Burgers', 650, [['Beef Mince', 150, 'GRM'], ['Burger Bun', 1, 'PCS'], ['Cheese Slice', 1, 'PCS'], ['Onion', 20, 'GRM'], ['Tomato', 20, 'GRM'], ['Lettuce / Cabbage', 15, 'GRM'], ['Mayonnaise', 20, 'GRM'], ['Mixed Spices', 5, 'GRM'], ['Cooking Oil', 15, 'ML'], ['Burger Box', 1, 'PCS']]],
  ['Chicken Shawarma', 'Wraps', 300, [['Chicken Boneless', 100, 'GRM'], ['Pita Bread', 1, 'PCS'], ['Garlic Sauce', 30, 'GRM'], ['Lettuce / Cabbage', 25, 'GRM'], ['Cucumber', 15, 'GRM'], ['Onion', 15, 'GRM'], ['Mixed Spices', 5, 'GRM'], ['Cooking Oil', 10, 'ML'], ['Shawarma Wrapper', 1, 'PCS']]],
  ['Club Sandwich', 'Sandwiches', 600, [['Sandwich Bread Slice', 3, 'PCS'], ['Chicken Boneless', 80, 'GRM'], ['Eggs', 1, 'PCS'], ['Cheese Slice', 1, 'PCS'], ['Mayonnaise', 25, 'GRM'], ['Lettuce / Cabbage', 15, 'GRM'], ['Tomato', 20, 'GRM'], ['Butter', 10, 'GRM'], ['Takeaway Box', 1, 'PCS']]],
  ['French Fries (Regular)', 'Sides', 250, [['Potato', 200, 'GRM'], ['Cooking Oil', 50, 'ML'], ['Salt', 3, 'GRM'], ['Fries Box', 1, 'PCS']]],
  ['French Fries (Large)', 'Sides', 400, [['Potato', 350, 'GRM'], ['Cooking Oil', 80, 'ML'], ['Salt', 5, 'GRM'], ['Fries Box', 1, 'PCS']]],
  ['Chicken Nuggets (6 pcs)', 'Sides', 450, [['Chicken Boneless', 120, 'GRM'], ['Breading Mix', 30, 'GRM'], ['Eggs', 0.5, 'PCS'], ['Mixed Spices', 3, 'GRM'], ['Cooking Oil', 50, 'ML'], ['Fries Box', 1, 'PCS']]],
  ['Hot Wings (6 pcs)', 'Sides', 550, [['Chicken Wings', 300, 'GRM'], ['Breading Mix', 30, 'GRM'], ['Mixed Spices', 5, 'GRM'], ['Cooking Oil', 60, 'ML'], ['Takeaway Box', 1, 'PCS']]],
  ['Chicken Pizza (Small)', 'Pizza', 700, [['Maida (Flour)', 150, 'GRM'], ['Yeast', 2, 'GRM'], ['Mozzarella Cheese', 80, 'GRM'], ['Pizza Sauce', 40, 'GRM'], ['Chicken Boneless', 60, 'GRM'], ['Capsicum', 15, 'GRM'], ['Onion', 15, 'GRM'], ['Black Olives', 5, 'GRM'], ['Cooking Oil', 10, 'ML'], ['Mixed Spices', 3, 'GRM'], ['Pizza Box Small', 1, 'PCS']]],
  ['Chicken Pizza (Medium)', 'Pizza', 1200, [['Maida (Flour)', 250, 'GRM'], ['Yeast', 4, 'GRM'], ['Mozzarella Cheese', 150, 'GRM'], ['Pizza Sauce', 70, 'GRM'], ['Chicken Boneless', 110, 'GRM'], ['Capsicum', 25, 'GRM'], ['Onion', 25, 'GRM'], ['Black Olives', 10, 'GRM'], ['Cooking Oil', 15, 'ML'], ['Mixed Spices', 5, 'GRM'], ['Pizza Box Medium', 1, 'PCS']]],
  ['Chicken Pizza (Large)', 'Pizza', 1700, [['Maida (Flour)', 380, 'GRM'], ['Yeast', 6, 'GRM'], ['Mozzarella Cheese', 230, 'GRM'], ['Pizza Sauce', 100, 'GRM'], ['Chicken Boneless', 170, 'GRM'], ['Capsicum', 35, 'GRM'], ['Onion', 35, 'GRM'], ['Black Olives', 15, 'GRM'], ['Cooking Oil', 20, 'ML'], ['Mixed Spices', 8, 'GRM'], ['Pizza Box Large', 1, 'PCS']]],
  ['Chicken Biryani (Single)', 'Rice', 350, [['Basmati Rice', 150, 'GRM'], ['Chicken With Bone', 150, 'GRM'], ['Cooking Oil', 25, 'ML'], ['Onion', 40, 'GRM'], ['Tomato', 30, 'GRM'], ['Yogurt', 30, 'GRM'], ['Biryani Masala', 8, 'GRM'], ['Ginger Garlic Paste', 8, 'GRM'], ['Green Chili', 5, 'GRM'], ['Coriander / Mint', 3, 'GRM'], ['Salt', 3, 'GRM']]],
  ['Chicken Karahi (Half)', 'Karahi', 1400, [['Chicken With Bone', 500, 'GRM'], ['Tomato', 250, 'GRM'], ['Cooking Oil', 100, 'ML'], ['Ginger Garlic Paste', 20, 'GRM'], ['Green Chili', 15, 'GRM'], ['Mixed Spices', 15, 'GRM'], ['Salt', 6, 'GRM'], ['Coriander / Mint', 5, 'GRM']]],
  ['Chicken Karahi (Full)', 'Karahi', 2600, [['Chicken With Bone', 1, 'KG'], ['Tomato', 500, 'GRM'], ['Cooking Oil', 200, 'ML'], ['Ginger Garlic Paste', 40, 'GRM'], ['Green Chili', 30, 'GRM'], ['Mixed Spices', 30, 'GRM'], ['Salt', 12, 'GRM'], ['Coriander / Mint', 10, 'GRM']]],
  ['Mutton Karahi (Half)', 'Karahi', 2600, [['Mutton', 500, 'GRM'], ['Tomato', 250, 'GRM'], ['Cooking Oil', 110, 'ML'], ['Ginger Garlic Paste', 20, 'GRM'], ['Green Chili', 15, 'GRM'], ['Mixed Spices', 15, 'GRM'], ['Salt', 6, 'GRM'], ['Coriander / Mint', 5, 'GRM']]],
  ['Chicken Tikka (Leg/Chest)', 'BBQ', 450, [['Chicken With Bone', 250, 'GRM'], ['Yogurt', 30, 'GRM'], ['Mixed Spices', 10, 'GRM'], ['Ginger Garlic Paste', 8, 'GRM'], ['Cooking Oil', 10, 'ML'], ['Salt', 3, 'GRM']]],
  ['Seekh Kabab (4 pcs)', 'BBQ', 650, [['Beef Mince', 250, 'GRM'], ['Onion', 40, 'GRM'], ['Mixed Spices', 10, 'GRM'], ['Ginger Garlic Paste', 8, 'GRM'], ['Green Chili', 5, 'GRM'], ['Coriander / Mint', 3, 'GRM'], ['Cooking Oil', 10, 'ML']]],
  ['Daal Mash', 'Curries', 400, [['Daal Mash', 150, 'GRM'], ['Cooking Oil', 40, 'ML'], ['Onion', 30, 'GRM'], ['Tomato', 30, 'GRM'], ['Ginger Garlic Paste', 6, 'GRM'], ['Mixed Spices', 6, 'GRM'], ['Salt', 3, 'GRM'], ['Butter', 10, 'GRM']]],
  ['Plain Naan', 'Breads', 40, [['Maida (Flour)', 120, 'GRM'], ['Yogurt', 10, 'GRM'], ['Yeast', 1, 'GRM'], ['Salt', 1, 'GRM']]],
  ['Roghni Naan', 'Breads', 70, [['Maida (Flour)', 130, 'GRM'], ['Yogurt', 10, 'GRM'], ['Yeast', 1, 'GRM'], ['Butter', 10, 'GRM'], ['Eggs', 0.25, 'PCS'], ['Salt', 1, 'GRM']]],
  ['Tandoori Roti', 'Breads', 25, [['Atta (Wheat Flour)', 100, 'GRM'], ['Salt', 1, 'GRM']]],
  ['Mint Raita', 'Sides', 100, [['Yogurt', 150, 'GRM'], ['Cucumber', 20, 'GRM'], ['Coriander / Mint', 3, 'GRM'], ['Salt', 2, 'GRM']]],
  ['Fresh Salad', 'Sides', 120, [['Onion', 60, 'GRM'], ['Tomato', 60, 'GRM'], ['Cucumber', 60, 'GRM'], ['Green Chili', 5, 'GRM'], ['Salt', 1, 'GRM']]],
  ['Chai (Cup)', 'Beverages', 100, [['Milk', 150, 'ML'], ['Tea Leaves', 6, 'GRM'], ['Sugar', 15, 'GRM'], ['Disposable Cup', 1, 'PCS']]],
  ['Doodh Patti', 'Beverages', 150, [['Milk', 200, 'ML'], ['Tea Leaves', 8, 'GRM'], ['Sugar', 18, 'GRM'], ['Disposable Cup', 1, 'PCS']]],
  ['Soft Drink (345ml)', 'Beverages', 120, [['Soft Drink 345ml', 1, 'PCS']]],
  ['Mineral Water (500ml)', 'Beverages', 80, [['Mineral Water 500ml', 1, 'PCS']]]
];
// Deals: [name, price, [[item name, qty], ...]]
const LIB_DEALS = [
  ['Zinger Meal', 850, [['Zinger Burger', 1], ['French Fries (Regular)', 1], ['Soft Drink (345ml)', 1]]],
  ['Family Pizza Deal', 2300, [['Chicken Pizza (Large)', 1], ['French Fries (Large)', 1], ['Soft Drink (345ml)', 2]]],
  ['Karahi Family Deal', 3200, [['Chicken Karahi (Full)', 1], ['Plain Naan', 6], ['Mint Raita', 1], ['Fresh Salad', 1]]]
];

function getLibrary_() {
  const items = keyBy_(read_('Menu_Items').map(function (m) { return { k: low_(m.Item_Name) }; }), 'k');
  const deals = keyBy_(read_('Deals').map(function (d) { return { k: low_(d.Deal_Name) }; }), 'k');
  const matUnit = {};
  LIB_MATERIALS.forEach(function (m) { matUnit[m[0]] = m[1]; });
  return {
    items: LIB_ITEMS.map(function (x) {
      return { name: x[0], category: x[1], price: x[2], exists: !!items[low_(x[0])],
        recipe: x[3].map(function (r) { return { material: r[0], qty: r[1], unit: r[2] }; }) };
    }),
    deals: LIB_DEALS.map(function (d) {
      return { name: d[0], price: d[1], exists: !!deals[low_(d[0])], items: d[2].map(function (i) { return { item: i[0], qty: i[1] }; }) };
    })
  };
}
/** p = { items:[names], deals:[names] }  Missing materials are created automatically. Existing items are skipped. */
function importLibrary_(p, ctx) {
  const wantI = {}, wantD = {};
  (p.items || []).forEach(function (n) { wantI[n] = 1; });
  (p.deals || []).forEach(function (n) { wantD[n] = 1; });
  const units = units_();
  const libMat = {};
  LIB_MATERIALS.forEach(function (m) { libMat[m[0]] = { unit: m[1], cat: m[2] }; });
  const mats = {};
  read_('Materials').forEach(function (m) { mats[low_(m.Material_Name)] = { id: m.Material_ID, unit: up_(m.Unit) }; });
  const items = {};
  read_('Menu_Items').forEach(function (m) { items[low_(m.Item_Name)] = m.Item_ID; });
  const newMats = [], newItems = [], newRec = [], skipped = [];
  LIB_ITEMS.forEach(function (x) {
    if (!wantI[x[0]]) return;
    if (items[low_(x[0])]) { skipped.push(x[0] + ' (already exists)'); return; }
    // make sure every material exists and units match
    const lines = [];
    for (let i = 0; i < x[3].length; i++) {
      const r = x[3][i], key = low_(r[0]);
      if (!mats[key]) {
        const lm = libMat[r[0]];
        const id = genId_('MAT');
        mats[key] = { id: id, unit: lm.unit };
        newMats.push({ Material_ID: id, Material_Name: r[0], Category: lm.cat, Unit: lm.unit, Reorder_Level: '', Active: 'Yes' });
      }
      if (!compatible_(units, r[2], mats[key].unit)) { skipped.push(x[0] + ' (' + r[0] + ' has unit ' + mats[key].unit + ')'); return; }
      lines.push({ mid: mats[key].id, qty: r[1], unit: r[2] });
    }
    const id = genId_('ITM');
    items[low_(x[0])] = id;
    newItems.push({ Item_ID: id, Item_Name: x[0], Category: x[1], Selling_Price: x[2], Active: 'Yes' });
    lines.forEach(function (l) { newRec.push({ Recipe_ID: genId_('RCP'), Item_ID: id, Material_ID: l.mid, Qty: l.qty, Unit: l.unit }); });
  });
  const dealsHave = {};
  read_('Deals').forEach(function (d) { dealsHave[low_(d.Deal_Name)] = 1; });
  const newDeals = [], newDI = [];
  LIB_DEALS.forEach(function (d) {
    if (!wantD[d[0]]) return;
    if (dealsHave[low_(d[0])]) { skipped.push(d[0] + ' (already exists)'); return; }
    const miss = d[2].filter(function (i) { return !items[low_(i[0])]; });
    if (miss.length) { skipped.push(d[0] + ' (import these items first: ' + miss.map(function (i) { return i[0]; }).join(', ') + ')'); return; }
    const id = genId_('DL');
    newDeals.push({ Deal_ID: id, Deal_Name: d[0], Selling_Price: d[1], Active: 'Yes' });
    d[2].forEach(function (i) { newDI.push({ Deal_ID: id, Item_ID: items[low_(i[0])], Qty: i[1] }); });
  });
  append_('Materials', newMats);
  append_('Menu_Items', newItems);
  append_('Recipes', newRec);
  append_('Deals', newDeals);
  append_('Deal_Items', newDI);
  return { added: { materials: newMats.length, items: newItems.length, deals: newDeals.length }, skipped: skipped, boot: boot_(ctx) };
}

/* ======================= IMPORT FROM OLD v2 SPREADSHEET ===================== */
/**
 * p = { spreadsheetId }   Copies units, materials (with current stock as OPENING into the current branch),
 * menu items + recipes, deals, users and vendor names from the old v2 system. Old file is not changed.
 */
function importOld_(p, ctx) {
  const bid = needBranch_(ctx);
  let old;
  try { old = SpreadsheetApp.openById(str_(p.spreadsheetId)); } catch (e) { throw new Error('Could not open the old spreadsheet. Check the ID and your access.'); }
  function rd(name) {
    const s = old.getSheetByName(name);
    if (!s || s.getLastRow() < 2) return [];
    const v = s.getDataRange().getValues(), h = v[0].map(str_);
    return v.slice(1).map(function (r) { const o = {}; h.forEach(function (k, j) { o[k] = r[j]; }); return o; });
  }
  if (read_('Materials').length || read_('Menu_Items').length) throw new Error('Import only works on an empty (new) system.');
  const res = { units: 0, materials: 0, items: 0, deals: 0, users: 0, vendors: 0 };
  // units
  const have = {};
  units_().forEach(function (u) { have[u.name] = 1; });
  const nu = rd('Units').filter(function (u) { return u.Unit_Name && !have[up_(u.Unit_Name)]; }).map(function (u) {
    return { Unit_ID: genId_('UNT'), Unit_Name: up_(u.Unit_Name), Base_Unit: up_(u.Base_Unit) || up_(u.Unit_Name), Factor: num_(u.Factor) || 1 };
  });
  append_('Units', nu); res.units = nu.length;
  const units = units_();
  // materials + opening stock
  const matMap = {}, newM = [];
  rd('Raw_Materials').forEach(function (m) {
    if (!m.Material_ID) return;
    let unit = up_(m.Unit) || 'PCS';
    if (!findUnit_(units, unit)) { append_('Units', [{ Unit_ID: genId_('UNT'), Unit_Name: unit, Base_Unit: unit, Factor: 1 }]); units.push({ name: unit, base: unit, factor: 1 }); }
    const id = genId_('MAT');
    matMap[m.Material_ID] = id;
    newM.push({ rec: { Material_ID: id, Material_Name: str_(m.Material_Name), Category: 'General', Unit: unit, Reorder_Level: '', Active: 'Yes' },
      stock: num_(m.Current_Stock), avg: num_(m.Avg_Cost) });
  });
  append_('Materials', newM.map(function (x) { return x.rec; })); res.materials = newM.length;
  const bk = book_(ctx.user);
  newM.forEach(function (x) { if (x.stock > 0) bk.move({ branch: bid, mat: x.rec.Material_ID, qty: x.stock, rate: x.avg, type: 'OPENING', ref: 'IMPORT', note: 'Imported from old system' }); });
  bk.commit();
  // menu + recipes
  const itemMap = {}, newI = [], newR = [];
  rd('Menu_Items').forEach(function (m) {
    if (!m.Item_ID) return;
    const id = genId_('ITM'); itemMap[m.Item_ID] = id;
    newI.push({ Item_ID: id, Item_Name: str_(m.Item_Name), Category: str_(m.Category) || 'General', Selling_Price: num_(m.Selling_Price), Active: 'Yes' });
  });
  const matUnit = {};
  newM.forEach(function (x) { matUnit[x.rec.Material_ID] = x.rec.Unit; });
  rd('Recipes').forEach(function (r) {
    const it = itemMap[r.Menu_Item_ID], mt = matMap[r.Material_ID];
    if (it && mt && num_(r.Qty_Required) > 0) newR.push({ Recipe_ID: genId_('RCP'), Item_ID: it, Material_ID: mt, Qty: num_(r.Qty_Required), Unit: matUnit[mt] });
  });
  append_('Menu_Items', newI); append_('Recipes', newR); res.items = newI.length;
  // deals
  const dealMap = {}, newD = [], newDI = [];
  rd('Deals').forEach(function (d) {
    if (!d.Deal_ID) return;
    const id = genId_('DL'); dealMap[d.Deal_ID] = id;
    newD.push({ Deal_ID: id, Deal_Name: str_(d.Deal_Name) || str_(d.Deal_Number), Selling_Price: num_(d.Selling_Price), Active: 'Yes' });
  });
  rd('Deal_Items').forEach(function (x) {
    if (dealMap[x.Deal_ID] && itemMap[x.Item_ID]) newDI.push({ Deal_ID: dealMap[x.Deal_ID], Item_ID: itemMap[x.Item_ID], Qty: num_(x.Quantity) || 1 });
  });
  append_('Deals', newD); append_('Deal_Items', newDI); res.deals = newD.length;
  // users (old passwords are hashed)
  const uh = {};
  read_('Users').forEach(function (u) { uh[low_(u.Username)] = 1; });
  const nusers = rd('Users').filter(function (u) { return u.Username && !uh[low_(u.Username)]; }).map(function (u) {
    const role = ROLES.indexOf(str_(u.Role)) !== -1 ? str_(u.Role) : 'Cashier';
    return { User_ID: genId_('USR'), Username: str_(u.Username), Full_Name: str_(u.Username), Password_Hash: hash_(str_(u.Password)), Role: role,
      Branch_ID: role === 'Admin' ? '' : bid, Active: 'Yes', Created_At: now_() };
  });
  append_('Users', nusers); res.users = nusers.length;
  // vendors (names from old bills)
  const vh = {}, nv = [];
  rd('Purchase_Bills').forEach(function (b) {
    const n = str_(b.Vendor);
    if (n && !vh[low_(n)]) { vh[low_(n)] = 1; nv.push({ Vendor_ID: genId_('VEN'), Vendor_Name: n, Phone: '', Address: '', Opening_Balance: 0, Active: 'Yes', Note: 'Imported' }); }
  });
  append_('Vendors', nv); res.vendors = nv.length;
  return { imported: res, boot: boot_(ctx) };
}
