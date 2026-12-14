/**
 * RESTAURANT POS & ERP - single-file version (backend + web page in one file)
 * Paste this whole file into Code.gs of an Apps Script project, run setup() once, then Deploy as Web app.
 * Generated from Code.gs + Index.html by tools/build-single.js. Do not edit the INDEX_HTML string by hand.
 */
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
  return HtmlService.createHtmlOutput(INDEX_HTML)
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
  const lineCost = [];
  details.forEach(function (d) {
    const use = lineUsage_(M, d.Type, d.Ref_ID, num_(d.Qty), {});
    let c = 0;
    Object.keys(use).forEach(function (mid) {
      const rate = bk.move({ branch: order.Branch_ID, mat: mid, qty: -use[mid], type: 'SALE', ref: order.Order_ID, note: order.Order_No + ' ' + d.Name, date: date });
      c += use[mid] * num_(rate);
    });
    lineCost.push([d._row, r2_(c)]); cost += c;
  });
  bk.commit();
  lineCost.forEach(function (x) { update_('Order_Details', x[0], { Cost: x[1] }); });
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


/* ============================ WEB PAGE (Index.html) ============================ */
const INDEX_HTML = "<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<base target=\"_top\">\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">\n<meta name=\"theme-color\" content=\"#0f172a\">\n<title>Restaurant POS</title>\n<link href=\"https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css\" rel=\"stylesheet\">\n<link href=\"https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css\" rel=\"stylesheet\">\n<script src=\"https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js\"></script>\n<style>\n  :root {\n    --side: #0f172a; --side2: #1e293b; --brand: #f97316; --brand2: #ea580c; --bg: #f1f5f9; --card: #ffffff;\n    --line: #e2e8f0; --txt: #0f172a; --mut: #64748b; --ok: #16a34a; --bad: #dc2626; --radius: 14px;\n  }\n  html, body { background: var(--bg); color: var(--txt); font-family: 'Segoe UI', system-ui, -apple-system, Roboto, sans-serif; }\n  body { -webkit-tap-highlight-color: transparent; }\n  .btn-brand { background: var(--brand); border-color: var(--brand); color: #fff; font-weight: 600; }\n  .btn-brand:hover, .btn-brand:focus { background: var(--brand2); border-color: var(--brand2); color: #fff; }\n  .text-brand { color: var(--brand) !important; }\n  .text-mut { color: var(--mut) !important; }\n  .form-label { font-size: .8rem; font-weight: 600; color: #334155; margin-bottom: .25rem; }\n  .form-control, .form-select { border-radius: 10px; border-color: #cbd5e1; }\n  .form-control:focus, .form-select:focus { border-color: var(--brand); box-shadow: 0 0 0 .2rem rgba(249,115,22,.15); }\n\n  /* ---------- login ---------- */\n  #login { position: fixed; inset: 0; z-index: 2000; display: flex; align-items: center; justify-content: center; padding: 16px;\n           background: radial-gradient(circle at 20% 20%, #1e293b, #0f172a 60%); }\n  #login .box { width: 100%; max-width: 400px; background: #fff; border-radius: 20px; padding: 32px 28px; box-shadow: 0 20px 60px rgba(0,0,0,.4); }\n  #login .logo { width: 64px; height: 64px; border-radius: 18px; background: var(--brand); color: #fff; display: flex; align-items: center; justify-content: center; font-size: 30px; margin: 0 auto 12px; }\n\n  /* ---------- layout ---------- */\n  #app { display: none; min-height: 100vh; }\n  #side { position: fixed; top: 0; bottom: 0; left: 0; width: 240px; background: var(--side); color: #cbd5e1; z-index: 1040;\n          display: flex; flex-direction: column; transition: transform .2s; }\n  #side .brand { padding: 18px 18px 14px; display: flex; gap: 10px; align-items: center; color: #fff; font-weight: 700; font-size: 1.05rem; }\n  #side .brand .ic { width: 36px; height: 36px; border-radius: 10px; background: var(--brand); display: flex; align-items: center; justify-content: center; }\n  #side nav { flex: 1; overflow-y: auto; padding: 6px 10px; }\n  #side .grp { font-size: .66rem; text-transform: uppercase; letter-spacing: .08em; color: #64748b; padding: 12px 10px 4px; }\n  #side a.nv { display: flex; align-items: center; gap: 10px; padding: 9px 12px; border-radius: 10px; color: #cbd5e1; text-decoration: none; font-size: .92rem; cursor: pointer; }\n  #side a.nv:hover { background: var(--side2); color: #fff; }\n  #side a.nv.active { background: var(--brand); color: #fff; font-weight: 600; }\n  #side a.nv .badge { margin-left: auto; }\n  #side .me { padding: 12px 16px; border-top: 1px solid #1e293b; font-size: .82rem; }\n  #main { margin-left: 240px; min-height: 100vh; }\n  #top { position: sticky; top: 0; z-index: 1030; background: rgba(255,255,255,.95); backdrop-filter: blur(6px); border-bottom: 1px solid var(--line);\n         padding: 10px 20px; padding-top: calc(10px + env(safe-area-inset-top)); display: flex; align-items: center; gap: 12px; }\n  #top h1 { font-size: 1.15rem; margin: 0; font-weight: 700; }\n  #content { padding: 20px; padding-bottom: 90px; }\n  #backdrop { display: none; position: fixed; inset: 0; background: rgba(15,23,42,.5); z-index: 1035; }\n  @media (max-width: 991.98px) {\n    #side { transform: translateX(-100%); }\n    body.nav-open #side { transform: none; }\n    body.nav-open #backdrop { display: block; }\n    #main { margin-left: 0; }\n    #content { padding: 12px; padding-bottom: 96px; }\n    #top { padding: 8px 12px; }\n    #top h1 { font-size: 1rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }\n    #branchSel { max-width: 130px !important; }\n  }\n\n  /* ---------- cards & tables ---------- */\n  .cardx { background: var(--card); border: 1px solid var(--line); border-radius: var(--radius); box-shadow: 0 1px 2px rgba(15,23,42,.04); }\n  .cardx > .hd { padding: 14px 16px; border-bottom: 1px solid var(--line); display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }\n  .cardx > .hd h6 { margin: 0; font-weight: 700; }\n  .cardx > .bd { padding: 16px; }\n  .kpi { padding: 16px; display: flex; gap: 14px; align-items: center; }\n  .kpi .ic { width: 46px; height: 46px; border-radius: 12px; display: flex; align-items: center; justify-content: center; font-size: 22px; flex: none; }\n  .kpi .t { font-size: .75rem; color: var(--mut); font-weight: 600; text-transform: uppercase; letter-spacing: .04em; }\n  .kpi .v { font-size: 1.35rem; font-weight: 700; line-height: 1.2; }\n  .ic-o { background: #ffedd5; color: #c2410c; } .ic-g { background: #dcfce7; color: #15803d; } .ic-b { background: #dbeafe; color: #1d4ed8; }\n  .ic-r { background: #fee2e2; color: #b91c1c; } .ic-p { background: #ede9fe; color: #6d28d9; } .ic-s { background: #e2e8f0; color: #334155; }\n  .tbl { width: 100%; font-size: .88rem; }\n  .tbl th { background: #f8fafc; color: #475569; font-size: .72rem; text-transform: uppercase; letter-spacing: .04em; font-weight: 700; padding: 10px 12px; border-bottom: 1px solid var(--line); white-space: nowrap; }\n  .tbl td { padding: 10px 12px; border-bottom: 1px solid #f1f5f9; vertical-align: middle; }\n  .tbl tr:hover td { background: #fafafa; }\n  .tbl .num { text-align: right; white-space: nowrap; }\n  .tbl tfoot td { font-weight: 700; background: #f8fafc; }\n  .tw { overflow-x: auto; }\n  .pill { display: inline-block; padding: 2px 10px; border-radius: 99px; font-size: .74rem; font-weight: 600; }\n  .p-ok { background: #dcfce7; color: #15803d; } .p-bad { background: #fee2e2; color: #b91c1c; } .p-warn { background: #fef3c7; color: #b45309; }\n  .p-info { background: #dbeafe; color: #1d4ed8; } .p-mut { background: #f1f5f9; color: #475569; }\n  .empty { text-align: center; color: var(--mut); padding: 30px 10px; }\n  .toolbar { display: flex; gap: 8px; flex-wrap: wrap; align-items: end; }\n  .toolbar .form-control, .toolbar .form-select { width: auto; }\n  .tabs-x { display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 14px; }\n  .tabs-x button { border: 1px solid var(--line); background: #fff; border-radius: 99px; padding: 6px 14px; font-size: .86rem; font-weight: 600; color: #334155; }\n  .tabs-x button.on { background: var(--side); color: #fff; border-color: var(--side); }\n\n  /* ---------- POS ---------- */\n  .chips { display: flex; gap: 6px; overflow-x: auto; padding-bottom: 4px; scrollbar-width: none; }\n  .chips::-webkit-scrollbar { display: none; }\n  .chip { border: 1px solid var(--line); background: #fff; border-radius: 99px; padding: 6px 14px; font-size: .85rem; white-space: nowrap; font-weight: 600; color: #334155; }\n  .chip.on { background: var(--brand); border-color: var(--brand); color: #fff; }\n  .tiles { display: grid; grid-template-columns: repeat(auto-fill, minmax(150px, 1fr)); gap: 10px; }\n  .tile { background: #fff; border: 1px solid var(--line); border-radius: 14px; padding: 12px; cursor: pointer; user-select: none; position: relative;\n          min-height: 92px; display: flex; flex-direction: column; justify-content: space-between; transition: .12s; }\n  .tile:hover { border-color: var(--brand); box-shadow: 0 4px 14px rgba(249,115,22,.15); }\n  .tile:active { transform: scale(.97); }\n  .tile .n { font-weight: 600; font-size: .9rem; line-height: 1.25; padding-right: 40px; }\n  .tile .p { color: var(--brand2); font-weight: 700; }\n  .tile .tag { position: absolute; top: 8px; right: 8px; font-size: .62rem; }\n  .tile.out { opacity: .55; }\n  .cart { position: sticky; top: 76px; }\n  .cart .lines { max-height: 42vh; overflow-y: auto; }\n  .cl { display: flex; gap: 8px; align-items: center; padding: 8px 0; border-bottom: 1px dashed var(--line); }\n  .cl .nm { flex: 1; font-size: .88rem; font-weight: 600; }\n  .qbtn { width: 30px; height: 30px; border-radius: 8px; border: 1px solid var(--line); background: #fff; display: inline-flex; align-items: center; justify-content: center; }\n  .seg { display: flex; background: #f1f5f9; border-radius: 10px; padding: 3px; }\n  .seg button { flex: 1; border: 0; background: transparent; border-radius: 8px; padding: 6px 4px; font-size: .82rem; font-weight: 600; color: #475569; }\n  .seg button.on { background: #fff; color: var(--txt); box-shadow: 0 1px 3px rgba(0,0,0,.1); }\n  .tot { display: flex; justify-content: space-between; font-size: .9rem; padding: 2px 0; }\n  .tot.big { font-size: 1.3rem; font-weight: 800; color: var(--txt); }\n  #cartBar { display: none; position: fixed; left: 10px; right: 10px; bottom: calc(10px + env(safe-area-inset-bottom)); z-index: 1020;\n             background: var(--brand); color: #fff; border-radius: 14px; padding: 12px 16px; font-weight: 700; box-shadow: 0 8px 24px rgba(0,0,0,.25); }\n  @media (max-width: 991.98px) { body.on-pos.has-cart #cartBar { display: flex; justify-content: space-between; align-items: center; } .cart { position: static; } }\n  .ord-card .hd { background: #fff7ed; border-radius: var(--radius) var(--radius) 0 0; }\n\n  /* ---------- line editor ---------- */\n  .le-row { display: grid; gap: 6px; align-items: center; margin-bottom: 6px; }\n  .le-head { font-size: .7rem; font-weight: 700; color: var(--mut); text-transform: uppercase; }\n  .hint { font-size: .75rem; color: var(--mut); }\n  @media (max-width: 575.98px) { .le-row { grid-template-columns: 1fr 1fr !important; } .le-row > :first-child { grid-column: 1 / -1; } .le-head { display: none !important; } }\n\n  .modal-content { border-radius: 18px; border: 0; }\n  .modal-header { border-bottom: 1px solid var(--line); }\n  .modal-footer { border-top: 1px solid var(--line); }\n  #toast { position: fixed; top: calc(14px + env(safe-area-inset-top)); left: 50%; transform: translateX(-50%); z-index: 3000; display: none;\n           max-width: 92vw; width: 480px; white-space: pre-line; border-radius: 12px; font-size: .92rem; box-shadow: 0 10px 30px rgba(0,0,0,.2); }\n  #busy { position: fixed; top: 0; left: 0; height: 3px; background: var(--brand); z-index: 3001; width: 0; transition: width .3s; }\n  .lib-item { border: 1px solid var(--line); border-radius: 12px; padding: 10px 12px; margin-bottom: 8px; }\n  .lib-item.has { opacity: .55; }\n  .help { font-size: .92rem; } .help li { margin-bottom: 6px; } .help ol, .help ul { padding-left: 1.2rem; margin-bottom: 0; }\n\n  /* ---------- print ---------- */\n  #print { display: none; }\n  @media print {\n    body > *:not(#print) { display: none !important; }\n    #print { display: block; }\n    body { background: #fff; }\n  }\n  #print .rc { font: 12px/1.35 'Courier New', monospace; color: #000; }\n  #print .rc table { width: 100%; border-collapse: collapse; } #print .rc td { vertical-align: top; padding: 1px 0; }\n  #print .rc .r { text-align: right; } #print .rc hr { border: 0; border-top: 1px dashed #000; margin: 4px 0; }\n  #print .doc { font: 12px/1.4 'Segoe UI', sans-serif; color: #000; }\n  #print .doc table { width: 100%; border-collapse: collapse; } #print .doc th, #print .doc td { border: 1px solid #999; padding: 4px 6px; }\n</style>\n<style id=\"pageStyle\"></style>\n</head>\n<body>\n<div id=\"busy\"></div>\n<div id=\"toast\" class=\"alert\"></div>\n\n<!-- =========================== LOGIN =========================== -->\n<div id=\"login\">\n  <div class=\"box\">\n    <div class=\"logo\"><i class=\"bi bi-shop\"></i></div>\n    <h4 class=\"text-center fw-bold mb-1\">Restaurant POS</h4>\n    <p class=\"text-center text-mut small mb-4\">Sign in to your account</p>\n    <div class=\"mb-3\">\n      <label class=\"form-label\" for=\"lu\">Username</label>\n      <input id=\"lu\" class=\"form-control form-control-lg\" autocapitalize=\"none\" autocomplete=\"username\" placeholder=\"admin\">\n    </div>\n    <div class=\"mb-4\">\n      <label class=\"form-label\" for=\"lp\">Password</label>\n      <div class=\"input-group\">\n        <input id=\"lp\" type=\"password\" class=\"form-control form-control-lg\" autocomplete=\"current-password\" placeholder=\"••••••\">\n        <button class=\"btn btn-outline-secondary\" type=\"button\" onclick=\"lp.type = lp.type === 'password' ? 'text' : 'password'\"><i class=\"bi bi-eye\"></i></button>\n      </div>\n    </div>\n    <button id=\"lb\" class=\"btn btn-brand btn-lg w-100\" onclick=\"doLogin()\">Login</button>\n  </div>\n</div>\n\n<!-- =========================== APP =========================== -->\n<div id=\"app\">\n  <aside id=\"side\">\n    <div class=\"brand\"><div class=\"ic\"><i class=\"bi bi-shop\"></i></div><span id=\"bizName\">Restaurant POS</span></div>\n    <nav id=\"nav\"></nav>\n    <div class=\"me\"><div class=\"fw-bold text-white\" id=\"meName\"></div><div id=\"meRole\" class=\"small\"></div>\n      <div class=\"d-flex gap-2 mt-2\">\n        <button class=\"btn btn-sm btn-outline-light flex-fill\" onclick=\"openPassword()\"><i class=\"bi bi-key\"></i></button>\n        <button class=\"btn btn-sm btn-outline-danger flex-fill\" onclick=\"doLogout()\"><i class=\"bi bi-box-arrow-right\"></i> Logout</button>\n      </div>\n    </div>\n  </aside>\n  <div id=\"backdrop\" onclick=\"document.body.classList.remove('nav-open')\"></div>\n  <div id=\"main\">\n    <header id=\"top\">\n      <button class=\"btn btn-light d-lg-none\" onclick=\"document.body.classList.add('nav-open')\"><i class=\"bi bi-list fs-5\"></i></button>\n      <h1 id=\"pageTitle\">Dashboard</h1>\n      <div class=\"ms-auto d-flex gap-2 align-items-center\">\n        <select id=\"branchSel\" class=\"form-select form-select-sm\" style=\"max-width:190px\" onchange=\"switchBranch(this.value)\"></select>\n        <button class=\"btn btn-light btn-sm\" onclick=\"refresh()\" title=\"Refresh\"><i class=\"bi bi-arrow-clockwise\"></i></button>\n      </div>\n    </header>\n    <div id=\"content\"></div>\n  </div>\n  <div id=\"cartBar\" onclick=\"document.getElementById('cartBox').scrollIntoView({behavior:'smooth'})\"><span id=\"cbCount\"></span><span id=\"cbTotal\"></span></div>\n</div>\n\n<!-- generic modal -->\n<div class=\"modal fade\" id=\"mdl\" tabindex=\"-1\">\n  <div class=\"modal-dialog modal-dialog-scrollable modal-dialog-centered\" id=\"mdlDlg\">\n    <div class=\"modal-content\">\n      <div class=\"modal-header\"><h5 class=\"modal-title fw-bold\" id=\"mdlTitle\"></h5><button type=\"button\" class=\"btn-close\" data-bs-dismiss=\"modal\"></button></div>\n      <div class=\"modal-body\" id=\"mdlBody\"></div>\n      <div class=\"modal-footer\" id=\"mdlFoot\"></div>\n    </div>\n  </div>\n</div>\n<div class=\"modal fade\" id=\"ask\" tabindex=\"-1\" style=\"z-index:1070\">\n  <div class=\"modal-dialog modal-dialog-centered modal-sm\">\n    <div class=\"modal-content\">\n      <div class=\"modal-body\"><div id=\"askMsg\" class=\"fw-semibold mb-2\"></div><input id=\"askIn\" class=\"form-control\"></div>\n      <div class=\"modal-footer\"><button class=\"btn btn-light\" id=\"askNo\">Cancel</button><button class=\"btn btn-brand\" id=\"askYes\">OK</button></div>\n    </div>\n  </div>\n</div>\n<div id=\"print\"></div>\n\n<script>\n/* ================================================================ CORE */\nconst $ = id => document.getElementById(id);\nconst esc = s => String(s == null ? '' : s).replace(/[&<>\"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '\"': '&quot;', \"'\": '&#39;' }[c]));\nconst N = v => { const n = Number(v); return isFinite(n) ? n : 0; };\nconst fmt = n => N(n).toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 2 });\nconst fmt2 = n => N(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });\nconst qf = n => String(Math.round(N(n) * 10000) / 10000);\nconst cur = () => (B && B.settings.Currency) || 'Rs';\nconst money = n => cur() + ' ' + fmt2(n);\nconst today = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };\nconst monthStart = () => today().substring(0, 8) + '01';\nconst csv = s => String(s || '').split(',').map(x => x.trim()).filter(Boolean);\nconst opt = (v, t, sel) => `<option value=\"${esc(v)}\" ${String(v) === String(sel) ? 'selected' : ''}>${esc(t)}</option>`;\nconst byName = (a, b) => a.name.localeCompare(b.name);\n\nconst WEB = !!window.RPOS;          // true = web version (Firebase), false = Google Apps Script version\nlet TOKEN = localStorage.getItem('rpos_token') || '';\nlet B = null;               // bootstrap data from server\nlet PAGE = '';\nlet CART = [];\nlet META = { orderType: '', tableNo: '', customer: '', phone: '', note: '' };\nlet POSCAT = 'All', POSQ = '';\n\nfunction call(action, p) {\n  p = Object.assign({}, p || {});\n  if (!('branchId' in p)) p.branchId = localStorage.getItem('rpos_branch') || '';\n  return gs('api', TOKEN, action, p);\n}\nlet busyN = 0;\nfunction busy(on) { busyN += on ? 1 : -1; $('busy').style.width = busyN > 0 ? '70%' : '0'; }\nfunction gs(fn, ...args) {\n  busy(true);\n  return new Promise((ok, no) => {\n    google.script.run\n      .withSuccessHandler(r => { busy(false); ok(r); })\n      .withFailureHandler(e => {\n        busy(false);\n        const msg = (e && e.message) || String(e);\n        if (msg.indexOf('SESSION_EXPIRED') !== -1) { showLogin('Your session has expired. Please sign in again.'); no(new Error('')); return; }\n        no(new Error(msg.replace(/^Error:\\s*/, '')));\n      })[fn](...args);\n  });\n}\nasync function run(action, p, okMsg) {\n  try {\n    const r = await call(action, p);\n    if (r && r.boot) setBoot(r.boot);\n    if (r && r.vendors && B) B.vendors = r.vendors;\n    if (r && r.units && B) B.units = r.units;\n    if (okMsg) toast(okMsg);\n    if (r && r.note) toast(r.note, 'warning');\n    return r || {};\n  } catch (e) { if (e.message) toast(e.message, 'danger'); return null; }\n}\nfunction toast(msg, type) {\n  const t = $('toast');\n  t.className = 'alert alert-' + (type || 'success');\n  t.textContent = msg; t.style.display = 'block';\n  clearTimeout(toast._t);\n  toast._t = setTimeout(() => t.style.display = 'none', type === 'danger' ? 9000 : 3200);\n}\n$('toast').onclick = () => $('toast').style.display = 'none';\nconst can = p => B && (p === 'any' || B.perms.includes('*') || B.perms.includes(p));\n\n/* ================================================================ LOGIN */\n['lu', 'lp'].forEach(id => $(id).addEventListener('keydown', e => { if (e.key === 'Enter') doLogin(); }));\nasync function doLogin() {\n  const b = $('lb'); b.disabled = true; b.textContent = 'Please wait…';\n  try {\n    const r = await gs('login', $('lu').value, $('lp').value);\n    TOKEN = r.token; localStorage.setItem('rpos_token', TOKEN);\n    $('lp').value = '';\n    enterApp(r.boot);\n  } catch (e) { if (e.message) toast(e.message, 'danger'); }\n  b.disabled = false; b.textContent = 'Login';\n}\nfunction showLogin(msg) {\n  TOKEN = ''; localStorage.removeItem('rpos_token');\n  $('app').style.display = 'none'; $('login').style.display = 'flex';\n  if (msg) toast(msg, 'warning');\n}\nasync function doLogout() {\n  try { await gs('logout', TOKEN); } catch (e) {}\n  CART = []; B = null; showLogin(); toast('Signed out.');\n}\nfunction enterApp(boot) {\n  setBoot(boot, true);\n  $('login').style.display = 'none'; $('app').style.display = 'block';\n  const start = can('reports') ? 'dashboard' : B.me.role === 'Cashier' ? (B.session ? 'cashier' : 'drawer') : 'pos';\n  go(start);\n}\nasync function refresh() { const r = await run('boot'); if (r) renderPage(); }\nasync function switchBranch(id) {\n  localStorage.setItem('rpos_branch', id);\n  CART = [];\n  const r = await run('boot', { branchId: id });\n  if (r) renderPage();\n}\nfunction setBoot(boot, first) {\n  B = boot;\n  localStorage.setItem('rpos_branch', B.branchId);\n  $('bizName').textContent = B.settings.Business_Name || 'Restaurant POS';\n  $('meName').textContent = B.me.name;\n  const br = B.branches.find(b => b.id === B.me.branchId);\n  $('meRole').textContent = B.me.role + (br ? ' · ' + br.name : '');\n  const bs = $('branchSel');\n  const list = B.branches.filter(b => b.active);\n  bs.innerHTML = (B.me.canAll && can('reports') ? opt('ALL', 'All Branches', B.branchId) : '') + list.map(b => opt(b.id, b.name, B.branchId)).join('');\n  bs.disabled = !B.me.canAll;\n  renderNav();\n}\n\n/* ================================================================ NAV */\nconst NAV = [\n  { g: 'Sales' },\n  { id: 'dashboard', icon: 'speedometer2', label: 'Dashboard', perm: 'reports' },\n  { id: 'pos', icon: 'cart3', label: 'POS / New Order', perm: 'pos' },\n  { id: 'cashier', icon: 'cash-coin', label: 'Cashier', perm: 'cashier', badge: () => B.pending.length },\n  { id: 'drawer', icon: 'safe', label: 'Cash Drawer', perm: 'cashier' },\n  { id: 'orders', icon: 'receipt', label: 'Orders History', perm: 'orders' },\n  { g: 'Inventory' },\n  { id: 'stock', icon: 'box-seam', label: 'Stock / Raw Material', perm: 'inventory' },\n  { id: 'purchases', icon: 'truck', label: 'Purchases (Stock In)', perm: 'purchases' },\n  { id: 'moves', icon: 'arrow-left-right', label: 'Stock Movements', perm: 'inventory' },\n  { id: 'menu', icon: 'journal-richtext', label: 'Menu & Recipes', perm: 'menu' },\n  { g: 'Accounts' },\n  { id: 'vendors', icon: 'people', label: 'Vendors & Ledger', perm: 'accounts' },\n  { id: 'payments', icon: 'wallet2', label: 'Vendor Payments', perm: 'accounts' },\n  { id: 'expenses', icon: 'piggy-bank', label: 'Expenses', perm: 'accounts' },\n  { id: 'sessions', icon: 'cash-stack', label: 'Cash Sessions', perm: 'reports' },\n  { id: 'staff', icon: 'person-lines-fill', label: 'Cashier Accounts', perm: 'reports' },\n  { g: 'Reports' },\n  { id: 'reports', icon: 'bar-chart-line', label: 'Sales Report', perm: 'reports' },\n  { id: 'pnl', icon: 'graph-up-arrow', label: 'Profit & Loss', perm: 'reports' },\n  { id: 'bs', icon: 'bank', label: 'Balance Sheet', perm: 'reports' },\n  { id: 'stockreport', icon: 'clipboard-data', label: 'Stock Report', perm: 'reports' },\n  { g: 'Admin' },\n  { id: 'settings', icon: 'gear', label: 'Settings', perm: 'admin' },\n  { g: 'Help' },\n  { id: 'myaccount', icon: 'person-vcard', label: 'My Account', perm: 'any' },\n  { id: 'help', icon: 'question-circle', label: 'Help & User Guide', perm: 'any' }\n];\nfunction renderNav() {\n  let html = '', pendingGroup = '';\n  NAV.forEach(n => {\n    if (n.g) { pendingGroup = n.g; return; }\n    if (!can(n.perm)) return;\n    if (pendingGroup) { html += `<div class=\"grp\">${pendingGroup}</div>`; pendingGroup = ''; }\n    const bd = n.badge ? n.badge() : 0;\n    html += `<a class=\"nv ${PAGE === n.id ? 'active' : ''}\" onclick=\"go('${n.id}')\"><i class=\"bi bi-${n.icon}\"></i>${n.label}${bd ? `<span class=\"badge rounded-pill bg-danger\">${bd}</span>` : ''}</a>`;\n  });\n  $('nav').innerHTML = html;\n}\nfunction go(page) {\n  PAGE = page;\n  document.body.classList.remove('nav-open');\n  document.body.classList.toggle('on-pos', page === 'pos');\n  renderNav();\n  renderPage();\n  window.scrollTo(0, 0);\n}\nfunction renderPage(soft) {\n  const n = NAV.find(x => x.id === PAGE);\n  $('pageTitle').textContent = n ? n.label : '';\n  const fn = PAGES[PAGE];\n  if (fn) fn(soft);\n  updateCartBar();\n}\nfunction needBranch() {\n  if (B.branchId === 'ALL') { $('content').innerHTML = `<div class=\"cardx\"><div class=\"empty\"><i class=\"bi bi-shop fs-1 d-block mb-2\"></i>Select a branch from the top bar to use this page.</div></div>`; return true; }\n  return false;\n}\n\n/* ================================================================ MODAL */\nlet MDL = null;\nfunction modal(o) {\n  $('mdlTitle').innerHTML = o.title;\n  $('mdlBody').innerHTML = o.body;\n  $('mdlDlg').className = 'modal-dialog modal-dialog-scrollable modal-dialog-centered ' + (o.size ? 'modal-' + o.size : '');\n  $('mdlFoot').innerHTML = (o.foot || '') + `<button class=\"btn btn-light\" data-bs-dismiss=\"modal\">${o.cancelText || 'Close'}</button>` +\n    (o.onSave ? `<button class=\"btn btn-brand\" id=\"mdlSave\">${o.saveText || 'Save'}</button>` : '');\n  if (!MDL) MDL = new bootstrap.Modal($('mdl'));\n  if (o.onSave) $('mdlSave').onclick = async () => {\n    const b = $('mdlSave'); b.disabled = true;\n    try { const ok = await o.onSave(); if (ok) MDL.hide(); } finally { b.disabled = false; }\n  };\n  MDL.show();\n  if (o.after) setTimeout(o.after, 50);\n}\nconst closeModal = () => MDL && MDL.hide();\nlet ASK = null;\n// in-page replacement for confirm() / prompt(): resolves true/false, or the typed text / null\nfunction askBox(msg, input) {\n  if (!ASK) ASK = new bootstrap.Modal($('ask'));\n  $('askMsg').textContent = msg;\n  $('askIn').style.display = input ? '' : 'none'; $('askIn').value = '';\n  return new Promise(done => {\n    let res = input ? null : false;\n    $('askYes').onclick = () => { res = input ? $('askIn').value.trim() : true; ASK.hide(); };\n    $('askNo').onclick = () => ASK.hide();\n    $('askIn').onkeydown = e => { if (e.key === 'Enter') $('askYes').click(); };\n    $('ask').addEventListener('hidden.bs.modal', () => { if ($('mdl').classList.contains('show')) document.body.classList.add('modal-open'); done(res); }, { once: true });\n    ASK.show();\n    if (input) setTimeout(() => $('askIn').focus(), 300);\n  });\n}\nconst confirmBox = msg => askBox(msg, false);\nconst val = id => { const e = $(id); return e ? e.value.trim() : ''; };\nconst field = (id, label, input, col) => `<div class=\"${col || 'col-12'}\"><label class=\"form-label\" for=\"${id}\">${label}</label>${input}</div>`;\nconst inp = (id, v, type, extra) => `<input id=\"${id}\" class=\"form-control\" type=\"${type || 'text'}\" value=\"${esc(v == null ? '' : v)}\" ${extra || ''}>`;\nconst sel = (id, opts, extra) => `<select id=\"${id}\" class=\"form-select\" ${extra || ''}>${opts}</select>`;\n\n/* ================================================================ LINE EDITOR (recipe, bill, adjust, transfer, deal) */\nfunction matOptions(sel) {\n  return '<option value=\"\">-- Material --</option>' + B.materials.filter(m => m.active || m.id === sel).slice().sort(byName)\n    .map(m => opt(m.id, m.name + ' (' + m.unit + ')', sel)).join('');\n}\nfunction unitOptionsFor(matId, sel) {\n  const m = B.materials.find(x => x.id === matId);\n  if (!m) return opt('', '-');\n  const u = B.units.find(x => x.name === m.unit);\n  const list = B.units.filter(x => u && x.base === u.base);\n  return list.map(x => opt(x.name, x.name, sel || m.unit)).join('');\n}\nfunction unitFactor(from, to) {\n  if (from === to) return 1;\n  const f = B.units.find(x => x.name === from), t = B.units.find(x => x.name === to);\n  if (!f || !t || f.base !== t.base) return 0;\n  return f.factor / t.factor;\n}\n// pretty quantity: 2500 GRM -> 2.5 KG\nfunction nice(qty, unit) {\n  const u = B.units.find(x => x.name === unit);\n  if (!u || u.factor !== 1 || Math.abs(qty) < 1000) return qf(qty) + ' ' + unit;\n  const big = B.units.filter(x => x.base === u.base && x.factor > 1 && x.factor <= Math.abs(qty) && Number.isInteger(Math.log10(x.factor)))\n    .sort((a, b) => b.factor - a.factor)[0];\n  return big ? qf(qty / big.factor) + ' ' + big.name : qf(qty) + ' ' + unit;\n}\nconst LE = {};\nfunction lineEditor(key, cfg) {\n  LE[key] = cfg;\n  const head = `<div class=\"le-row le-head\" style=\"grid-template-columns:${cfg.grid}\">${cfg.cols.map(c => `<div>${c}</div>`).join('')}</div>`;\n  return `${head}<div id=\"le_${key}\"></div><button type=\"button\" class=\"btn btn-sm btn-outline-secondary mt-1\" onclick=\"leAdd('${key}')\"><i class=\"bi bi-plus-lg\"></i> Add line</button>`;\n}\nfunction leAdd(key, data) {\n  const cfg = LE[key], div = document.createElement('div');\n  div.className = 'le-row'; div.style.gridTemplateColumns = cfg.grid;\n  div.innerHTML = cfg.row(data || {}) + `<button type=\"button\" class=\"btn btn-sm btn-light text-danger\" onclick=\"this.parentNode.remove();leChange('${key}')\"><i class=\"bi bi-x-lg\"></i></button>`;\n  $('le_' + key).appendChild(div);\n  if (cfg.init) cfg.init(div, data || {});\n  div.querySelectorAll('input,select').forEach(e => e.addEventListener('input', () => { if (cfg.onRow) cfg.onRow(div, e); leChange(key); }));\n  leChange(key);\n}\nfunction leRows(key) { return Array.from($('le_' + key).children); }\nfunction leChange(key) { const c = LE[key]; if (c && c.onChange) c.onChange(); }\n\n/* ================================================================ DASHBOARD */\nconst PAGES = {};\nPAGES.dashboard = async function () {\n  $('content').innerHTML = `<div class=\"row g-3\" id=\"dk\"></div><div class=\"row g-3 mt-1\"><div class=\"col-lg-7\" id=\"dTop\"></div><div class=\"col-lg-5\" id=\"dLow\"></div></div>`;\n  const low = B.materials.filter(m => m.active && m.stock <= m.reorder);\n  $('dLow').innerHTML = `<div class=\"cardx\"><div class=\"hd\"><h6><i class=\"bi bi-exclamation-triangle text-danger\"></i> Low Stock (${low.length})</h6></div>\n    <div class=\"tw\" style=\"max-height:420px\">${low.length ? `<table class=\"tbl\"><tr><th>Material</th><th class=\"num\">Stock</th><th class=\"num\">Reorder</th></tr>${low.map(m =>\n      `<tr><td>${esc(m.name)}</td><td class=\"num ${m.stock <= 0 ? 'text-danger fw-bold' : ''}\">${nice(m.stock, m.unit)}</td><td class=\"num text-mut\">${nice(m.reorder, m.unit)}</td></tr>`).join('')}</table>` : '<div class=\"empty\">All stock is above reorder level.</div>'}</div></div>`;\n  const r = await run('getReport', { from: today(), to: today() });\n  if (!r || PAGE !== 'dashboard') return;\n  $('dk').innerHTML = [\n    kpi(\"Today's Sales\", money(r.sales), 'cash-stack', 'ic-o'),\n    kpi('Paid Orders', r.paidOrders + (r.pending ? ` <small class=\"text-warning\">(${r.pending} pending)</small>` : ''), 'receipt', 'ic-b'),\n    kpi('Gross Profit', money(r.grossProfit), 'graph-up-arrow', 'ic-g'),\n    kpi('Expenses', money(r.expenses), 'wallet2', 'ic-r')\n  ].map(x => `<div class=\"col-6 col-xl-3\">${x}</div>`).join('');\n  $('dTop').innerHTML = `<div class=\"cardx\"><div class=\"hd\"><h6><i class=\"bi bi-trophy text-brand\"></i> Today's Top Items</h6></div><div class=\"tw\">\n    ${r.items.length ? `<table class=\"tbl\"><tr><th>Item</th><th class=\"num\">Qty</th><th class=\"num\">Sale</th></tr>${r.items.slice(0, 10).map(i =>\n      `<tr><td>${esc(i.name)}${i.type === 'Deal' ? ' <span class=\"pill p-info\">Deal</span>' : ''}</td><td class=\"num\">${fmt(i.qty)}</td><td class=\"num\">${fmt2(i.amount)}</td></tr>`).join('')}</table>` : '<div class=\"empty\">No sales yet today.</div>'}</div></div>`;\n};\nconst neg = n => N(n) ? '-' + fmt2(n) : fmt2(0);\nconst kpi = (t, v, icon, cls) => `<div class=\"cardx kpi\"><div class=\"ic ${cls}\"><i class=\"bi bi-${icon}\"></i></div><div><div class=\"t\">${t}</div><div class=\"v\">${v}</div></div></div>`;\n\n/* ================================================================ POS */\nPAGES.pos = function (soft) {\n  if (needBranch()) return;\n  if (!META.orderType) META.orderType = csv(B.settings.Order_Types)[0] || 'Dine-In';\n  const cats = ['All', 'Deals', ...Array.from(new Set(B.menu.filter(m => m.active).map(m => m.category)))];\n  if (soft && $('posTiles')) { renderTiles(); renderCart(); return; }\n  $('content').innerHTML = `<div class=\"row g-3\">\n    <div class=\"col-lg-8\">\n      <div class=\"d-flex gap-2 mb-2\"><div class=\"input-group\"><span class=\"input-group-text bg-white\"><i class=\"bi bi-search\"></i></span>\n        <input id=\"posQ\" class=\"form-control\" placeholder=\"Search items…\" value=\"${esc(POSQ)}\" oninput=\"POSQ=this.value;renderTiles()\"></div></div>\n      <div class=\"chips mb-3\" id=\"posCats\">${cats.map(c => `<button class=\"chip ${c === POSCAT ? 'on' : ''}\" onclick=\"POSCAT='${esc(c)}';PAGES.pos()\">${esc(c)}</button>`).join('')}</div>\n      <div class=\"tiles\" id=\"posTiles\"></div>\n    </div>\n    <div class=\"col-lg-4\"><div class=\"cardx cart\" id=\"cartBox\">\n      <div class=\"hd\"><h6><i class=\"bi bi-bag\"></i> Current Order</h6><button class=\"btn btn-sm btn-link text-danger ms-auto\" onclick=\"CART=[];renderCart()\">Clear</button></div>\n      <div class=\"bd\">\n        <div class=\"seg mb-2\" id=\"otSeg\">${csv(B.settings.Order_Types).map(t => `<button class=\"${t === META.orderType ? 'on' : ''}\" onclick=\"META.orderType='${esc(t)}';PAGES.pos()\">${esc(t)}</button>`).join('')}</div>\n        <div class=\"row g-2 mb-2\">\n          <div class=\"col-4\"><input class=\"form-control form-control-sm\" placeholder=\"Table #\" value=\"${esc(META.tableNo)}\" oninput=\"META.tableNo=this.value\"></div>\n          <div class=\"col-8\"><input class=\"form-control form-control-sm\" placeholder=\"Customer name\" value=\"${esc(META.customer)}\" oninput=\"META.customer=this.value\"></div>\n          ${META.orderType.toLowerCase().indexOf('deliver') !== -1 ? `<div class=\"col-12\"><input class=\"form-control form-control-sm\" placeholder=\"Phone / Address\" value=\"${esc(META.phone)}\" oninput=\"META.phone=this.value\"></div>` : ''}\n        </div>\n        <div class=\"lines\" id=\"cartLines\"></div>\n        <div class=\"mt-2\" id=\"cartTot\"></div>\n        <input class=\"form-control form-control-sm mt-2\" placeholder=\"Kitchen note (optional)\" value=\"${esc(META.note)}\" oninput=\"META.note=this.value\">\n        <div class=\"d-grid gap-2 mt-3\">\n          <button class=\"btn btn-outline-dark\" onclick=\"sendOrder(false)\"><i class=\"bi bi-send\"></i> Send to Cashier</button>\n          ${can('cashier') ? `<button class=\"btn btn-brand btn-lg\" onclick=\"sendOrder(true)\"><i class=\"bi bi-cash\"></i> Pay Now</button>` : ''}\n        </div>\n      </div></div></div>\n  </div>`;\n  renderTiles(); renderCart();\n};\n// how many portions can be made from current stock (for the badge on tiles)\nfunction canMake(recipe) {\n  let n = Infinity;\n  recipe.forEach(r => {\n    const m = B.materials.find(x => x.id === r.materialId);\n    if (!m) return;\n    const need = r.qty * unitFactor(r.unit || m.unit, m.unit);\n    if (need > 0) n = Math.min(n, Math.floor(m.stock / need + 1e-9));\n  });\n  return n;\n}\nfunction renderTiles() {\n  const q = POSQ.toLowerCase();\n  let list = [];\n  if (POSCAT === 'All' || POSCAT === 'Deals') list = list.concat(B.deals.filter(d => d.active).map(d => ({ type: 'Deal', id: d.id, name: d.name, price: d.price })));\n  if (POSCAT !== 'Deals') list = list.concat(B.menu.filter(m => m.active && (POSCAT === 'All' || m.category === POSCAT)).map(m => ({ type: 'Item', id: m.id, name: m.name, price: m.price, make: canMake(m.recipe) })));\n  list = list.filter(x => !q || x.name.toLowerCase().includes(q));\n  const neg = (B.settings.Allow_Negative_Stock || '').toLowerCase() === 'yes';\n  $('posTiles').innerHTML = list.length ? list.map(x => {\n    const out = x.type === 'Item' && x.make <= 0 && !neg;\n    return `<div class=\"tile ${out ? 'out' : ''}\" onclick=\"addCart('${x.type}','${x.id}')\">\n      ${x.type === 'Deal' ? '<span class=\"tag pill p-info\">DEAL</span>' : out ? '<span class=\"tag pill p-bad\">OUT</span>' : (x.make !== Infinity && x.make <= 5 ? `<span class=\"tag pill p-warn\">${x.make} left</span>` : '')}\n      <div class=\"n\">${esc(x.name)}</div><div class=\"p\">${money(x.price)}</div></div>`;\n  }).join('') : '<div class=\"empty\" style=\"grid-column:1/-1\">No items. Add items in Menu & Recipes.</div>';\n}\nfunction addCart(type, id) {\n  const src = type === 'Deal' ? B.deals.find(d => d.id === id) : B.menu.find(m => m.id === id);\n  if (!src) return;\n  const l = CART.find(c => c.type === type && c.id === id);\n  if (l) l.qty++; else CART.push({ type, id, name: src.name, price: src.price, qty: 1 });\n  renderCart();\n}\nfunction chgQty(i, d) { CART[i].qty += d; if (CART[i].qty <= 0) CART.splice(i, 1); renderCart(); }\nfunction cartSub() { return CART.reduce((s, l) => s + l.price * l.qty, 0); }\nfunction renderCart() {\n  if (!$('cartLines')) return;\n  $('cartLines').innerHTML = CART.length ? CART.map((l, i) => `<div class=\"cl\"><div class=\"nm\">${esc(l.name)}<div class=\"text-mut small\">${money(l.price)}</div></div>\n    <button class=\"qbtn\" onclick=\"chgQty(${i},-1)\"><i class=\"bi bi-dash\"></i></button><b style=\"min-width:22px;text-align:center\">${l.qty}</b>\n    <button class=\"qbtn\" onclick=\"chgQty(${i},1)\"><i class=\"bi bi-plus\"></i></button><div style=\"min-width:70px;text-align:right\" class=\"fw-bold\">${fmt2(l.price * l.qty)}</div></div>`).join('')\n    : '<div class=\"empty py-4\"><i class=\"bi bi-basket fs-2 d-block\"></i>Tap an item to add it</div>';\n  const sub = cartSub(), tx = N(B.settings.Tax_Percent), tax = sub * tx / 100;\n  $('cartTot').innerHTML = `<div class=\"tot\"><span>Subtotal</span><span>${fmt2(sub)}</span></div>${tx ? `<div class=\"tot\"><span>Tax ${tx}%</span><span>${fmt2(tax)}</span></div>` : ''}\n    <div class=\"tot big\"><span>Total</span><span>${money(sub + tax)}</span></div>`;\n  updateCartBar();\n}\nfunction updateCartBar() {\n  const n = CART.reduce((s, l) => s + l.qty, 0);\n  document.body.classList.toggle('has-cart', n > 0 && PAGE === 'pos');\n  $('cbCount').innerHTML = `<i class=\"bi bi-bag\"></i> ${n} items`;\n  $('cbTotal').textContent = B ? money(cartSub()) : '';\n}\nasync function sendOrder(payNow) {\n  if (!CART.length) return toast('Cart is empty.', 'warning');\n  const lines = CART.map(l => ({ type: l.type, id: l.id, qty: l.qty }));\n  const base = Object.assign({ lines }, META);\n  if (payNow) {\n    return payModal({ subtotal: cartSub(), title: 'Pay Now' }, async pay => {\n      const r = await run('createOrder', Object.assign(base, { payNow: true }, pay));\n      if (!r) return false;\n      afterOrder(); toast('Order ' + r.orderNo + ' paid ✔');\n      printReceipt(r.receipt);\n      return true;\n    });\n  }\n  const r = await run('createOrder', base);\n  if (r) { afterOrder(); toast('Order ' + r.orderNo + ' sent to cashier ✔'); }\n}\nfunction afterOrder() { CART = []; META = { orderType: META.orderType, tableNo: '', customer: '', phone: '', note: '' }; PAGES.pos(); renderNav(); }\n\n/* payment modal (POS Pay Now and Cashier) */\nfunction payModal(o, onPay) {\n  const methods = csv(B.settings.Pay_Methods), tx = N(B.settings.Tax_Percent);\n  modal({\n    title: '<i class=\"bi bi-cash-coin text-brand\"></i> ' + esc(o.title), saveText: 'Confirm Payment',\n    body: `<div class=\"row g-2\">\n      <div class=\"col-12\"><div class=\"tot\"><span>Subtotal</span><b>${fmt2(o.subtotal)}</b></div></div>\n      <div class=\"col-8\"><label class=\"form-label\">Discount</label><input id=\"pDisc\" type=\"number\" min=\"0\" class=\"form-control\" value=\"0\"></div>\n      <div class=\"col-4\"><label class=\"form-label\">Type</label><select id=\"pDT\" class=\"form-select\">${opt('Rs', cur())}${opt('%', '%')}</select></div>\n      <div class=\"col-12\" id=\"pCalc\"></div>\n      <div class=\"col-12\"><label class=\"form-label\">Payment method</label><div class=\"seg\" id=\"pM\">${methods.map((m, i) => `<button type=\"button\" class=\"${i ? '' : 'on'}\" data-m=\"${esc(m)}\">${esc(m)}</button>`).join('')}</div></div>\n      <div class=\"col-12\"><label class=\"form-label\">Received amount</label><input id=\"pRec\" type=\"number\" min=\"0\" class=\"form-control form-control-lg\"></div>\n      <div class=\"col-12\"><div class=\"tot big text-success\"><span>Change</span><span id=\"pChg\">0.00</span></div></div>\n    </div>`,\n    after: () => {\n      let method = methods[0] || 'Cash', touched = false;\n      const total = () => {\n        let d = N($('pDisc').value);\n        if ($('pDT').value === '%') d = o.subtotal * Math.min(Math.max(d, 0), 100) / 100;\n        d = Math.min(Math.max(d, 0), o.subtotal);\n        const tax = (o.subtotal - d) * tx / 100;\n        return { d, tax, total: Math.round((o.subtotal - d + tax) * 100) / 100 };\n      };\n      const upd = () => {\n        const t = total();\n        $('pCalc').innerHTML = `${t.d ? `<div class=\"tot text-danger\"><span>Discount</span><span>- ${fmt2(t.d)}</span></div>` : ''}${tx ? `<div class=\"tot\"><span>Tax ${tx}%</span><span>${fmt2(t.tax)}</span></div>` : ''}<div class=\"tot big\"><span>Total</span><span>${money(t.total)}</span></div>`;\n        if (!touched) $('pRec').value = t.total;\n        $('pChg').textContent = fmt2(Math.max(N($('pRec').value) - t.total, 0));\n      };\n      ['pDisc', 'pDT'].forEach(id => $(id).addEventListener('input', upd));\n      $('pRec').addEventListener('input', () => { touched = true; upd(); });\n      $('pM').querySelectorAll('button').forEach(b => b.onclick = () => { $('pM').querySelectorAll('button').forEach(x => x.classList.remove('on')); b.classList.add('on'); method = b.dataset.m; });\n      upd(); $('pRec').select();\n      payModal.get = () => ({ discount: N($('pDisc').value), discType: $('pDT').value, payMethod: method, paidAmount: $('pRec').value === '' ? '' : N($('pRec').value) });\n    },\n    onSave: () => onPay(payModal.get())\n  });\n}\n\n/* ================================================================ CASHIER */\nPAGES.cashier = function () {\n  if (needBranch()) return;\n  const list = B.pending.slice().sort((a, b) => a.date < b.date ? -1 : 1);\n  $('content').innerHTML = `<div class=\"d-flex mb-3 align-items-center\"><div class=\"text-mut\">${list.length} pending order(s)</div>\n    <button class=\"btn btn-light ms-auto\" onclick=\"refresh()\"><i class=\"bi bi-arrow-clockwise\"></i> Refresh</button></div>\n    <div class=\"row g-3\">${list.length ? list.map(o => `<div class=\"col-md-6 col-xl-4\"><div class=\"cardx ord-card h-100 d-flex flex-column\">\n      <div class=\"hd\"><h6>${esc(o.no)}</h6><span class=\"pill p-warn\">${esc(o.type)}${o.table ? ' · T' + esc(o.table) : ''}</span><span class=\"ms-auto small text-mut\">${esc(o.date.substring(11, 16))}</span></div>\n      <div class=\"bd flex-fill\">${o.customer ? `<div class=\"small mb-1\"><i class=\"bi bi-person\"></i> ${esc(o.customer)} ${esc(o.phone)}</div>` : ''}\n        ${o.lines.map(l => `<div class=\"d-flex small py-1 border-bottom\"><span class=\"me-2 fw-bold\">${l.qty}×</span><span class=\"flex-fill\">${esc(l.name)}</span><span>${fmt2(l.subtotal)}</span></div>`).join('')}\n        ${o.note ? `<div class=\"small text-mut mt-2\"><i class=\"bi bi-chat-left-text\"></i> ${esc(o.note)}</div>` : ''}\n        <div class=\"d-flex justify-content-between mt-2 fw-bold fs-5\"><span>Total</span><span>${money(o.total)}</span></div>\n        <div class=\"small text-mut\">By ${esc(o.taker)}</div></div>\n      <div class=\"p-3 pt-0 d-flex gap-2\"><button class=\"btn btn-brand flex-fill\" onclick=\"collect('${o.id}')\"><i class=\"bi bi-cash\"></i> Collect Payment</button>\n        <button class=\"btn btn-outline-danger\" title=\"Cancel\" onclick=\"cancelOrd('${o.id}')\"><i class=\"bi bi-x-circle\"></i></button></div></div></div>`).join('')\n      : '<div class=\"col-12\"><div class=\"cardx\"><div class=\"empty\"><i class=\"bi bi-check2-circle fs-1 d-block\"></i>No pending orders.</div></div></div>'}</div>`;\n};\nfunction collect(id) {\n  const o = B.pending.find(x => x.id === id);\n  if (!o) return;\n  payModal({ subtotal: o.subtotal, title: 'Payment · ' + o.no }, async pay => {\n    const r = await run('payOrder', Object.assign({ orderId: id }, pay));\n    if (!r) return false;\n    toast('Payment received ✔'); printReceipt(r.receipt); PAGES.cashier(); return true;\n  });\n}\nasync function cancelOrd(id) {\n  const reason = await askBox('Reason for cancelling (optional):', true);\n  if (reason === null) return;\n  if (await run('cancelOrder', { orderId: id, reason }, 'Order cancelled.')) PAGES.cashier();\n}\n\n/* ================================================================ RECEIPT / PRINT */\nfunction receiptHtml(o) {\n  const br = B.branches.find(b => b.id === o.branchId) || {};\n  return `<div class=\"rc\"><div style=\"text-align:center\"><b style=\"font-size:15px\">${esc(B.settings.Business_Name)}</b><br>${esc(br.name || '')}${br.address ? '<br>' + esc(br.address) : ''}${br.phone ? '<br>' + esc(br.phone) : ''}</div><hr>\n    Order: <b>${esc(o.no)}</b> (${esc(o.type)}${o.table ? ' T-' + esc(o.table) : ''})<br>Date: ${esc(o.paidAt || o.date)}<br>${o.customer ? 'Customer: ' + esc(o.customer) + '<br>' : ''}Cashier: ${esc(o.cashier)}<hr>\n    <table>${o.lines.map(l => `<tr><td colspan=\"2\">${esc(l.name)}</td></tr><tr><td>${l.qty} x ${fmt2(l.price)}</td><td class=\"r\">${fmt2(l.subtotal)}</td></tr>`).join('')}</table><hr>\n    <table><tr><td>Subtotal</td><td class=\"r\">${fmt2(o.subtotal)}</td></tr>${o.discount ? `<tr><td>Discount</td><td class=\"r\">-${fmt2(o.discount)}</td></tr>` : ''}${o.tax ? `<tr><td>Tax</td><td class=\"r\">${fmt2(o.tax)}</td></tr>` : ''}\n    <tr><td><b>TOTAL</b></td><td class=\"r\"><b>${fmt2(o.total)}</b></td></tr><tr><td>Paid (${esc(o.method)})</td><td class=\"r\">${fmt2(o.paid)}</td></tr>${o.change ? `<tr><td>Change</td><td class=\"r\">${fmt2(o.change)}</td></tr>` : ''}</table><hr>\n    <div style=\"text-align:center\">${esc(B.settings.Receipt_Footer)}</div></div>`;\n}\nfunction printReceipt(o) {\n  if (!o) return;\n  const w = localStorage.getItem('rpos_paper') || '80';\n  const inner = receiptHtml(o);\n  try {   // Android APK wrapper: native print bridge\n    const bridge = window.AndroidBridge || (window.parent && window.parent.AndroidBridge);\n    if (bridge && bridge.printReceipt) {\n      bridge.printReceipt('<html><head><meta charset=\"utf-8\"><style>body{font:12px/1.35 monospace;color:#000;margin:0;width:' + (w === '80' ? '72mm' : '48mm') + '}table{width:100%;border-collapse:collapse}td{vertical-align:top;padding:1px 0}.r{text-align:right}hr{border:0;border-top:1px dashed #000;margin:4px 0}</style></head><body>' + inner + '</body></html>', Number(w));\n      return;\n    }\n  } catch (e) {}\n  $('pageStyle').textContent = `@page { size:${w}mm auto; margin:2mm; }`;\n  $('print').innerHTML = `<div style=\"width:${w === '80' ? '72mm' : '48mm'}\">${inner}</div>`;\n  setTimeout(() => window.print(), 250);\n}\nfunction printDoc(title, html) {\n  $('pageStyle').textContent = '@page { size: A4; margin: 12mm; }';\n  $('print').innerHTML = `<div class=\"doc\"><h3 style=\"margin:0\">${esc(B.settings.Business_Name)}</h3><h4>${esc(title)}</h4>${html}</div>`;\n  setTimeout(() => window.print(), 250);\n}\n\n/* ================================================================ ORDERS HISTORY */\nlet ORD = { from: '', to: '', status: '', list: [] };\nPAGES.orders = async function () {\n  ORD.from = ORD.from || today(); ORD.to = ORD.to || today();\n  $('content').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\">\n      <div><label class=\"form-label\">From</label><input type=\"date\" id=\"oF\" class=\"form-control form-control-sm\" value=\"${ORD.from}\"></div>\n      <div><label class=\"form-label\">To</label><input type=\"date\" id=\"oT\" class=\"form-control form-control-sm\" value=\"${ORD.to}\"></div>\n      <div><label class=\"form-label\">Status</label><select id=\"oS\" class=\"form-select form-select-sm\">${['', 'Paid', 'Pending', 'Cancelled', 'Void'].map(s => opt(s, s || 'All', ORD.status)).join('')}</select></div>\n      <button class=\"btn btn-sm btn-dark\" onclick=\"ORD.from=val('oF');ORD.to=val('oT');ORD.status=val('oS');PAGES.orders()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    </div><div class=\"tw\" id=\"oList\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getOrders', { from: ORD.from, to: ORD.to, status: ORD.status });\n  if (!r || PAGE !== 'orders') return;\n  ORD.list = r;\n  const paid = r.filter(o => o.status === 'Paid');\n  $('oList').innerHTML = r.length ? `<table class=\"tbl\"><tr><th>Order #</th><th>Date</th>${B.branchId === 'ALL' ? '<th>Branch</th>' : ''}<th>Type</th><th>Customer</th><th>Status</th><th>Method</th><th class=\"num\">Total</th><th></th></tr>\n    ${r.map(o => `<tr><td class=\"fw-bold\">${esc(o.no)}</td><td class=\"small\">${esc(o.date)}</td>${B.branchId === 'ALL' ? `<td>${esc(o.branch)}</td>` : ''}<td>${esc(o.type)}${o.table ? ' · T' + esc(o.table) : ''}</td><td>${esc(o.customer)}</td>\n      <td>${statusPill(o.status)}</td><td>${esc(o.method)}</td><td class=\"num fw-bold\">${fmt2(o.total)}</td>\n      <td class=\"text-end\"><button class=\"btn btn-sm btn-light\" onclick=\"viewOrder('${o.id}')\"><i class=\"bi bi-eye\"></i></button></td></tr>`).join('')}\n    ${can('reports') ? `<tfoot><tr><td colspan=\"${B.branchId === 'ALL' ? 7 : 6}\">Paid: ${paid.length} orders</td><td class=\"num\">${fmt2(paid.reduce((s, o) => s + o.total, 0))}</td><td></td></tr></tfoot>` : ''}</table>`\n    : '<div class=\"empty\">No orders in this period.</div>';\n};\nconst statusPill = s => `<span class=\"pill ${({ Paid: 'p-ok', Pending: 'p-warn', Cancelled: 'p-mut', Void: 'p-bad' })[s] || 'p-mut'}\">${esc(s)}</span>`;\nfunction viewOrder(id) {\n  const o = ORD.list.find(x => x.id === id);\n  modal({\n    title: 'Order ' + esc(o.no) + ' ' + statusPill(o.status),\n    body: `<div class=\"small text-mut mb-2\">${esc(o.date)} · ${esc(o.type)}${o.table ? ' · Table ' + esc(o.table) : ''} · Taker: ${esc(o.taker)}${o.cashier ? ' · Cashier: ' + esc(o.cashier) : ''}</div>\n      ${o.customer ? `<div class=\"mb-2\"><i class=\"bi bi-person\"></i> ${esc(o.customer)} ${esc(o.phone)}</div>` : ''}\n      <table class=\"tbl\">${o.lines.map(l => `<tr><td>${l.qty} × ${esc(l.name)}</td><td class=\"num\">${fmt2(l.subtotal)}</td></tr>`).join('')}\n      <tr><td>Subtotal</td><td class=\"num\">${fmt2(o.subtotal)}</td></tr>${o.discount ? `<tr><td>Discount</td><td class=\"num\">-${fmt2(o.discount)}</td></tr>` : ''}${o.tax ? `<tr><td>Tax</td><td class=\"num\">${fmt2(o.tax)}</td></tr>` : ''}\n      <tr><td class=\"fw-bold\">Total</td><td class=\"num fw-bold\">${money(o.total)}</td></tr>${o.status === 'Paid' && can('reports') ? `<tr><td class=\"text-mut\">Recipe cost</td><td class=\"num text-mut\">${fmt2(o.cost)}</td></tr>` : ''}</table>\n      ${o.note ? `<div class=\"small text-mut mt-2\">${esc(o.note)}</div>` : ''}`,\n    foot: (o.status === 'Paid' ? `<button class=\"btn btn-outline-dark\" onclick='printReceipt(ORD.list.find(x=>x.id===\"${o.id}\"))'><i class=\"bi bi-printer\"></i> Reprint</button>` : '') +\n      (o.status === 'Paid' && can('reports') ? `<button class=\"btn btn-outline-danger\" onclick=\"voidOrd('${o.id}')\"><i class=\"bi bi-slash-circle\"></i> Void</button>` : '')\n  });\n}\nasync function voidOrd(id) {\n  const reason = await askBox('Reason for void (stock will be returned):', true);\n  if (!reason) return;\n  if (await run('voidOrder', { orderId: id, reason }, 'Order voided and stock returned.')) { closeModal(); refresh(); }\n}\n\n/* ================================================================ STOCK */\nlet STQ = '', STCAT = '';\nPAGES.stock = function () {\n  const cats = Array.from(new Set(B.materials.map(m => m.category))).sort();\n  const all = B.branchId === 'ALL';\n  $('content').innerHTML = `<div class=\"row g-3 mb-3\" id=\"sk\"></div>\n  <div class=\"cardx\"><div class=\"hd toolbar\">\n    <input class=\"form-control form-control-sm\" style=\"max-width:220px\" placeholder=\"Search material…\" value=\"${esc(STQ)}\" oninput=\"STQ=this.value;stockTable()\">\n    <select class=\"form-select form-select-sm\" onchange=\"STCAT=this.value;stockTable()\">${opt('', 'All categories', STCAT)}${cats.map(c => opt(c, c, STCAT)).join('')}</select>\n    <div class=\"ms-auto d-flex gap-2 flex-wrap\">\n      ${all ? '' : `<button class=\"btn btn-sm btn-outline-danger\" onclick=\"adjustModal('WASTAGE')\"><i class=\"bi bi-trash3\"></i> Wastage</button>\n      <button class=\"btn btn-sm btn-outline-dark\" onclick=\"adjustModal('COUNT')\"><i class=\"bi bi-clipboard-check\"></i> Stock Count</button>\n      <button class=\"btn btn-sm btn-outline-dark\" onclick=\"adjustModal('OPENING')\"><i class=\"bi bi-box-arrow-in-down\"></i> Opening Stock</button>\n      ${B.branches.filter(b => b.active).length > 1 ? `<button class=\"btn btn-sm btn-outline-primary\" onclick=\"transferModal()\"><i class=\"bi bi-arrow-left-right\"></i> Transfer</button>` : ''}`}\n      <button class=\"btn btn-sm btn-brand\" onclick=\"materialModal()\"><i class=\"bi bi-plus-lg\"></i> New Material</button>\n    </div></div><div class=\"tw\" id=\"stList\"></div></div>`;\n  const act = B.materials.filter(m => m.active);\n  $('sk').innerHTML = [\n    kpi('Materials', act.length, 'box-seam', 'ic-b'),\n    kpi('Stock Value', money(act.reduce((s, m) => s + m.value, 0)), 'currency-exchange', 'ic-g'),\n    kpi('Low Stock', act.filter(m => m.stock <= m.reorder).length, 'exclamation-triangle', 'ic-r'),\n    kpi('Out of Stock', act.filter(m => m.stock <= 0).length, 'x-octagon', 'ic-s')\n  ].map(x => `<div class=\"col-6 col-xl-3\">${x}</div>`).join('');\n  stockTable();\n};\nfunction stockTable() {\n  const q = STQ.toLowerCase();\n  const list = B.materials.filter(m => (!q || m.name.toLowerCase().includes(q)) && (!STCAT || m.category === STCAT)).sort(byName);\n  $('stList').innerHTML = list.length ? `<table class=\"tbl\"><tr><th>Material</th><th>Category</th><th>Unit</th><th class=\"num\">Stock</th><th class=\"num\">Avg Cost / unit</th><th class=\"num\">Value</th><th>Status</th><th></th></tr>\n    ${list.map(m => {\n      const st = !m.active ? '<span class=\"pill p-mut\">Inactive</span>' : m.stock <= 0 ? '<span class=\"pill p-bad\">Out</span>' : m.stock <= m.reorder ? '<span class=\"pill p-warn\">Low</span>' : '<span class=\"pill p-ok\">OK</span>';\n      return `<tr><td class=\"fw-bold\">${esc(m.name)}</td><td>${esc(m.category)}</td><td>${esc(m.unit)}</td><td class=\"num\">${nice(m.stock, m.unit)}</td>\n        <td class=\"num\">${fmt(m.avg)}</td><td class=\"num\">${fmt2(m.value)}</td><td>${st}</td>\n        <td class=\"text-end text-nowrap\"><button class=\"btn btn-sm btn-light\" onclick=\"materialModal('${m.id}')\"><i class=\"bi bi-pencil\"></i></button>\n        <button class=\"btn btn-sm btn-light text-danger\" onclick=\"delMaterial('${m.id}')\"><i class=\"bi bi-trash\"></i></button></td></tr>`;\n    }).join('')}<tfoot><tr><td colspan=\"5\">Total</td><td class=\"num\">${fmt2(list.reduce((s, m) => s + m.value, 0))}</td><td colspan=\"2\"></td></tr></tfoot></table>`\n    : '<div class=\"empty\">No materials yet. Click \"New Material\", or import from Menu &amp; Recipes &gt; Standard Recipe Library.</div>';\n}\nfunction materialModal(id) {\n  const m = B.materials.find(x => x.id === id) || { name: '', category: '', unit: 'GRM', reorder: '', active: true };\n  const cats = Array.from(new Set(B.materials.map(x => x.category)));\n  modal({\n    title: id ? 'Edit Material' : 'New Raw Material',\n    body: `<div class=\"row g-3\">${field('mN', 'Material name', inp('mN', m.name, 'text', 'placeholder=\"e.g. Chicken Boneless\"'))}\n      ${field('mC', 'Category', inp('mC', m.category, 'text', 'list=\"catList\" placeholder=\"Meat, Dairy, Vegetables…\"') + `<datalist id=\"catList\">${cats.map(c => `<option value=\"${esc(c)}\">`).join('')}</datalist>`, 'col-6')}\n      ${field('mU', 'Stock unit', sel('mU', B.units.map(u => opt(u.name, u.name + (u.base !== u.name ? ' (' + u.factor + ' ' + u.base + ')' : ''), m.unit)).join('')), 'col-6')}\n      ${field('mR', 'Reorder level (below this = Low Stock)', inp('mR', m.reorder, 'number', 'min=\"0\"'), 'col-6')}\n      ${field('mA', 'Status', sel('mA', opt('1', 'Active', m.active ? '1' : '0') + opt('0', 'Inactive', m.active ? '1' : '0')), 'col-6')}\n      <div class=\"col-12 hint\">Tip: keep the smallest unit (GRM, ML, PCS). You can still buy in KG or litres; the system converts automatically.</div></div>`,\n    onSave: async () => !!(await run('saveMaterial', { id, name: val('mN'), category: val('mC'), unit: val('mU'), reorder: val('mR'), active: val('mA') === '1' }, 'Material saved.')) && (await refreshQuiet(), true)\n  });\n}\nasync function refreshQuiet() { if (await run('boot')) renderPage(); }\nasync function delMaterial(id) {\n  const m = B.materials.find(x => x.id === id);\n  if (!await confirmBox('Delete \"' + m.name + '\"?')) return;\n  if (await run('deleteMaterial', { id }, 'Deleted.')) refreshQuiet();\n}\nfunction adjustModal(mode) {\n  const T = { WASTAGE: ['Wastage / Damage', 'Quantity wasted', 'This quantity is removed from stock.'], COUNT: ['Physical Stock Count', 'Counted stock', 'Enter the stock you physically counted. The system sets it and records the difference.'], OPENING: ['Opening Stock', 'Quantity', 'Starting stock of this branch, with its rate per unit.'] }[mode];\n  modal({\n    title: T[0], size: 'lg', saveText: 'Save',\n    body: `<div class=\"row g-3 mb-3\">${field('aD', 'Date', inp('aD', today(), 'date'), 'col-md-4')}${field('aN', 'Note', inp('aN', '', 'text', 'placeholder=\"Reason / details\"'), 'col-md-8')}</div>\n      <div class=\"hint mb-2\">${T[2]}</div>\n      ${lineEditor('adj', {\n        grid: mode === 'OPENING' ? '2fr 1fr 1fr 1fr 36px' : '2fr 1fr 1fr 36px',\n        cols: mode === 'OPENING' ? ['Material', 'Qty', 'Rate / unit', 'Current', ''] : ['Material', T[1], 'Current', ''],\n        row: d => `<select class=\"form-select form-select-sm m\">${matOptions(d.materialId)}</select><input type=\"number\" class=\"form-control form-control-sm q\" min=\"0\" step=\"any\">` +\n          (mode === 'OPENING' ? '<input type=\"number\" class=\"form-control form-control-sm r\" min=\"0\" step=\"any\">' : '') + '<div class=\"small text-mut c\"></div>',\n        onRow: (row) => { const m = B.materials.find(x => x.id === row.querySelector('.m').value); row.querySelector('.c').textContent = m ? nice(m.stock, m.unit) : ''; }\n      })}`,\n    after: () => leAdd('adj'),\n    onSave: async () => {\n      const lines = leRows('adj').map(r => ({ materialId: r.querySelector('.m').value, qty: r.querySelector('.q').value, rate: r.querySelector('.r') ? r.querySelector('.r').value : 0 })).filter(l => l.materialId);\n      return !!(await run('stockAdjust', { mode, date: val('aD'), note: val('aN'), lines }, T[0] + ' saved.')) && (renderPage(), true);\n    }\n  });\n}\nfunction transferModal() {\n  const others = B.branches.filter(b => b.active && b.id !== B.branchId);\n  modal({\n    title: 'Stock Transfer to Branch', size: 'lg', saveText: 'Transfer',\n    body: `<div class=\"row g-3 mb-3\">${field('tB', 'To branch', sel('tB', others.map(b => opt(b.id, b.name)).join('')), 'col-md-4')}${field('tD', 'Date', inp('tD', today(), 'date'), 'col-md-3')}${field('tN', 'Note', inp('tN', ''), 'col-md-5')}</div>\n      ${lineEditor('trf', { grid: '2fr 1fr 1fr 36px', cols: ['Material', 'Qty (stock unit)', 'Available', ''],\n        row: d => `<select class=\"form-select form-select-sm m\">${matOptions(d.materialId)}</select><input type=\"number\" class=\"form-control form-control-sm q\" min=\"0\" step=\"any\"><div class=\"small text-mut c\"></div>`,\n        onRow: (row) => { const m = B.materials.find(x => x.id === row.querySelector('.m').value); row.querySelector('.c').textContent = m ? nice(m.stock, m.unit) : ''; } })}`,\n    after: () => leAdd('trf'),\n    onSave: async () => {\n      const lines = leRows('trf').map(r => ({ materialId: r.querySelector('.m').value, qty: r.querySelector('.q').value })).filter(l => l.materialId);\n      return !!(await run('stockTransfer', { toBranch: val('tB'), date: val('tD'), note: val('tN'), lines }, 'Stock transferred.')) && (renderPage(), true);\n    }\n  });\n}\n\n/* ================================================================ STOCK MOVEMENTS */\nlet MV = { from: '', to: '', mat: '', type: '' };\nPAGES.moves = async function () {\n  MV.from = MV.from || today(); MV.to = MV.to || today();\n  const types = ['PURCHASE', 'SALE', 'WASTAGE', 'COUNT', 'OPENING', 'TRANSFER_IN', 'TRANSFER_OUT'];\n  $('content').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"vF\" class=\"form-control form-control-sm\" value=\"${MV.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"vT\" class=\"form-control form-control-sm\" value=\"${MV.to}\"></div>\n    <div><label class=\"form-label\">Material</label><select id=\"vM\" class=\"form-select form-select-sm\">${opt('', 'All', MV.mat)}${B.materials.slice().sort(byName).map(m => opt(m.id, m.name, MV.mat)).join('')}</select></div>\n    <div><label class=\"form-label\">Type</label><select id=\"vY\" class=\"form-select form-select-sm\">${opt('', 'All', MV.type)}${types.map(t => opt(t, t, MV.type)).join('')}</select></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"MV={from:val('vF'),to:val('vT'),mat:val('vM'),type:val('vY')};PAGES.moves()\"><i class=\"bi bi-funnel\"></i> Show</button>\n  </div><div class=\"tw\" id=\"mvList\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getMoves', { from: MV.from, to: MV.to, materialId: MV.mat, type: MV.type });\n  if (!r || PAGE !== 'moves') return;\n  const tp = t => `<span class=\"pill ${t === 'PURCHASE' || t === 'OPENING' || t === 'TRANSFER_IN' ? 'p-ok' : t === 'SALE' ? 'p-info' : t === 'WASTAGE' ? 'p-bad' : 'p-mut'}\">${t}</span>`;\n  $('mvList').innerHTML = r.length ? `<table class=\"tbl\"><tr><th>Date</th>${B.branchId === 'ALL' ? '<th>Branch</th>' : ''}<th>Material</th><th>Type</th><th class=\"num\">Qty</th><th class=\"num\">Rate</th><th class=\"num\">Value</th><th>Note</th><th>User</th></tr>\n    ${r.map(m => `<tr><td class=\"small text-nowrap\">${esc(m.date)}</td>${B.branchId === 'ALL' ? `<td>${esc(m.branch)}</td>` : ''}<td>${esc(m.material)}</td><td>${tp(m.type)}</td>\n      <td class=\"num ${m.qty < 0 ? 'text-danger' : 'text-success'}\">${m.qty > 0 ? '+' : ''}${nice(m.qty, m.unit)}</td><td class=\"num\">${fmt(m.rate)}</td><td class=\"num\">${fmt2(m.value)}</td><td class=\"small\">${esc(m.note)}</td><td class=\"small\">${esc(m.user)}</td></tr>`).join('')}</table>`\n    : '<div class=\"empty\">No stock movements.</div>';\n};\n\n/* ================================================================ PURCHASES */\nlet PB = { from: '', to: '', vendor: '', list: [] };\nPAGES.purchases = async function () {\n  PB.from = PB.from || monthStart(); PB.to = PB.to || today();\n  const vs = (B.vendors || []).slice().sort(byName);\n  $('content').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"bF\" class=\"form-control form-control-sm\" value=\"${PB.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"bT\" class=\"form-control form-control-sm\" value=\"${PB.to}\"></div>\n    <div><label class=\"form-label\">Vendor</label><select id=\"bV\" class=\"form-select form-select-sm\">${opt('', 'All', PB.vendor)}${vs.map(v => opt(v.id, v.name, PB.vendor)).join('')}</select></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"PB.from=val('bF');PB.to=val('bT');PB.vendor=val('bV');PAGES.purchases()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    ${B.branchId === 'ALL' ? '' : `<button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"billModal()\"><i class=\"bi bi-plus-lg\"></i> New Purchase Bill</button>`}\n  </div><div class=\"tw\" id=\"bList\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getBills', { from: PB.from, to: PB.to, vendorId: PB.vendor });\n  if (!r || PAGE !== 'purchases') return;\n  PB.list = r;\n  $('bList').innerHTML = r.length ? `<table class=\"tbl\"><tr><th>Date</th><th>Bill #</th><th>Vendor</th>${B.branchId === 'ALL' ? '<th>Branch</th>' : ''}<th>Items</th><th class=\"num\">Total</th><th class=\"num\">Paid with bill</th><th>By</th><th></th></tr>\n    ${r.map(b => `<tr><td>${esc(b.date)}</td><td class=\"fw-bold\">${esc(b.billNo || '-')}</td><td>${esc(b.vendor)}</td>${B.branchId === 'ALL' ? `<td>${esc(b.branch)}</td>` : ''}\n      <td class=\"small\">${b.lines.map(l => esc(l.material) + ' ' + qf(l.qty) + ' ' + esc(l.unit)).join(', ')}</td><td class=\"num fw-bold\">${fmt2(b.total)}</td><td class=\"num\">${b.paidWithBill ? fmt2(b.paidWithBill) : '-'}</td><td class=\"small\">${esc(b.by)}</td>\n      <td class=\"text-end text-nowrap\">${b.branchId === B.branchId ? `<button class=\"btn btn-sm btn-light\" onclick=\"billModal('${b.id}')\"><i class=\"bi bi-pencil\"></i></button>\n      <button class=\"btn btn-sm btn-light text-danger\" onclick=\"delBill('${b.id}')\"><i class=\"bi bi-trash\"></i></button>` : ''}</td></tr>`).join('')}\n    <tfoot><tr><td colspan=\"${B.branchId === 'ALL' ? 5 : 4}\">${r.length} bills</td><td class=\"num\">${fmt2(r.reduce((s, b) => s + b.total, 0))}</td><td colspan=\"3\"></td></tr></tfoot></table>`\n    : '<div class=\"empty\">No purchase bills in this period.</div>';\n};\nfunction billModal(id) {\n  const b = PB.list.find(x => x.id === id) || { billNo: '', vendorId: '', date: today(), note: '', lines: [] };\n  const vs = (B.vendors || []).filter(v => v.active || v.id === b.vendorId).sort(byName);\n  modal({\n    title: id ? 'Edit Purchase Bill' : 'New Purchase Bill (Stock In)', size: 'xl', saveText: 'Save Bill',\n    body: `<div class=\"row g-3 mb-3\">\n      ${field('pV', 'Vendor <a href=\"#\" class=\"ms-1 small\" onclick=\"vendorModal(null,true);return false\">+ new</a>', sel('pV', '<option value=\"\">-- Vendor --</option>' + vs.map(v => opt(v.id, v.name, b.vendorId)).join('')), 'col-md-4')}\n      ${field('pB', 'Bill #', inp('pB', b.billNo, 'text', 'placeholder=\"Vendor bill number\"'), 'col-md-3')}\n      ${field('pD', 'Bill date', inp('pD', b.date, 'date'), 'col-md-2')}\n      ${field('pN', 'Note', inp('pN', b.note), 'col-md-3')}</div>\n      ${lineEditor('bill', { grid: '2.2fr 1fr .9fr 1.1fr 1.6fr 36px', cols: ['Material', 'Qty', 'Unit', 'Amount', 'Rate (per stock unit)', ''],\n        row: d => `<select class=\"form-select form-select-sm m\">${matOptions(d.materialId)}</select><input type=\"number\" class=\"form-control form-control-sm q\" min=\"0\" step=\"any\" value=\"${d.qty || ''}\">\n          <select class=\"form-select form-select-sm u\">${unitOptionsFor(d.materialId, d.unit)}</select><input type=\"number\" class=\"form-control form-control-sm a\" min=\"0\" step=\"any\" value=\"${d.amount != null ? d.amount : ''}\"><div class=\"small text-mut c\"></div>`,\n        onRow: (row, e) => { if (e && e.classList.contains('m')) row.querySelector('.u').innerHTML = unitOptionsFor(e.value); billRowCalc(row); },\n        init: row => billRowCalc(row),\n        onChange: () => { const t = leRows('bill').reduce((s, r) => s + N(r.querySelector('.a').value), 0); $('pTot').textContent = money(t); }\n      })}\n      <div class=\"d-flex justify-content-end mt-2\"><div class=\"tot big\" style=\"min-width:260px\"><span>Bill Total</span><span id=\"pTot\">0</span></div></div>\n      ${id ? '' : `<div class=\"row g-3 mt-1\">${field('pP', 'Paid now (optional)', inp('pP', '', 'number', 'min=\"0\" placeholder=\"0 = full amount on credit\"'), 'col-md-4')}\n        ${field('pM', 'Payment method', sel('pM', csv(B.settings.Pay_Methods).filter(m => m !== 'Credit').map(m => opt(m, m)).join('')), 'col-md-3')}</div>`}`,\n    after: () => { if (b.lines.length) b.lines.forEach(l => leAdd('bill', l)); else leAdd('bill'); },\n    onSave: async () => {\n      const lines = leRows('bill').map(r => ({ materialId: r.querySelector('.m').value, qty: r.querySelector('.q').value, unit: r.querySelector('.u').value, amount: r.querySelector('.a').value })).filter(l => l.materialId);\n      const r = await run('saveBill', { id, vendorId: val('pV'), billNo: val('pB'), date: val('pD'), note: val('pN'), lines, paidNow: val('pP'), payMethod: val('pM') }, 'Bill saved and stock updated ✔');\n      if (r) PAGES.purchases();\n      return !!r;\n    }\n  });\n}\nfunction billRowCalc(row) {\n  const m = B.materials.find(x => x.id === row.querySelector('.m').value), c = row.querySelector('.c');\n  if (!m) { c.textContent = ''; return; }\n  const q = N(row.querySelector('.q').value), a = N(row.querySelector('.a').value), f = unitFactor(row.querySelector('.u').value, m.unit);\n  const qs = q * f;\n  c.innerHTML = qs > 0 ? `= ${qf(qs)} ${esc(m.unit)} · <b>${fmt(a / qs)}</b>/${esc(m.unit)}` : '';\n}\nasync function delBill(id) {\n  if (!await confirmBox('Delete this bill? Its stock will be removed and any payment made with the bill will also be deleted.')) return;\n  if (await run('deleteBill', { id }, 'Bill deleted.')) PAGES.purchases();\n}\n\n/* ================================================================ MENU & RECIPES */\nlet MTAB = 'items', MQ = '';\nPAGES.menu = function () {\n  $('content').innerHTML = `<div class=\"tabs-x\">\n    <button class=\"${MTAB === 'items' ? 'on' : ''}\" onclick=\"MTAB='items';PAGES.menu()\"><i class=\"bi bi-egg-fried\"></i> Menu Items & Recipes</button>\n    <button class=\"${MTAB === 'deals' ? 'on' : ''}\" onclick=\"MTAB='deals';PAGES.menu()\"><i class=\"bi bi-collection\"></i> Deals</button>\n    <button class=\"${MTAB === 'lib' ? 'on' : ''}\" onclick=\"MTAB='lib';PAGES.menu()\"><i class=\"bi bi-book\"></i> Standard Recipe Library</button></div><div id=\"mBody\"></div>`;\n  if (MTAB === 'items') menuItems(); else if (MTAB === 'deals') menuDeals(); else libraryPage();\n};\nconst margin = (p, c) => p > 0 ? Math.round((p - c) / p * 100) : 0;\nfunction menuItems() {\n  const q = MQ.toLowerCase();\n  const list = B.menu.filter(m => !q || m.name.toLowerCase().includes(q) || m.category.toLowerCase().includes(q)).sort((a, b) => a.category.localeCompare(b.category) || a.name.localeCompare(b.name));\n  $('mBody').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\"><input class=\"form-control form-control-sm\" style=\"max-width:240px\" placeholder=\"Search…\" value=\"${esc(MQ)}\" oninput=\"MQ=this.value;menuItems()\">\n    <span class=\"hint\">Cost uses this branch's weighted average purchase rate.</span>\n    <button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"itemModal()\"><i class=\"bi bi-plus-lg\"></i> New Item</button></div>\n    <div class=\"tw\">${list.length ? `<table class=\"tbl\"><tr><th>Item</th><th>Category</th><th class=\"num\">Price</th><th class=\"num\">Recipe Cost</th><th class=\"num\">Margin</th><th>Recipe</th><th>Status</th><th></th></tr>\n    ${list.map(m => { const mg = margin(m.price, m.cost); return `<tr><td class=\"fw-bold\">${esc(m.name)}</td><td>${esc(m.category)}</td><td class=\"num\">${fmt2(m.price)}</td><td class=\"num\">${fmt2(m.cost)}</td>\n      <td class=\"num\"><span class=\"pill ${mg >= 50 ? 'p-ok' : mg >= 30 ? 'p-warn' : 'p-bad'}\">${mg}%</span></td>\n      <td class=\"small text-mut\">${m.recipe.length ? m.recipe.length + ' ingredients' : '<span class=\"text-danger\">No recipe</span>'}</td>\n      <td>${m.active ? '<span class=\"pill p-ok\">Active</span>' : '<span class=\"pill p-mut\">Inactive</span>'}</td>\n      <td class=\"text-end text-nowrap\"><button class=\"btn btn-sm btn-light\" onclick=\"itemModal('${m.id}')\"><i class=\"bi bi-pencil\"></i></button>\n      <button class=\"btn btn-sm btn-light\" title=\"Copy\" onclick=\"itemModal('${m.id}',true)\"><i class=\"bi bi-copy\"></i></button>\n      <button class=\"btn btn-sm btn-light text-danger\" onclick=\"delItem('${m.id}')\"><i class=\"bi bi-trash\"></i></button></td></tr>`; }).join('')}</table>`\n    : '<div class=\"empty\">No menu items yet. <a href=\"#\" onclick=\"MTAB=\\'lib\\';PAGES.menu();return false\">Standard Recipe Library</a>: import with one click.</div>'}</div></div>`;\n}\nfunction itemModal(id, copy) {\n  const m = B.menu.find(x => x.id === id) || { name: '', category: '', price: '', active: true, recipe: [] };\n  const cats = Array.from(new Set(B.menu.map(x => x.category)));\n  modal({\n    title: copy ? 'Copy Item' : id ? 'Edit Item & Recipe' : 'New Menu Item', size: 'xl',\n    body: `<div class=\"row g-3 mb-3\">${field('iN', 'Item name', inp('iN', copy ? m.name + ' (Copy)' : m.name), 'col-md-5')}\n      ${field('iC', 'Category', inp('iC', m.category, 'text', 'list=\"icat\"') + `<datalist id=\"icat\">${cats.map(c => `<option value=\"${esc(c)}\">`).join('')}</datalist>`, 'col-md-3')}\n      ${field('iP', 'Selling price', inp('iP', m.price, 'number', 'min=\"0\"'), 'col-md-2')}\n      ${field('iA', 'Status', sel('iA', opt('1', 'Active', m.active ? '1' : '0') + opt('0', 'Inactive', m.active ? '1' : '0')), 'col-md-2')}</div>\n      <h6 class=\"fw-bold mb-2\"><i class=\"bi bi-list-check text-brand\"></i> Recipe (raw material for 1 serving)</h6>\n      ${lineEditor('rcp', { grid: '2.4fr 1fr 1fr 1.2fr 36px', cols: ['Material', 'Qty', 'Unit', 'Cost', ''],\n        row: d => `<select class=\"form-select form-select-sm m\">${matOptions(d.materialId)}</select><input type=\"number\" class=\"form-control form-control-sm q\" min=\"0\" step=\"any\" value=\"${d.qty || ''}\">\n          <select class=\"form-select form-select-sm u\">${unitOptionsFor(d.materialId, d.unit)}</select><div class=\"small text-mut c text-end\"></div>`,\n        onRow: (row, e) => { if (e && e.classList.contains('m')) row.querySelector('.u').innerHTML = unitOptionsFor(e.value); },\n        onChange: recipeCalc })}\n      <div class=\"d-flex justify-content-end gap-4 mt-3 flex-wrap\"><div class=\"tot\"><span class=\"me-3\">Recipe cost</span><b id=\"rcC\">0</b></div><div class=\"tot\"><span class=\"me-3\">Margin</span><b id=\"rcM\">-</b></div></div>\n      <div class=\"hint mt-2\">Each time this item is sold, these raw materials are deducted from the branch stock. Need a new material? Add it on the Stock page first.</div>`,\n    after: () => { if (m.recipe.length) m.recipe.forEach(r => leAdd('rcp', r)); else leAdd('rcp'); $('iP').addEventListener('input', recipeCalc); },\n    onSave: async () => {\n      const recipe = leRows('rcp').map(r => ({ materialId: r.querySelector('.m').value, qty: r.querySelector('.q').value, unit: r.querySelector('.u').value })).filter(l => l.materialId);\n      return !!(await run('saveMenuItem', { id: copy ? '' : id, name: val('iN'), category: val('iC'), price: val('iP'), active: val('iA') === '1', recipe }, 'Item saved.')) && (PAGES.menu(), true);\n    }\n  });\n}\nfunction recipeCalc() {\n  let total = 0;\n  leRows('rcp').forEach(r => {\n    const m = B.materials.find(x => x.id === r.querySelector('.m').value), c = r.querySelector('.c');\n    if (!m) { c.textContent = ''; return; }\n    const cost = N(r.querySelector('.q').value) * unitFactor(r.querySelector('.u').value, m.unit) * m.avg;\n    total += cost; c.textContent = fmt2(cost);\n  });\n  $('rcC').textContent = money(total);\n  const p = N(val('iP'));\n  $('rcM').textContent = p ? margin(p, total) + '% (' + fmt2(p - total) + ')' : '-';\n}\nasync function delItem(id) {\n  if (!await confirmBox('Delete this item?')) return;\n  if (await run('deleteMenuItem', { id }, 'Done.')) PAGES.menu();\n}\nfunction menuDeals() {\n  $('mBody').innerHTML = `<div class=\"cardx\"><div class=\"hd\"><h6>Deals</h6><button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"dealModal()\"><i class=\"bi bi-plus-lg\"></i> New Deal</button></div>\n    <div class=\"tw\">${B.deals.length ? `<table class=\"tbl\"><tr><th>Deal</th><th>Items</th><th class=\"num\">Price</th><th class=\"num\">Cost</th><th class=\"num\">Margin</th><th>Status</th><th></th></tr>\n    ${B.deals.slice().sort(byName).map(d => { const mg = margin(d.price, d.cost); return `<tr><td class=\"fw-bold\">${esc(d.name)}</td>\n      <td class=\"small\">${d.items.map(i => { const m = B.menu.find(x => x.id === i.itemId); return i.qty + '× ' + esc(m ? m.name : '?'); }).join(', ')}</td>\n      <td class=\"num\">${fmt2(d.price)}</td><td class=\"num\">${fmt2(d.cost)}</td><td class=\"num\"><span class=\"pill ${mg >= 40 ? 'p-ok' : mg >= 20 ? 'p-warn' : 'p-bad'}\">${mg}%</span></td>\n      <td>${d.active ? '<span class=\"pill p-ok\">Active</span>' : '<span class=\"pill p-mut\">Inactive</span>'}</td>\n      <td class=\"text-end text-nowrap\"><button class=\"btn btn-sm btn-light\" onclick=\"dealModal('${d.id}')\"><i class=\"bi bi-pencil\"></i></button>\n      <button class=\"btn btn-sm btn-light text-danger\" onclick=\"delDeal('${d.id}')\"><i class=\"bi bi-trash\"></i></button></td></tr>`; }).join('')}</table>`\n    : '<div class=\"empty\">No deals yet.</div>'}</div></div>`;\n}\nfunction dealModal(id) {\n  const d = B.deals.find(x => x.id === id) || { name: '', price: '', active: true, items: [] };\n  const itemOpts = s => '<option value=\"\">-- Item --</option>' + B.menu.filter(m => m.active || m.id === s).sort(byName).map(m => opt(m.id, m.name + ' (' + fmt(m.price) + ')', s)).join('');\n  modal({\n    title: id ? 'Edit Deal' : 'New Deal', size: 'lg',\n    body: `<div class=\"row g-3 mb-3\">${field('dN', 'Deal name', inp('dN', d.name), 'col-md-6')}${field('dP', 'Deal price', inp('dP', d.price, 'number', 'min=\"0\"'), 'col-md-3')}\n      ${field('dA', 'Status', sel('dA', opt('1', 'Active', d.active ? '1' : '0') + opt('0', 'Inactive', d.active ? '1' : '0')), 'col-md-3')}</div>\n      ${lineEditor('deal', { grid: '3fr 1fr 36px', cols: ['Item', 'Qty', ''],\n        row: x => `<select class=\"form-select form-select-sm m\">${itemOpts(x.itemId)}</select><input type=\"number\" class=\"form-control form-control-sm q\" min=\"1\" value=\"${x.qty || 1}\">`,\n        onChange: () => {\n          let c = 0, v = 0;\n          leRows('deal').forEach(r => { const m = B.menu.find(x => x.id === r.querySelector('.m').value); if (m) { c += m.cost * N(r.querySelector('.q').value); v += m.price * N(r.querySelector('.q').value); } });\n          $('dSum').innerHTML = `Items at menu price: <b>${money(v)}</b> · Recipe cost: <b>${money(c)}</b>`;\n        } })}\n      <div class=\"hint mt-2\" id=\"dSum\"></div>`,\n    after: () => { if (d.items.length) d.items.forEach(i => leAdd('deal', i)); else leAdd('deal'); },\n    onSave: async () => {\n      const items = leRows('deal').map(r => ({ itemId: r.querySelector('.m').value, qty: r.querySelector('.q').value })).filter(i => i.itemId);\n      return !!(await run('saveDeal', { id, name: val('dN'), price: val('dP'), active: val('dA') === '1', items }, 'Deal saved.')) && (PAGES.menu(), true);\n    }\n  });\n}\nasync function delDeal(id) {\n  if (!await confirmBox('Delete this deal?')) return;\n  if (await run('deleteDeal', { id }, 'Done.')) PAGES.menu();\n}\nlet LIB = null;\nasync function libraryPage() {\n  $('mBody').innerHTML = '<div class=\"cardx\"><div class=\"empty\">Loading…</div></div>';\n  LIB = await run('getLibrary');\n  if (!LIB || MTAB !== 'lib') return;\n  const cats = {};\n  LIB.items.forEach(i => (cats[i.category] = cats[i.category] || []).push(i));\n  $('mBody').innerHTML = `<div class=\"cardx\"><div class=\"hd\"><h6><i class=\"bi bi-book text-brand\"></i> Standard Recipes</h6>\n    <span class=\"hint\">Common restaurant recipes with standard quantities. Select and import, then change quantities and prices in Menu Items. Missing raw materials are created automatically.</span>\n    <div class=\"ms-auto d-flex gap-2\"><button class=\"btn btn-sm btn-light\" onclick=\"libAll(true)\">Select all</button><button class=\"btn btn-sm btn-light\" onclick=\"libAll(false)\">None</button>\n    <button class=\"btn btn-sm btn-brand\" onclick=\"libImport()\"><i class=\"bi bi-download\"></i> Import Selected</button></div></div>\n    <div class=\"bd\"><div class=\"row g-3\">${Object.keys(cats).map(c => `<div class=\"col-md-6 col-xl-4\"><h6 class=\"fw-bold text-brand\">${esc(c)}</h6>\n      ${cats[c].map(i => `<label class=\"lib-item d-block ${i.exists ? 'has' : ''}\"><div class=\"d-flex gap-2 align-items-start\"><input type=\"checkbox\" class=\"form-check-input mt-1 li\" value=\"${esc(i.name)}\" ${i.exists ? 'disabled' : ''}>\n        <div class=\"flex-fill\"><div class=\"fw-bold\">${esc(i.name)} <span class=\"float-end text-brand\">${fmt(i.price)}</span></div>\n        <div class=\"small text-mut\">${i.recipe.map(r => esc(r.material) + ' ' + r.qty + ' ' + r.unit).join(' · ')}</div>${i.exists ? '<span class=\"pill p-ok mt-1\">Already in menu</span>' : ''}</div></div></label>`).join('')}</div>`).join('')}\n      <div class=\"col-md-6 col-xl-4\"><h6 class=\"fw-bold text-brand\">Deals</h6>${LIB.deals.map(d => `<label class=\"lib-item d-block ${d.exists ? 'has' : ''}\"><div class=\"d-flex gap-2\"><input type=\"checkbox\" class=\"form-check-input mt-1 ld\" value=\"${esc(d.name)}\" ${d.exists ? 'disabled' : ''}>\n        <div class=\"flex-fill\"><div class=\"fw-bold\">${esc(d.name)} <span class=\"float-end text-brand\">${fmt(d.price)}</span></div><div class=\"small text-mut\">${d.items.map(i => i.qty + '× ' + esc(i.item)).join(', ')}</div></div></div></label>`).join('')}</div>\n    </div></div></div>`;\n}\nfunction libAll(on) { document.querySelectorAll('.li:not(:disabled),.ld:not(:disabled)').forEach(c => c.checked = on); }\nasync function libImport() {\n  const items = Array.from(document.querySelectorAll('.li:checked')).map(c => c.value), deals = Array.from(document.querySelectorAll('.ld:checked')).map(c => c.value);\n  if (!items.length && !deals.length) return toast('Select recipes first.', 'warning');\n  const r = await run('importLibrary', { items, deals });\n  if (!r) return;\n  toast(`Imported ${r.added.items} items, ${r.added.deals} deals and ${r.added.materials} new materials.` + (r.skipped.length ? '\\nSkipped: ' + r.skipped.join('; ') : ''), r.skipped.length ? 'warning' : 'success');\n  MTAB = 'items'; PAGES.menu();\n}\n\n/* ================================================================ VENDORS & LEDGER */\nlet VQ = '';\nPAGES.vendors = function () {\n  const vs = (B.vendors || []).filter(v => !VQ || v.name.toLowerCase().includes(VQ.toLowerCase()));\n  const totalBal = (B.vendors || []).reduce((s, v) => s + v.balance, 0);\n  $('content').innerHTML = `<div class=\"row g-3 mb-3\">\n      <div class=\"col-6 col-xl-3\">${kpi('Vendors', (B.vendors || []).length, 'people', 'ic-b')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Total Payable', money(totalBal), 'cash-stack', 'ic-r')}</div></div>\n    <div class=\"cardx\"><div class=\"hd toolbar\"><input class=\"form-control form-control-sm\" style=\"max-width:240px\" placeholder=\"Search vendor…\" value=\"${esc(VQ)}\" oninput=\"VQ=this.value;PAGES.vendors()\">\n      <span class=\"hint\">Balance = Opening + Bills − Payments (all branches)</span>\n      <button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"vendorModal()\"><i class=\"bi bi-plus-lg\"></i> New Vendor</button></div>\n    <div class=\"tw\">${vs.length ? `<table class=\"tbl\"><tr><th>Vendor</th><th>Phone</th><th class=\"num\">Opening</th><th class=\"num\">Bills</th><th class=\"num\">Paid</th><th class=\"num\">Balance (Payable)</th><th></th></tr>\n    ${vs.map(v => `<tr><td class=\"fw-bold\">${esc(v.name)} ${v.active ? '' : '<span class=\"pill p-mut\">Inactive</span>'}</td><td>${esc(v.phone)}</td><td class=\"num\">${fmt2(v.opening)}</td><td class=\"num\">${fmt2(v.billed)}</td><td class=\"num\">${fmt2(v.paid)}</td>\n      <td class=\"num fw-bold ${v.balance > 0 ? 'text-danger' : 'text-success'}\">${fmt2(v.balance)}</td>\n      <td class=\"text-end text-nowrap\"><button class=\"btn btn-sm btn-outline-dark\" onclick=\"ledger('${v.id}')\"><i class=\"bi bi-journal-text\"></i> Ledger</button>\n      <button class=\"btn btn-sm btn-outline-success\" onclick=\"paymentModal(null,'${v.id}')\"><i class=\"bi bi-cash\"></i> Pay</button>\n      <button class=\"btn btn-sm btn-light\" onclick=\"vendorModal('${v.id}')\"><i class=\"bi bi-pencil\"></i></button>\n      <button class=\"btn btn-sm btn-light text-danger\" onclick=\"delVendor('${v.id}')\"><i class=\"bi bi-trash\"></i></button></td></tr>`).join('')}\n    <tfoot><tr><td colspan=\"5\">Total</td><td class=\"num\">${fmt2(vs.reduce((s, v) => s + v.balance, 0))}</td><td></td></tr></tfoot></table>` : '<div class=\"empty\">No vendors yet.</div>'}</div></div>\n    <div id=\"ledgerBox\" class=\"mt-3\"></div>`;\n};\nfunction vendorModal(id, fromBill) {\n  const v = (B.vendors || []).find(x => x.id === id) || { name: '', phone: '', address: '', opening: 0, active: true, note: '' };\n  const html = `<div class=\"row g-3\">${field('vN', 'Vendor name', inp('vN', v.name))}${field('vP', 'Phone', inp('vP', v.phone), 'col-6')}\n    ${field('vO', 'Opening balance (amount already owed)', inp('vO', v.opening, 'number'), 'col-6')}${field('vA', 'Address', inp('vA', v.address))}\n    ${field('vT', 'Note', inp('vT', v.note), 'col-8')}${field('vS', 'Status', sel('vS', opt('1', 'Active', v.active ? '1' : '0') + opt('0', 'Inactive', v.active ? '1' : '0')), 'col-4')}</div>`;\n  if (fromBill) {   // small inline prompt from inside the bill form (keeps the bill modal open)\n    askBox('New vendor name:', true).then(name => {\n    if (!name) return;\n    run('saveVendor', { name }, 'Vendor added.').then(r => { if (r) { $('pV').innerHTML = '<option value=\"\">-- Vendor --</option>' + B.vendors.filter(x => x.active).map(x => opt(x.id, x.name, r.id)).join(''); } });\n    });\n    return;\n  }\n  modal({\n    title: id ? 'Edit Vendor' : 'New Vendor', body: html,\n    onSave: async () => !!(await run('saveVendor', { id, name: val('vN'), phone: val('vP'), opening: val('vO'), address: val('vA'), note: val('vT'), active: val('vS') === '1' }, 'Vendor saved.')) && (renderPage(), true)\n  });\n}\nasync function delVendor(id) {\n  if (!await confirmBox('Delete this vendor?')) return;\n  if (await run('deleteVendor', { id }, 'Done.')) renderPage();\n}\nlet LG = { id: '', from: '', to: '' };\nasync function ledger(id) {\n  if (id !== LG.id) LG = { id, from: '', to: '' };\n  const r = await run('getLedger', { vendorId: id, from: LG.from, to: LG.to });\n  if (!r) return;\n  const body = `<table class=\"tbl\"><tr><th>Date</th><th>Type</th><th>Ref</th><th>Branch</th><th>Detail</th><th class=\"num\">Debit (Paid)</th><th class=\"num\">Credit (Bill)</th><th class=\"num\">Balance</th></tr>\n    <tr><td colspan=\"7\" class=\"fw-bold\">Opening balance</td><td class=\"num fw-bold\">${fmt2(r.opening)}</td></tr>\n    ${r.rows.map(x => `<tr><td>${esc(x.date)}</td><td>${x.type === 'Bill' ? '<span class=\"pill p-warn\">Bill</span>' : '<span class=\"pill p-ok\">Payment</span>'}</td><td>${esc(x.ref)}</td><td class=\"small\">${esc(x.branch)}</td><td class=\"small\">${esc(x.note)}</td>\n      <td class=\"num\">${x.debit ? fmt2(x.debit) : ''}</td><td class=\"num\">${x.credit ? fmt2(x.credit) : ''}</td><td class=\"num fw-bold\">${fmt2(x.balance)}</td></tr>`).join('')}\n    <tfoot><tr><td colspan=\"5\">Closing balance</td><td class=\"num\">${fmt2(r.debit)}</td><td class=\"num\">${fmt2(r.credit)}</td><td class=\"num\">${fmt2(r.closing)}</td></tr></tfoot></table>`;\n  LG.last = { r, body };\n  $('ledgerBox').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\"><h6 class=\"me-2\"><i class=\"bi bi-journal-text text-brand\"></i> Ledger: ${esc(r.vendor)}</h6>\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"lF\" class=\"form-control form-control-sm\" value=\"${LG.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"lT\" class=\"form-control form-control-sm\" value=\"${LG.to}\"></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"LG.from=val('lF');LG.to=val('lT');ledger('${id}')\">Show</button>\n    <button class=\"btn btn-sm btn-outline-dark ms-auto\" onclick=\"printDoc('Vendor Ledger: ' + LG.last.r.vendor + (LG.from ? ' (' + LG.from + ' to ' + (LG.to || 'today') + ')' : ''), LG.last.body)\"><i class=\"bi bi-printer\"></i> Print</button>\n    <button class=\"btn btn-sm btn-outline-success\" onclick=\"paymentModal(null,'${id}')\"><i class=\"bi bi-cash\"></i> Pay</button></div>\n    <div class=\"tw\">${body}</div></div>`;\n  $('ledgerBox').scrollIntoView({ behavior: 'smooth' });\n}\n\n/* ================================================================ VENDOR PAYMENTS */\nlet PY = { from: '', to: '', vendor: '', list: [] };\nPAGES.payments = async function () {\n  PY.from = PY.from || monthStart(); PY.to = PY.to || today();\n  const vs = (B.vendors || []).slice().sort(byName);\n  $('content').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"yF\" class=\"form-control form-control-sm\" value=\"${PY.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"yT\" class=\"form-control form-control-sm\" value=\"${PY.to}\"></div>\n    <div><label class=\"form-label\">Vendor</label><select id=\"yV\" class=\"form-select form-select-sm\">${opt('', 'All', PY.vendor)}${vs.map(v => opt(v.id, v.name, PY.vendor)).join('')}</select></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"PY.from=val('yF');PY.to=val('yT');PY.vendor=val('yV');PAGES.payments()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    <button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"paymentModal()\"><i class=\"bi bi-plus-lg\"></i> New Payment</button>\n  </div><div class=\"tw\" id=\"yList\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getPayments', { from: PY.from, to: PY.to, vendorId: PY.vendor });\n  if (!r || PAGE !== 'payments') return;\n  PY.list = r;\n  $('yList').innerHTML = r.length ? `<table class=\"tbl\"><tr><th>Date</th><th>Vendor</th><th>Method</th><th>Reference</th><th>Branch</th><th>Note</th><th class=\"num\">Amount</th><th></th></tr>\n    ${r.map(x => `<tr><td>${esc(x.date)}</td><td class=\"fw-bold\">${esc(x.vendor)}</td><td>${esc(x.method)}</td><td>${esc(x.reference)}</td><td class=\"small\">${esc(x.branch)}</td><td class=\"small\">${esc(x.note)}</td><td class=\"num fw-bold\">${fmt2(x.amount)}</td>\n      <td class=\"text-end text-nowrap\">${x.billId ? '<span class=\"hint\">with bill</span>' : `<button class=\"btn btn-sm btn-light\" onclick=\"paymentModal('${x.id}')\"><i class=\"bi bi-pencil\"></i></button>\n      <button class=\"btn btn-sm btn-light text-danger\" onclick=\"delPayment('${x.id}')\"><i class=\"bi bi-trash\"></i></button>`}</td></tr>`).join('')}\n    <tfoot><tr><td colspan=\"6\">${r.length} payments</td><td class=\"num\">${fmt2(r.reduce((s, x) => s + x.amount, 0))}</td><td></td></tr></tfoot></table>` : '<div class=\"empty\">No payments in this period.</div>';\n};\nfunction paymentModal(id, vendorId) {\n  const x = PY.list.find(p => p.id === id) || { vendorId: vendorId || '', date: today(), amount: '', method: 'Cash', reference: '', note: '' };\n  const vs = (B.vendors || []).filter(v => v.active || v.id === x.vendorId).sort(byName);\n  const balTxt = vid => { const v = B.vendors.find(y => y.id === vid); return v ? 'Current balance (payable): ' + money(v.balance) : ''; };\n  window.showVBal = vid => { $('ybal').textContent = balTxt(vid); };\n  modal({\n    title: id ? 'Edit Payment' : 'Vendor Payment',\n    body: `<div class=\"row g-3\">${field('yv', 'Vendor', sel('yv', '<option value=\"\">-- Vendor --</option>' + vs.map(v => opt(v.id, v.name, x.vendorId)).join(''), 'onchange=\"showVBal(this.value)\"'))}\n      <div class=\"col-12 hint\" id=\"ybal\">${balTxt(x.vendorId)}</div>\n      ${field('yd', 'Date', inp('yd', x.date, 'date'), 'col-6')}${field('ya', 'Amount', inp('ya', x.amount, 'number', 'min=\"0\"'), 'col-6')}\n      ${field('ym', 'Method', sel('ym', csv(B.settings.Pay_Methods).filter(m => m !== 'Credit').concat(['Bank Transfer', 'Cheque']).filter((v, i, a) => a.indexOf(v) === i).map(m => opt(m, m, x.method)).join('')), 'col-6')}\n      ${field('yr', 'Reference / Cheque #', inp('yr', x.reference), 'col-6')}${field('yn', 'Note', inp('yn', x.note))}</div>`,\n    onSave: async () => !!(await run('savePayment', { id, vendorId: val('yv'), date: val('yd'), amount: val('ya'), method: val('ym'), reference: val('yr'), note: val('yn') }, 'Payment saved.')) && (afterPayment(), true)\n  });\n}\nfunction afterPayment() { if (PAGE === 'payments') PAGES.payments(); else { renderPage(); if (LG.id) ledger(LG.id); } }\nasync function delPayment(id) {\n  if (!await confirmBox('Delete this payment?')) return;\n  if (await run('deletePayment', { id }, 'Done.')) PAGES.payments();\n}\n\n/* ================================================================ EXPENSES */\nlet EX = { from: '', to: '', list: [] };\nPAGES.expenses = async function () {\n  EX.from = EX.from || monthStart(); EX.to = EX.to || today();\n  $('content').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"eF\" class=\"form-control form-control-sm\" value=\"${EX.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"eT\" class=\"form-control form-control-sm\" value=\"${EX.to}\"></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"EX.from=val('eF');EX.to=val('eT');PAGES.expenses()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    ${B.branchId === 'ALL' ? '' : `<button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"expenseModal()\"><i class=\"bi bi-plus-lg\"></i> New Expense</button>`}\n  </div><div class=\"tw\" id=\"eList\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getExpenses', { from: EX.from, to: EX.to });\n  if (!r || PAGE !== 'expenses') return;\n  EX.list = r;\n  $('eList').innerHTML = r.length ? `<table class=\"tbl\"><tr><th>Date</th><th>Category</th><th>Paid to</th><th>Method</th>${B.branchId === 'ALL' ? '<th>Branch</th>' : ''}<th>Note</th><th class=\"num\">Amount</th><th></th></tr>\n    ${r.map(x => `<tr><td>${esc(x.date)}</td><td><span class=\"pill p-info\">${esc(x.category)}</span></td><td>${esc(x.paidTo)}</td><td>${esc(x.method)}</td>${B.branchId === 'ALL' ? `<td>${esc(x.branch)}</td>` : ''}<td class=\"small\">${esc(x.note)}</td><td class=\"num fw-bold\">${fmt2(x.amount)}</td>\n      <td class=\"text-end text-nowrap\"><button class=\"btn btn-sm btn-light\" onclick=\"expenseModal('${x.id}')\"><i class=\"bi bi-pencil\"></i></button><button class=\"btn btn-sm btn-light text-danger\" onclick=\"delExpense('${x.id}')\"><i class=\"bi bi-trash\"></i></button></td></tr>`).join('')}\n    <tfoot><tr><td colspan=\"${B.branchId === 'ALL' ? 6 : 5}\">${r.length} entries</td><td class=\"num\">${fmt2(r.reduce((s, x) => s + x.amount, 0))}</td><td></td></tr></tfoot></table>` : '<div class=\"empty\">No expenses in this period.</div>';\n};\nfunction expenseModal(id) {\n  const x = EX.list.find(e => e.id === id) || { date: today(), category: '', amount: '', method: 'Cash', paidTo: '', note: '' };\n  modal({\n    title: id ? 'Edit Expense' : 'New Expense',\n    body: `<div class=\"row g-3\">${field('xd', 'Date', inp('xd', x.date, 'date'), 'col-6')}${field('xa', 'Amount', inp('xa', x.amount, 'number', 'min=\"0\"'), 'col-6')}\n      ${field('xc', 'Category', sel('xc', '<option value=\"\">-- Category --</option>' + csv(B.settings.Expense_Categories).map(c => opt(c, c, x.category)).join('')), 'col-6')}\n      ${field('xm', 'Method', sel('xm', csv(B.settings.Pay_Methods).filter(m => m !== 'Credit').map(m => opt(m, m, x.method)).join('')), 'col-6')}\n      ${field('xp', 'Paid to', inp('xp', x.paidTo))}${field('xn', 'Note', inp('xn', x.note))}</div>`,\n    onSave: async () => !!(await run('saveExpense', { id, date: val('xd'), amount: val('xa'), category: val('xc'), method: val('xm'), paidTo: val('xp'), note: val('xn') }, 'Expense saved.')) && (PAGES.expenses(), true)\n  });\n}\nasync function delExpense(id) {\n  if (!await confirmBox('Delete this expense?')) return;\n  if (await run('deleteExpense', { id }, 'Done.')) PAGES.expenses();\n}\n\n/* ================================================================ REPORTS */\nlet RP = { from: '', to: '' };\nPAGES.reports = async function () {\n  RP.from = RP.from || monthStart(); RP.to = RP.to || today();\n  $('content').innerHTML = `<div class=\"cardx mb-3\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"rF\" class=\"form-control form-control-sm\" value=\"${RP.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"rT\" class=\"form-control form-control-sm\" value=\"${RP.to}\"></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"RP.from=val('rF');RP.to=val('rT');PAGES.reports()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    <div class=\"btn-group btn-group-sm\"><button class=\"btn btn-light\" onclick=\"RP.from=RP.to=today();PAGES.reports()\">Today</button><button class=\"btn btn-light\" onclick=\"RP.from=monthStart();RP.to=today();PAGES.reports()\">This month</button></div>\n    <button class=\"btn btn-sm btn-outline-dark ms-auto\" onclick=\"printDoc('Sales & Profit Report ' + RP.from + ' to ' + RP.to + ' (' + $('branchSel').selectedOptions[0].text + ')', $('repBody').innerHTML)\"><i class=\"bi bi-printer\"></i> Print</button>\n  </div></div><div id=\"repBody\"><div class=\"cardx\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getReport', { from: RP.from, to: RP.to });\n  if (!r || PAGE !== 'reports') return;\n  const t = (title, head, rows, foot) => `<div class=\"cardx h-100\"><div class=\"hd\"><h6>${title}</h6></div><div class=\"tw\"><table class=\"tbl\"><tr>${head.map((h, i) => `<th class=\"${i ? 'num' : ''}\">${h}</th>`).join('')}</tr>${rows.length ? rows.map(rw => `<tr>${rw.map((c, i) => `<td class=\"${i ? 'num' : ''}\">${c}</td>`).join('')}</tr>`).join('') : `<tr><td colspan=\"${head.length}\" class=\"empty\">-</td></tr>`}${foot ? `<tfoot><tr>${foot.map((c, i) => `<td class=\"${i ? 'num' : ''}\">${c}</td>`).join('')}</tr></tfoot>` : ''}</table></div></div>`;\n  $('repBody').innerHTML = `<div class=\"row g-3 mb-3\">\n      <div class=\"col-6 col-xl-3\">${kpi('Net Sales', money(r.sales), 'cash-stack', 'ic-o')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Recipe Cost (COGS)', money(r.cost), 'basket', 'ic-s')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Gross Profit', money(r.grossProfit), 'graph-up-arrow', 'ic-g')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Net Profit', money(r.netProfit), 'trophy', r.netProfit >= 0 ? 'ic-g' : 'ic-r')}</div></div>\n    <div class=\"row g-3 mb-3\">\n      <div class=\"col-lg-4\">${t('Profit & Loss', ['', 'Amount'], [\n        ['Gross sales (before discount)', fmt2(r.grossSales)], ['Discount', neg(r.discount)], ['Tax collected', fmt2(r.tax)], ['<b>Net sales</b>', '<b>' + fmt2(r.sales) + '</b>'],\n        ['Less: tax', neg(r.tax)], ['Less: recipe cost', neg(r.cost)], ['<b>Gross profit</b>', '<b>' + fmt2(r.grossProfit) + '</b>'],\n        ['Less: expenses', neg(r.expenses)], ['Less: wastage / count loss', neg(r.wastage)]], ['Net profit', fmt2(r.netProfit)])}</div>\n      <div class=\"col-lg-4\">${t('Orders', ['', 'Value'], [['Paid orders', r.paidOrders], ['Average bill', fmt2(r.avgTicket)], ['Pending', r.pending], ['Cancelled', r.cancelled], ['Void', r.voided],\n        ['Purchases (bills)', fmt2(r.purchases)], ['Vendor payments', fmt2(r.vendorPayments)]])}</div>\n      <div class=\"col-lg-4\">${t('Payment Methods', ['Method', 'Orders', 'Amount'], r.methods.map(m => [esc(m.name), m.count, fmt2(m.amount)]))}\n        <div class=\"mt-3\">${t('Order Types', ['Type', 'Orders', 'Amount'], r.types.map(m => [esc(m.name), m.count, fmt2(m.amount)]))}</div></div></div>\n    <div class=\"row g-3 mb-3\">\n      <div class=\"col-lg-7\">${t('Item-wise Sales', ['Item', 'Qty', 'Sale', 'Cost', 'Profit'], r.items.map(i => [esc(i.name) + (i.type === 'Deal' ? ' <span class=\"pill p-info\">Deal</span>' : ''), fmt(i.qty), fmt2(i.amount), fmt2(i.cost), fmt2(i.amount - i.cost)]),\n        ['Total', fmt(r.items.reduce((s, i) => s + i.qty, 0)), fmt2(r.items.reduce((s, i) => s + i.amount, 0)), fmt2(r.items.reduce((s, i) => s + i.cost, 0)), fmt2(r.items.reduce((s, i) => s + i.amount - i.cost, 0))])}</div>\n      <div class=\"col-lg-5\">${t('Day-wise Sales', ['Date', 'Orders', 'Sales', 'Cost'], r.days.map(d => [d.date, d.orders, fmt2(d.sales), fmt2(d.cost)]))}\n        <div class=\"mt-3\">${t('Expenses by Category', ['Category', 'Amount'], r.expenseCats.map(e => [esc(e.name), fmt2(e.amount)]), ['Total', fmt2(r.expenses)])}</div></div></div>`;\n};\nlet SR = { from: '', to: '' };\nPAGES.stockreport = async function () {\n  SR.from = SR.from || monthStart(); SR.to = SR.to || today();\n  $('content').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"sF\" class=\"form-control form-control-sm\" value=\"${SR.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"sT\" class=\"form-control form-control-sm\" value=\"${SR.to}\"></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"SR.from=val('sF');SR.to=val('sT');PAGES.stockreport()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    <button class=\"btn btn-sm btn-outline-dark ms-auto\" onclick=\"printDoc('Stock Report ' + SR.from + ' to ' + SR.to + ' (' + $('branchSel').selectedOptions[0].text + ')', $('srList').innerHTML)\"><i class=\"bi bi-printer\"></i> Print</button>\n  </div><div class=\"tw\" id=\"srList\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getStockReport', { from: SR.from, to: SR.to });\n  if (!r || PAGE !== 'stockreport') return;\n  const q = (n, u) => n ? nice(n, u) : '<span class=\"text-mut\">-</span>';\n  $('srList').innerHTML = `<table class=\"tbl\"><tr><th>Material</th><th class=\"num\">Opening</th><th class=\"num\">Purchased</th><th class=\"num\">Transfer In</th><th class=\"num\">Sold (recipes)</th><th class=\"num\">Wastage</th><th class=\"num\">Count Adj.</th><th class=\"num\">Transfer Out</th><th class=\"num\">Closing</th><th class=\"num\">Value</th></tr>\n    ${r.map(m => `<tr><td class=\"fw-bold\">${esc(m.name)} <span class=\"text-mut small\">${esc(m.unit)}</span></td><td class=\"num\">${q(m.opening, m.unit)}</td><td class=\"num text-success\">${q(m.purchase, m.unit)}</td><td class=\"num\">${q(m.transferIn, m.unit)}</td>\n      <td class=\"num text-primary\">${q(m.sold, m.unit)}</td><td class=\"num text-danger\">${q(m.wastage, m.unit)}</td><td class=\"num\">${q(m.adjust, m.unit)}</td><td class=\"num\">${q(m.transferOut, m.unit)}</td>\n      <td class=\"num fw-bold\">${nice(m.closing, m.unit)}</td><td class=\"num\">${fmt2(m.value)}</td></tr>`).join('')}\n    <tfoot><tr><td colspan=\"9\">Total stock value</td><td class=\"num\">${fmt2(r.reduce((s, m) => s + m.value, 0))}</td></tr></tfoot></table>`;\n};\n\n/* ================================================================ PROFIT & LOSS */\nlet PL = { from: '', to: '' };\nPAGES.pnl = async function () {\n  PL.from = PL.from || monthStart(); PL.to = PL.to || today();\n  $('content').innerHTML = `<div class=\"cardx mb-3\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"lF\" class=\"form-control form-control-sm\" value=\"${PL.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"lT\" class=\"form-control form-control-sm\" value=\"${PL.to}\"></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"PL.from=val('lF');PL.to=val('lT');PAGES.pnl()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    <div class=\"btn-group btn-group-sm\"><button class=\"btn btn-light\" onclick=\"PL.from=PL.to=today();PAGES.pnl()\">Today</button><button class=\"btn btn-light\" onclick=\"PL.from=monthStart();PL.to=today();PAGES.pnl()\">This month</button></div>\n    <button class=\"btn btn-sm btn-outline-dark ms-auto\" onclick=\"printDoc('Profit & Loss ' + PL.from + ' to ' + PL.to + ' (' + $('branchSel').selectedOptions[0].text + ')', $('plBody').innerHTML)\"><i class=\"bi bi-printer\"></i> Print</button>\n  </div></div><div id=\"plBody\"><div class=\"cardx\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getReport', { from: PL.from, to: PL.to });\n  if (!r || PAGE !== 'pnl') return;\n  const netRev = r.netSalesExTax, nm = netRev ? Math.round(r.netProfit / netRev * 1000) / 10 : 0;\n  const row = (label, amt, cls) => `<tr class=\"${cls || ''}\"><td>${label}</td><td class=\"num\">${amt}</td></tr>`;\n  const head = t => `<tr><td colspan=\"2\" class=\"fw-bold text-brand pt-3\">${t}</td></tr>`;\n  $('plBody').innerHTML = `<div class=\"row g-3 mb-3\">\n      <div class=\"col-6 col-xl-3\">${kpi('Net Revenue', money(netRev), 'cash-stack', 'ic-o')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Gross Profit', money(r.grossProfit) + ` <small class=\"text-mut\">${r.grossMargin}%</small>`, 'graph-up-arrow', 'ic-g')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Expenses', money(r.expenses), 'wallet2', 'ic-r')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Net Profit', money(r.netProfit) + ` <small class=\"text-mut\">${nm}%</small>`, 'trophy', r.netProfit >= 0 ? 'ic-g' : 'ic-r')}</div></div>\n    <div class=\"cardx\" style=\"max-width:760px\"><div class=\"hd\"><h6>Profit &amp; Loss Statement</h6><span class=\"hint ms-auto\">${esc(PL.from)} to ${esc(PL.to)} · ${esc($('branchSel').selectedOptions[0].text)}</span></div>\n    <div class=\"tw\"><table class=\"tbl\">\n      ${head('Revenue')}${row('Gross sales', fmt2(r.grossSales))}${row('Less: discounts', neg(r.discount))}${row('Sales including tax', fmt2(r.sales))}${row('Less: tax collected', neg(r.tax))}\n      ${row('<b>Net revenue</b>', '<b>' + fmt2(netRev) + '</b>')}\n      ${head('Cost of sales')}${row('Recipe cost of items sold (weighted average)', neg(r.cost))}\n      ${row('<b>Gross profit</b> <span class=\"text-mut small\">(' + r.grossMargin + '% margin)</span>', '<b>' + fmt2(r.grossProfit) + '</b>')}\n      ${head('Operating expenses')}${r.expenseCats.length ? r.expenseCats.map(e => row(esc(e.name), neg(e.amount))).join('') : row('<span class=\"text-mut\">No expenses</span>', fmt2(0))}\n      ${row('Wastage and stock count loss', neg(r.wastage))}\n      ${row('<b>Total expenses</b>', '<b>' + neg(r.expenses + r.wastage) + '</b>')}\n      ${head('Cash drawer')}${row('Cash over / (short) at closing', fmt2(r.cashOverShort))}${row('Cashier fines charged (net of waivers)', fmt2(r.cashierFines))}\n      <tfoot><tr><td>Net profit <span class=\"small\">(${nm}% of net revenue)</span></td><td class=\"num ${r.netProfit < 0 ? 'text-danger' : 'text-success'}\">${money(r.netProfit)}</td></tr></tfoot>\n    </table></div>\n    <div class=\"bd hint\">Paid orders only. Recipe cost is taken from each order at the time of payment, using the weighted average purchase rate of the branch. Purchases of stock are not expenses: they become inventory and turn into cost only when sold or wasted.</div></div>`;\n};\n\n/* ================================================================ BALANCE SHEET */\nlet BS = { asOf: '' };\nPAGES.bs = async function () {\n  BS.asOf = BS.asOf || today();\n  $('content').innerHTML = `<div class=\"cardx mb-3\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">As on</label><input type=\"date\" id=\"bsD\" class=\"form-control form-control-sm\" value=\"${BS.asOf}\"></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"BS.asOf=val('bsD');PAGES.bs()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    <span class=\"hint\">Whole business (all branches)</span>\n    ${can('admin') ? `<button class=\"btn btn-sm btn-outline-primary ms-auto\" onclick=\"capitalModal()\"><i class=\"bi bi-plus-lg\"></i> Capital / Drawing</button>` : ''}\n    <button class=\"btn btn-sm btn-outline-dark ${can('admin') ? '' : 'ms-auto'}\" onclick=\"printDoc('Balance Sheet as on ' + BS.asOf, $('bsBody').innerHTML)\"><i class=\"bi bi-printer\"></i> Print</button>\n  </div></div><div id=\"bsBody\"><div class=\"cardx\"><div class=\"empty\">Loading…</div></div></div><div id=\"capBox\" class=\"mt-3\"></div>`;\n  const r = await run('getBalanceSheet', { asOf: BS.asOf });\n  if (!r || PAGE !== 'bs') return;\n  const sec = (title, rows, total) => `<table class=\"tbl\"><tr><th>${title}</th><th class=\"num\">Amount</th></tr>${rows.map(x => `<tr><td>${esc(x.name)}</td><td class=\"num ${x.amount < 0 ? 'text-danger' : ''}\">${fmt2(x.amount)}</td></tr>`).join('')}<tfoot><tr><td>Total ${title.toLowerCase()}</td><td class=\"num\">${fmt2(total)}</td></tr></tfoot></table>`;\n  const ok = Math.abs(r.totalAssets - r.totalLiabilities - r.totalEquity) < 0.05;\n  $('bsBody').innerHTML = `<div class=\"row g-3\">\n    <div class=\"col-lg-6\"><div class=\"cardx h-100\"><div class=\"hd\"><h6>Assets</h6></div><div class=\"tw\">${sec('Assets', r.assets, r.totalAssets)}</div></div></div>\n    <div class=\"col-lg-6\"><div class=\"cardx mb-3\"><div class=\"hd\"><h6>Liabilities</h6></div><div class=\"tw\">${sec('Liabilities', r.liabilities, r.totalLiabilities)}</div></div>\n      <div class=\"cardx\"><div class=\"hd\"><h6>Owner's Equity</h6></div><div class=\"tw\">${sec('Equity', r.equity, r.totalEquity)}</div></div></div>\n    <div class=\"col-12\"><div class=\"cardx\"><div class=\"bd d-flex flex-wrap gap-4 align-items-center\">\n      <div><div class=\"t text-mut small\">Total assets</div><div class=\"fs-5 fw-bold\">${money(r.totalAssets)}</div></div>\n      <div><div class=\"t text-mut small\">Liabilities + equity</div><div class=\"fs-5 fw-bold\">${money(r.totalLiabilities + r.totalEquity)}</div></div>\n      <span class=\"pill ${ok ? 'p-ok' : 'p-bad'}\">${ok ? 'Balanced' : 'Not balanced'}</span>\n      <div class=\"hint flex-fill\">Cash and bank are worked out from opening balances (Settings), sales, vendor payments, expenses and capital entries. Payment method \"Cash\" counts as cash; Card, Online, Bank Transfer and Cheque count as bank; \"Credit\" sales are customer receivable.</div></div></div></div></div>`;\n  if (can('accounts')) {\n    const list = await run('getCapital');\n    if (!list || PAGE !== 'bs') return;\n    $('capBox').innerHTML = `<div class=\"cardx\"><div class=\"hd\"><h6>Capital &amp; Drawings</h6><span class=\"hint\">Money the owner puts in (capital) or takes out (drawings)</span></div><div class=\"tw\">${list.length ? `<table class=\"tbl\"><tr><th>Date</th><th>Type</th><th>Method</th><th>Note</th><th class=\"num\">Amount</th><th></th></tr>\n      ${list.map(x => `<tr><td>${esc(x.date)}</td><td><span class=\"pill ${x.type === 'Capital' ? 'p-ok' : 'p-warn'}\">${esc(x.type)}</span></td><td>${esc(x.method)}</td><td class=\"small\">${esc(x.note)}</td><td class=\"num\">${fmt2(x.amount)}</td>\n      <td class=\"text-end\">${can('admin') ? `<button class=\"btn btn-sm btn-light text-danger\" onclick=\"delCapital('${x.id}')\"><i class=\"bi bi-trash\"></i></button>` : ''}</td></tr>`).join('')}</table>` : '<div class=\"empty\">No capital entries.</div>'}</div></div>`;\n  }\n};\nfunction capitalModal() {\n  modal({\n    title: 'Capital / Drawing',\n    body: `<div class=\"row g-3\">${field('cT', 'Type', sel('cT', opt('Capital', 'Capital (owner puts money in)') + opt('Drawing', 'Drawing (owner takes money out)')), 'col-12')}\n      ${field('cD', 'Date', inp('cD', today(), 'date'), 'col-6')}${field('cA', 'Amount', inp('cA', '', 'number', 'min=\"0\"'), 'col-6')}\n      ${field('cM', 'Cash or bank', sel('cM', opt('Cash', 'Cash') + opt('Bank', 'Bank')), 'col-6')}${field('cN', 'Note', inp('cN', ''), 'col-6')}</div>`,\n    onSave: async () => !!(await run('saveCapital', { type: val('cT'), date: val('cD'), amount: val('cA'), method: val('cM'), note: val('cN') }, 'Entry saved.')) && (PAGES.bs(), true)\n  });\n}\nasync function delCapital(id) {\n  if (!await confirmBox('Delete this entry?')) return;\n  if (await run('deleteCapital', { id }, 'Deleted.')) PAGES.bs();\n}\n\n/* ================================================================ SETTINGS */\nlet STAB = 'general';\nPAGES.settings = function () {\n  const tabs = [['general', 'sliders', 'General'], ['branches', 'shop', 'Branches'], ['users', 'person-badge', 'Users'], ['units', 'rulers', 'Units'], ['import', 'cloud-download', 'Import old data']].concat(WEB ? [['backup', 'shield-check', 'Backup']] : []);\n  $('content').innerHTML = `<div class=\"tabs-x\">${tabs.map(t => `<button class=\"${STAB === t[0] ? 'on' : ''}\" onclick=\"STAB='${t[0]}';PAGES.settings()\"><i class=\"bi bi-${t[1]}\"></i> ${t[2]}</button>`).join('')}</div><div id=\"sBody\"></div>`;\n  ({ general: setGeneral, branches: setBranches, users: setUsers, units: setUnits, import: setImport, backup: setBackup })[STAB]();\n};\nfunction setGeneral() {\n  const s = B.settings;\n  const f = (k, label, col, type) => field('s_' + k, label, inp('s_' + k, s[k], type), col);\n  $('sBody').innerHTML = `<div class=\"cardx\"><div class=\"bd\"><div class=\"row g-3\">\n    ${f('Business_Name', 'Business name', 'col-md-6')}${f('Currency', 'Currency symbol', 'col-md-3')}${f('Tax_Percent', 'Tax % (0 = no tax)', 'col-md-3', 'number')}\n    ${f('Receipt_Footer', 'Receipt footer', 'col-md-6')}\n    ${field('s_Allow_Negative_Stock', 'Allow sales when stock is short?', sel('s_Allow_Negative_Stock', opt('No', 'No (recommended)', s.Allow_Negative_Stock) + opt('Yes', 'Yes', s.Allow_Negative_Stock)), 'col-md-3')}\n    ${f('Default_Reorder_Level', 'Default reorder level', 'col-md-3', 'number')}\n    ${f('Order_Types', 'Order types (comma separated)', 'col-md-6')}${f('Pay_Methods', 'Payment methods (comma separated)', 'col-md-6')}\n    ${f('Expense_Categories', 'Expense categories (comma separated)', 'col-12')}\n    ${f('Denominations', 'Cash notes counted in drawer (comma separated)', 'col-md-4')}${f('Short_Fine_Percent', 'Fine on cash SHORT (%)', 'col-md-2', 'number')}${f('Excess_Fine_Percent', 'Fine on cash EXCESS (%)', 'col-md-2', 'number')}\n    ${field('s_Require_Cash_Session', 'Cashier must open drawer to take payments', sel('s_Require_Cash_Session', opt('Yes', 'Yes', s.Require_Cash_Session) + opt('No', 'No', s.Require_Cash_Session)), 'col-md-4')}\n    ${f('Opening_Cash', 'Opening cash in hand (on start date, for Balance Sheet)', 'col-md-4', 'number')}${f('Opening_Bank', 'Opening bank balance (on start date)', 'col-md-4', 'number')}\n    <div class=\"col-md-3\"><label class=\"form-label\">Receipt paper (this device)</label><select class=\"form-select\" onchange=\"localStorage.setItem('rpos_paper',this.value)\">${opt('80', '80 mm', localStorage.getItem('rpos_paper') || '80')}${opt('58', '58 mm', localStorage.getItem('rpos_paper') || '80')}</select></div>\n    <div class=\"col-12\"><button class=\"btn btn-brand\" onclick=\"saveSettings()\"><i class=\"bi bi-check2\"></i> Save Settings</button></div></div></div></div>`;\n}\nasync function saveSettings() {\n  const p = {};\n  Object.keys(B.settings).forEach(k => { if ($('s_' + k)) p[k] = val('s_' + k); });\n  if (await run('saveSettings', p, 'Settings saved.')) PAGES.settings();\n}\nfunction setBranches() {\n  $('sBody').innerHTML = `<div class=\"cardx\"><div class=\"hd\"><h6>Branches</h6><button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"branchModal()\"><i class=\"bi bi-plus-lg\"></i> New Branch</button></div>\n    <div class=\"tw\"><table class=\"tbl\"><tr><th>Code</th><th>Name</th><th>Address</th><th>Phone</th><th>Status</th><th></th></tr>\n    ${B.branches.map(b => `<tr><td class=\"fw-bold\">${esc(b.code)}</td><td>${esc(b.name)}</td><td>${esc(b.address)}</td><td>${esc(b.phone)}</td><td>${b.active ? '<span class=\"pill p-ok\">Active</span>' : '<span class=\"pill p-mut\">Inactive</span>'}</td>\n      <td class=\"text-end\"><button class=\"btn btn-sm btn-light\" onclick=\"branchModal('${b.id}')\"><i class=\"bi bi-pencil\"></i></button></td></tr>`).join('')}</table></div>\n    <div class=\"bd hint\">Each branch has its own stock, orders, purchases and expenses. Menu, recipes and vendors are shared by all branches. Order numbers start with the branch code (for example MAIN-1001).</div></div>`;\n}\nfunction branchModal(id) {\n  const b = B.branches.find(x => x.id === id) || { code: '', name: '', address: '', phone: '', active: true };\n  modal({\n    title: id ? 'Edit Branch' : 'New Branch',\n    body: `<div class=\"row g-3\">${field('brC', 'Code (short, e.g. DHA)', inp('brC', b.code), 'col-4')}${field('brN', 'Branch name', inp('brN', b.name), 'col-8')}\n      ${field('brA', 'Address', inp('brA', b.address))}${field('brP', 'Phone', inp('brP', b.phone), 'col-6')}\n      ${field('brS', 'Status', sel('brS', opt('1', 'Active', b.active ? '1' : '0') + opt('0', 'Inactive', b.active ? '1' : '0')), 'col-6')}</div>`,\n    onSave: async () => !!(await run('saveBranch', { id, code: val('brC'), name: val('brN'), address: val('brA'), phone: val('brP'), active: val('brS') === '1' }, 'Branch saved.')) && (PAGES.settings(), true)\n  });\n}\nfunction setUsers() {\n  const br = id => { const b = B.branches.find(x => x.id === id); return b ? b.name : 'All branches'; };\n  $('sBody').innerHTML = `<div class=\"cardx\"><div class=\"hd\"><h6>Users</h6><button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"userModal()\"><i class=\"bi bi-plus-lg\"></i> New User</button></div>\n    <div class=\"tw\"><table class=\"tbl\"><tr><th>Username</th><th>Name</th><th>Role</th><th>Branch</th><th>Status</th><th></th></tr>\n    ${B.users.map(u => `<tr><td class=\"fw-bold\">${esc(u.username)}</td><td>${esc(u.name)}</td><td><span class=\"pill p-info\">${esc(u.role)}</span></td><td>${esc(br(u.branchId))}</td>\n      <td>${u.active ? '<span class=\"pill p-ok\">Active</span>' : '<span class=\"pill p-mut\">Inactive</span>'}</td><td class=\"text-end\"><button class=\"btn btn-sm btn-light\" onclick=\"userModal('${u.id}')\"><i class=\"bi bi-pencil\"></i></button></td></tr>`).join('')}</table></div>\n    <div class=\"bd hint\"><b>Admin</b>: everything · <b>Manager</b>: POS, cashier, stock, purchases, accounts, reports · <b>Cashier</b>: POS, payments, orders · <b>Order Taker</b>: take orders only.</div></div>`;\n}\nfunction userModal(id) {\n  const u = B.users.find(x => x.id === id) || { username: '', name: '', role: 'Cashier', branchId: B.branchId === 'ALL' ? '' : B.branchId, active: true };\n  modal({\n    title: id ? 'Edit User' : 'New User',\n    body: `<div class=\"row g-3\">${field('uU', 'Username', inp('uU', u.username, 'text', 'autocapitalize=\"none\"'), 'col-6')}${field('uN', 'Full name', inp('uN', u.name), 'col-6')}\n      ${field('uP', id ? 'New password (leave empty to keep the current one)' : 'Password', inp('uP', '', 'password'), 'col-12')}\n      ${field('uR', 'Role', sel('uR', B.roles.map(r => opt(r, r, u.role)).join('')), 'col-6')}\n      ${field('uB', 'Branch', sel('uB', opt('', 'All branches (Admin/Manager)', u.branchId) + B.branches.map(b => opt(b.id, b.name, u.branchId)).join('')), 'col-6')}\n      ${field('uS', 'Status', sel('uS', opt('1', 'Active', u.active ? '1' : '0') + opt('0', 'Inactive', u.active ? '1' : '0')), 'col-6')}</div>`,\n    onSave: async () => !!(await run('saveUser', { id, username: val('uU'), name: val('uN'), password: $('uP').value, role: val('uR'), userBranch: val('uB'), active: val('uS') === '1' }, 'User saved.')) && (PAGES.settings(), true)\n  });\n}\nfunction setUnits() {\n  $('sBody').innerHTML = `<div class=\"cardx\"><div class=\"hd\"><h6>Units</h6><button class=\"btn btn-sm btn-brand ms-auto\" onclick=\"unitModal()\"><i class=\"bi bi-plus-lg\"></i> New Unit</button></div>\n    <div class=\"tw\"><table class=\"tbl\"><tr><th>Unit</th><th>Base unit</th><th class=\"num\">Factor</th><th>Meaning</th><th></th></tr>\n    ${B.units.map(u => `<tr><td class=\"fw-bold\">${esc(u.name)}</td><td>${esc(u.base)}</td><td class=\"num\">${u.factor}</td><td class=\"small text-mut\">${u.base === u.name ? 'Base unit' : '1 ' + esc(u.name) + ' = ' + u.factor + ' ' + esc(u.base)}</td>\n      <td class=\"text-end text-nowrap\"><button class=\"btn btn-sm btn-light\" onclick=\"unitModal('${u.id}')\"><i class=\"bi bi-pencil\"></i></button><button class=\"btn btn-sm btn-light text-danger\" onclick=\"delUnit('${u.id}')\"><i class=\"bi bi-trash\"></i></button></td></tr>`).join('')}</table></div></div>`;\n}\nfunction unitModal(id) {\n  const u = B.units.find(x => x.id === id) || { name: '', base: '', factor: 1 };\n  const bases = B.units.filter(x => x.base === x.name && x.id !== id);\n  modal({\n    title: id ? 'Edit Unit' : 'New Unit',\n    body: `<div class=\"row g-3\">${field('unN', 'Unit name (e.g. BOX, TRAY)', inp('unN', u.name), 'col-6')}\n      ${field('unB', 'Base unit', sel('unB', opt('', '(This is a base unit)', u.base === u.name ? '' : u.base) + bases.map(b => opt(b.name, b.name, u.base)).join('')), 'col-6')}\n      ${field('unF', 'Factor: 1 unit = ? base units', inp('unF', u.factor, 'number', 'min=\"0\" step=\"any\"'), 'col-6')}\n      <div class=\"col-12 hint\">Example: TRAY of eggs → base PCS, factor 30.</div></div>`,\n    onSave: async () => !!(await run('saveUnit', { id, name: val('unN'), base: val('unB'), factor: val('unF') }, 'Unit saved.')) && (PAGES.settings(), true)\n  });\n}\nasync function delUnit(id) {\n  if (!await confirmBox('Delete this unit?')) return;\n  if (await run('deleteUnit', { id }, 'Done.')) PAGES.settings();\n}\nfunction setImport() {\n  const bn = esc((B.branches.find(b => b.id === B.branchId) || {}).name || '');\n  const what = `Units, raw materials (current stock becomes opening stock of <b>${bn}</b>), menu items, recipes, deals, users and vendor names are copied. The old sheet is not changed. This works only on an empty system.`;\n  if (WEB) {\n    $('sBody').innerHTML = `<div class=\"cardx\"><div class=\"bd\"><h6 class=\"fw-bold\">Import data from the old system (v2)</h6>\n      <p class=\"text-mut small\">Open the old Google Sheet → <b>File → Download → Microsoft Excel (.xlsx)</b>. Then choose that file here. ${what} Imported staff need a new password: Settings → Users → open the user → type a password → Save.</p>\n      <div class=\"d-flex gap-2\"><input id=\"oldFile\" type=\"file\" accept=\".xlsx,.xls\" class=\"form-control\"><button class=\"btn btn-brand text-nowrap\" onclick=\"importOld()\"><i class=\"bi bi-cloud-upload\"></i> Import</button></div></div></div>`;\n    return;\n  }\n  $('sBody').innerHTML = `<div class=\"cardx\"><div class=\"bd\"><h6 class=\"fw-bold\">Import data from the old system (v2)</h6>\n    <p class=\"text-mut small\">Paste the ID of the old Google Sheet (the part of its URL after <code>/d/</code>). ${what}</p>\n    <div class=\"d-flex gap-2\"><input id=\"oldId\" class=\"form-control\" placeholder=\"Old spreadsheet ID\"><button class=\"btn btn-brand text-nowrap\" onclick=\"importOld()\"><i class=\"bi bi-cloud-download\"></i> Import</button></div></div></div>`;\n}\n// SheetJS for reading .xlsx, with several CDNs because some networks block one of them\nfunction ensureXLSX() {\n  if (window.XLSX) return Promise.resolve(window.XLSX);\n  const urls = ['https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js', 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',\n    'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', 'https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js'];\n  return urls.reduce((p, u) => p.catch(() => new Promise((ok, no) => {\n    const sc = document.createElement('script'); sc.src = u; sc.onload = () => window.XLSX ? ok(window.XLSX) : no(); sc.onerror = () => { sc.remove(); no(); };\n    document.head.appendChild(sc);\n  })), Promise.reject()).catch(() => { throw new Error('Could not load the Excel reader. Check the internet and try again.'); });\n}\nasync function importOld() {\n  let p;\n  if (WEB) {\n    const f = $('oldFile').files[0];\n    if (!f) return toast('Choose the .xlsx file first.', 'warning');\n    try {\n      const X = await ensureXLSX();\n      const wb = X.read(await f.arrayBuffer(), { type: 'array', cellDates: false });\n      const book = {};\n      wb.SheetNames.forEach(n => { book[n] = X.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' }); });\n      p = { workbook: book };\n    } catch (e) { return toast(e.message || 'Could not read this file.', 'danger'); }\n  } else {\n    if (!val('oldId')) return toast('Enter the spreadsheet ID.', 'warning');\n    p = { spreadsheetId: val('oldId') };\n  }\n  const r = await run('importOld', p);\n  if (r) toast('Imported: ' + Object.keys(r.imported).map(k => r.imported[k] + ' ' + k).join(', '));\n}\nfunction setBackup() {\n  $('sBody').innerHTML = `<div class=\"cardx\"><div class=\"bd\"><h6 class=\"fw-bold\">Backup</h6>\n    <p class=\"text-mut small\">All data is saved in your Firebase database and a copy is kept on every device that uses the system. For extra safety, download a full backup file (all tables) once a week and keep it in Google Drive or on a USB.</p>\n    <button class=\"btn btn-brand\" onclick=\"downloadBackup()\"><i class=\"bi bi-download\"></i> Download full backup (.json)</button></div></div>`;\n}\nasync function downloadBackup() {\n  const r = await run('backup');\n  if (!r || !r.tables) return;\n  const a = document.createElement('a');\n  a.href = URL.createObjectURL(new Blob([JSON.stringify(r)], { type: 'application/json' }));\n  a.download = 'restaurant-pos-backup-' + today() + '.json';\n  document.body.appendChild(a); a.click(); a.remove();\n  toast('Backup downloaded.');\n}\nfunction openPassword() {\n  modal({\n    title: 'Change Password',\n    body: `<div class=\"row g-3\">${field('cpO', 'Current password', inp('cpO', '', 'password'))}${field('cpN', 'New password', inp('cpN', '', 'password'))}</div>`,\n    onSave: async () => !!(await run('changePassword', { oldPassword: $('cpO').value, newPassword: $('cpN').value }, 'Password changed.'))\n  });\n}\n\n/* ================================================================ CASH DRAWER (cashier) */\nfunction notesHtml(px, denoms, prev) {\n  prev = prev || {};\n  return `<table class=\"tbl notes\"><tr><th>Note</th><th style=\"width:120px\">Count</th><th class=\"num\">Amount</th></tr>\n    ${denoms.map(d => `<tr><td class=\"fw-bold\">${cur()} ${fmt(d)}</td><td><input type=\"number\" min=\"0\" step=\"1\" inputmode=\"numeric\" class=\"form-control form-control-sm ${px}n\" data-d=\"${d}\" value=\"${prev[d] || ''}\"></td><td class=\"num ${px}a\" data-d=\"${d}\">0</td></tr>`).join('')}\n    <tr><td class=\"fw-bold\">Coins (total)</td><td><input type=\"number\" min=\"0\" step=\"any\" inputmode=\"decimal\" class=\"form-control form-control-sm\" id=\"${px}coins\" value=\"${prev.coins || ''}\"></td><td class=\"num\" id=\"${px}ca\">0</td></tr>\n    <tfoot><tr><td colspan=\"2\">Total cash</td><td class=\"num fs-5\" id=\"${px}tot\">0</td></tr></tfoot></table>`;\n}\nfunction notesBind(px) {\n  const upd = () => {\n    let t = 0;\n    document.querySelectorAll('.' + px + 'n').forEach(i => { const a = N(i.dataset.d) * Math.floor(N(i.value)); t += a; document.querySelector(`.${px}a[data-d=\"${i.dataset.d}\"]`).textContent = fmt(a); });\n    const c = N($(px + 'coins').value); $(px + 'ca').textContent = fmt2(c); t += c;\n    $(px + 'tot').textContent = money(t);\n  };\n  document.querySelectorAll('.' + px + 'n, #' + px + 'coins').forEach(i => i.addEventListener('input', upd));\n  upd();\n}\nfunction notesRead(px) {\n  const notes = {}; let total = 0;\n  document.querySelectorAll('.' + px + 'n').forEach(i => { const n = Math.floor(N(i.value)); if (n) { notes[i.dataset.d] = n; total += n * N(i.dataset.d); } });\n  const coins = N($(px + 'coins').value);\n  return { notes, coins, total: total + coins };\n}\nlet DR = null;\nPAGES.drawer = async function () {\n  if (needBranch()) return;\n  $('content').innerHTML = '<div class=\"cardx\"><div class=\"empty\">Loading…</div></div>';\n  DR = await run('getDrawer');\n  if (!DR || PAGE !== 'drawer') return;\n  const x = DR.session;\n  if (!x) {\n    $('content').innerHTML = `<div class=\"cardx\" style=\"max-width:560px\"><div class=\"hd\"><h6><i class=\"bi bi-safe text-brand\"></i> Open Cash Drawer</h6></div><div class=\"bd\">\n      <p class=\"hint\">Count the cash in your drawer before you start and enter the number of notes of each kind.</p>${notesHtml('o', DR.denominations)}\n      <button class=\"btn btn-brand btn-lg w-100 mt-3\" onclick=\"openDrawer()\"><i class=\"bi bi-unlock\"></i> Open Drawer</button></div></div>`;\n    notesBind('o');\n    return;\n  }\n  $('content').innerHTML = `<div class=\"row g-3\">\n    <div class=\"col-lg-5\"><div class=\"cardx\"><div class=\"hd\"><h6><i class=\"bi bi-safe text-brand\"></i> Drawer is open</h6><span class=\"pill p-ok ms-auto\">Open</span></div><div class=\"bd\">\n      <div class=\"d-flex justify-content-between mb-1\"><span class=\"text-mut\">Branch</span><b>${esc(x.branch)}</b></div>\n      <div class=\"d-flex justify-content-between mb-1\"><span class=\"text-mut\">Opened at</span><b>${esc(x.openedAt)}</b></div>\n      <div class=\"d-flex justify-content-between mb-3\"><span class=\"text-mut\">Opening cash</span><b>${money(x.opening)}</b></div>\n      <div class=\"d-grid gap-2\">\n        <div class=\"d-flex gap-2\"><button class=\"btn btn-outline-success flex-fill\" onclick=\"cashMoveModal('In')\"><i class=\"bi bi-box-arrow-in-down\"></i> Pay In</button>\n        <button class=\"btn btn-outline-danger flex-fill\" onclick=\"cashMoveModal('Out')\"><i class=\"bi bi-box-arrow-up\"></i> Pay Out</button></div>\n        <button class=\"btn btn-dark btn-lg\" onclick=\"closeDrawerModal()\"><i class=\"bi bi-lock\"></i> Close Drawer</button></div>\n      <p class=\"hint mt-3 mb-0\">At closing, count all cash and enter the notes. Any shortage or excess against the system is charged to your account as per company policy.</p></div></div></div>\n    <div class=\"col-lg-7\"><div class=\"cardx\"><div class=\"hd\"><h6>Pay in / pay out this shift</h6></div><div class=\"tw\">${x.moves.length ? `<table class=\"tbl\"><tr><th>Time</th><th>Type</th><th>Purpose</th><th>Note</th><th class=\"num\">Amount</th></tr>\n      ${x.moves.map(m => `<tr><td class=\"small\">${esc(m.date.substring(11, 16))}</td><td><span class=\"pill ${m.type === 'In' ? 'p-ok' : 'p-bad'}\">${m.type === 'In' ? 'Pay In' : 'Pay Out'}</span></td><td>${esc(m.purpose)}</td><td class=\"small\">${esc(m.note)}</td><td class=\"num\">${fmt2(m.amount)}</td></tr>`).join('')}</table>` : '<div class=\"empty\">No pay in / pay out yet.</div>'}</div></div></div></div>`;\n};\nasync function openDrawer() {\n  const c = notesRead('o');\n  if (!await confirmBox('Open drawer with ' + money(c.total) + '?')) return;\n  if (await run('openDrawer', { notes: c.notes, coins: c.coins }, 'Drawer opened. You can take payments now.')) PAGES.drawer();\n}\nfunction cashMoveModal(type) {\n  const purposes = type === 'In' ? [['Float', 'Change / float from manager'], ['Other', 'Other']] : [['Expense', 'Expense (e.g. ice, delivery, repair)'], ['Vendor', 'Payment to a vendor'], ['Other', 'Other (handed to manager etc.)']];\n  modal({\n    title: type === 'In' ? 'Pay In (cash added to drawer)' : 'Pay Out (cash taken from drawer)', saveText: 'Save',\n    body: `<div class=\"row g-3\">${field('cmP', 'Purpose', sel('cmP', purposes.map(x => opt(x[0], x[1])).join(''), 'onchange=\"cmPurpose()\"'))}\n      <div class=\"col-12\" id=\"cmCatW\">${field('cmC', 'Expense category', sel('cmC', '<option value=\"\">-- Category --</option>' + csv(B.settings.Expense_Categories).map(c => opt(c, c)).join('')))}</div>\n      <div class=\"col-12\" id=\"cmVenW\">${field('cmV', 'Vendor', sel('cmV', '<option value=\"\">-- Vendor --</option>' + DR.vendors.map(v => opt(v.id, v.name)).join('')))}</div>\n      ${field('cmA', 'Amount', inp('cmA', '', 'number', 'min=\"0\" inputmode=\"decimal\"'), 'col-6')}${field('cmN', 'Note / reason', inp('cmN', ''), 'col-6')}</div>`,\n    after: () => cmPurpose(),\n    onSave: async () => {\n      const r = await run('cashMove', { type, purpose: val('cmP'), category: val('cmC'), vendorId: val('cmV'), amount: val('cmA'), note: val('cmN') }, 'Saved.');\n      if (r) PAGES.drawer();\n      return !!r;\n    }\n  });\n}\nfunction cmPurpose() { $('cmCatW').style.display = val('cmP') === 'Expense' ? '' : 'none'; $('cmVenW').style.display = val('cmP') === 'Vendor' ? '' : 'none'; }\nfunction closeDrawerModal(sessionId, title) {\n  const denoms = DR ? DR.denominations : csv(B.settings.Denominations).map(Number);\n  modal({\n    title: title || 'Close Drawer: count your cash', saveText: 'Close Drawer',\n    body: `<p class=\"hint\">Count every note in the drawer and enter the numbers. The expected amount is not shown.</p>${notesHtml('c', denoms)}\n      <div class=\"mt-2\">${field('cNote', 'Note (optional)', inp('cNote', ''))}</div>`,\n    after: () => notesBind('c'),\n    onSave: async () => {\n      const c = notesRead('c');\n      if (!await confirmBox('Close drawer with counted cash ' + money(c.total) + '? This cannot be changed later.')) return false;\n      const r = await run('closeDrawer', { sessionId: sessionId || '', notes: c.notes, coins: c.coins, note: val('cNote') });\n      if (!r) return false;\n      if (r.difference !== undefined) toast(`Drawer closed. Expected ${money(r.expected)}, counted ${money(r.counted)}, difference ${fmt2(r.difference)}, fine ${fmt2(r.fine)}.`, r.difference ? 'warning' : 'success');\n      else toast('Drawer closed. Hand over ' + money(r.counted) + ' to your manager.');\n      renderPage();\n      return true;\n    }\n  });\n}\n\n/* ================================================================ MY ACCOUNT */\nPAGES.myaccount = async function () {\n  $('content').innerHTML = '<div class=\"cardx\"><div class=\"empty\">Loading…</div></div>';\n  const r = await run('getStaffLedger', {});\n  if (!r || PAGE !== 'myaccount') return;\n  $('content').innerHTML = staffLedgerHtml(r);\n};\nfunction staffLedgerHtml(r) {\n  return `<div class=\"row g-3 mb-3\">\n      <div class=\"col-6 col-xl-3\">${kpi('Balance due', money(r.balance), 'exclamation-circle', r.balance > 0 ? 'ic-r' : 'ic-g')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Total fines', money(r.fines), 'receipt-cutoff', 'ic-o')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Recovered', money(r.recovered), 'cash', 'ic-b')}</div>\n      <div class=\"col-6 col-xl-3\">${kpi('Waived', money(r.waived), 'hand-thumbs-up', 'ic-s')}</div></div>\n    <div class=\"cardx\"><div class=\"hd\"><h6>Account: ${esc(r.name || r.username)}</h6><span class=\"hint\">Fines for cash short / excess and how they were settled</span></div>\n    <div class=\"tw\">${r.rows.length ? `<table class=\"tbl\"><tr><th>Date</th><th>Type</th><th>Note</th><th>By</th><th class=\"num\">Amount</th><th class=\"num\">Balance</th></tr>\n    ${r.rows.map(x => `<tr><td>${esc(x.date)}</td><td><span class=\"pill ${x.type === 'Fine' ? 'p-bad' : x.type === 'Recovery' ? 'p-info' : 'p-ok'}\">${esc(x.type)}</span></td><td class=\"small\">${esc(x.note)}${x.method ? ' (' + esc(x.method) + ')' : ''}</td><td class=\"small\">${esc(x.by)}</td>\n      <td class=\"num\">${fmt2(x.amount)}</td><td class=\"num fw-bold\">${fmt2(x.balance)}</td></tr>`).join('')}</table>` : '<div class=\"empty\">No entries. Keep it that way!</div>'}</div></div>`;\n}\n\n/* ================================================================ CASH SESSIONS (manager) */\nlet CSF = { from: '', to: '', list: [] };\nPAGES.sessions = async function () {\n  CSF.from = CSF.from || today(); CSF.to = CSF.to || today();\n  $('content').innerHTML = `<div class=\"cardx\"><div class=\"hd toolbar\">\n    <div><label class=\"form-label\">From</label><input type=\"date\" id=\"csF\" class=\"form-control form-control-sm\" value=\"${CSF.from}\"></div>\n    <div><label class=\"form-label\">To</label><input type=\"date\" id=\"csT\" class=\"form-control form-control-sm\" value=\"${CSF.to}\"></div>\n    <button class=\"btn btn-sm btn-dark\" onclick=\"CSF.from=val('csF');CSF.to=val('csT');PAGES.sessions()\"><i class=\"bi bi-funnel\"></i> Show</button>\n    <span class=\"hint\">Open drawers are always listed. Expected = opening + cash sales + pay in − pay out.</span>\n  </div><div class=\"tw\" id=\"csList\"><div class=\"empty\">Loading…</div></div></div>`;\n  const r = await run('getSessions', { from: CSF.from, to: CSF.to });\n  if (!r || PAGE !== 'sessions') return;\n  CSF.list = r;\n  const dif = d => d === null ? '<span class=\"text-mut\">-</span>' : `<span class=\"fw-bold ${d < 0 ? 'text-danger' : d > 0 ? 'text-warning' : 'text-success'}\">${d > 0 ? '+' : ''}${fmt2(d)}</span>`;\n  $('csList').innerHTML = r.length ? `<table class=\"tbl\"><tr><th>Cashier</th>${B.branchId === 'ALL' ? '<th>Branch</th>' : ''}<th>Opened</th><th>Closed</th><th class=\"num\">Opening</th><th class=\"num\">Cash sales</th><th class=\"num\">In</th><th class=\"num\">Out</th><th class=\"num\">Expected</th><th class=\"num\">Counted</th><th class=\"num\">Short / Excess</th><th class=\"num\">Fine</th><th></th></tr>\n    ${r.map(x => `<tr><td class=\"fw-bold\">${esc(x.cashier)}</td>${B.branchId === 'ALL' ? `<td>${esc(x.branch)}</td>` : ''}<td class=\"small\">${esc(x.openedAt)}</td><td class=\"small\">${x.status === 'Open' ? '<span class=\"pill p-ok\">Open</span>' : esc(x.closedAt)}</td>\n      <td class=\"num\">${fmt2(x.opening)}</td><td class=\"num\">${fmt2(x.sales)}</td><td class=\"num\">${fmt2(x.cashIn)}</td><td class=\"num\">${fmt2(x.cashOut)}</td><td class=\"num\">${fmt2(x.expected)}</td>\n      <td class=\"num\">${x.counted === null ? '-' : fmt2(x.counted)}</td><td class=\"num\">${dif(x.difference)}</td><td class=\"num ${x.fine ? 'text-danger fw-bold' : ''}\">${x.fine ? fmt2(x.fine) : '-'}</td>\n      <td class=\"text-end text-nowrap\"><button class=\"btn btn-sm btn-light\" onclick=\"viewSession('${x.id}')\"><i class=\"bi bi-eye\"></i></button>\n      ${x.status === 'Open' ? `<button class=\"btn btn-sm btn-outline-dark\" onclick=\"closeDrawerModal('${x.id}','Close drawer of ${esc(x.cashier)}')\">Close</button>` : ''}</td></tr>`).join('')}\n    <tfoot><tr><td colspan=\"${B.branchId === 'ALL' ? 10 : 9}\">${r.length} sessions</td><td class=\"num\">${fmt2(r.reduce((s, x) => s + (x.difference || 0), 0))}</td><td class=\"num\">${fmt2(r.reduce((s, x) => s + x.fine, 0))}</td><td></td></tr></tfoot></table>`\n    : '<div class=\"empty\">No cash sessions in this period.</div>';\n};\nfunction viewSession(id) {\n  const x = CSF.list.find(y => y.id === id);\n  const nt = (o) => { const k = Object.keys(o).filter(k => k !== 'coins').sort((a, b) => b - a); return k.map(d => `${cur()} ${fmt(d)} × ${o[d]} = ${fmt(d * o[d])}`).concat(o.coins ? ['Coins = ' + fmt2(o.coins)] : []).join('<br>') || '-'; };\n  modal({\n    title: 'Cash session · ' + esc(x.cashier), size: 'lg',\n    body: `<div class=\"row g-3\"><div class=\"col-md-6\"><h6 class=\"fw-bold\">Opening notes</h6><div class=\"small\">${nt(x.openingNotes)}</div><div class=\"fw-bold mt-1\">${money(x.opening)}</div></div>\n      <div class=\"col-md-6\"><h6 class=\"fw-bold\">Closing notes</h6><div class=\"small\">${x.status === 'Open' ? 'Still open' : nt(x.closingNotes)}</div>${x.counted !== null ? `<div class=\"fw-bold mt-1\">${money(x.counted)}</div>` : ''}</div></div>\n      <h6 class=\"fw-bold mt-3\">Pay in / out</h6>${x.moves.length ? `<table class=\"tbl\">${x.moves.map(m => `<tr><td class=\"small\">${esc(m.date)}</td><td>${m.type === 'In' ? 'Pay In' : 'Pay Out'}</td><td>${esc(m.purpose)}</td><td class=\"small\">${esc(m.note)}</td><td class=\"num\">${fmt2(m.amount)}</td></tr>`).join('')}</table>` : '<div class=\"text-mut small\">None</div>'}\n      <table class=\"tbl mt-3\"><tr><td>Opening</td><td class=\"num\">${fmt2(x.opening)}</td></tr><tr><td>+ Cash sales</td><td class=\"num\">${fmt2(x.sales)}</td></tr><tr><td>+ Pay in</td><td class=\"num\">${fmt2(x.cashIn)}</td></tr><tr><td>− Pay out</td><td class=\"num\">${fmt2(x.cashOut)}</td></tr>\n      <tr><td class=\"fw-bold\">Expected</td><td class=\"num fw-bold\">${fmt2(x.expected)}</td></tr>${x.counted !== null ? `<tr><td>Counted</td><td class=\"num\">${fmt2(x.counted)}</td></tr><tr><td class=\"fw-bold\">Short / excess</td><td class=\"num fw-bold\">${fmt2(x.difference)}</td></tr><tr><td>Fine charged</td><td class=\"num\">${fmt2(x.fine)}</td></tr>` : ''}</table>\n      ${x.note ? `<div class=\"small text-mut mt-2\">Note: ${esc(x.note)}</div>` : ''}${x.closedBy ? `<div class=\"small text-mut\">Closed by ${esc(x.closedBy)}</div>` : ''}`\n  });\n}\n\n/* ================================================================ CASHIER ACCOUNTS (manager) */\nPAGES.staff = async function () {\n  $('content').innerHTML = '<div class=\"cardx\"><div class=\"empty\">Loading…</div></div>';\n  const r = await run('getStaffAccounts');\n  if (!r || PAGE !== 'staff') return;\n  $('content').innerHTML = `<div class=\"row g-3 mb-3\"><div class=\"col-6 col-xl-3\">${kpi('Total due from cashiers', money(r.reduce((s, x) => s + x.balance, 0)), 'person-exclamation', 'ic-r')}</div></div>\n    <div class=\"cardx\"><div class=\"hd\"><h6>Cashier Accounts</h6><span class=\"hint\">Short: ${esc(B.settings.Short_Fine_Percent)}% fine · Excess: ${esc(B.settings.Excess_Fine_Percent)}% fine (change in Settings)</span></div>\n    <div class=\"tw\">${r.length ? `<table class=\"tbl\"><tr><th>Cashier</th><th>Branch</th><th class=\"num\">Shifts</th><th class=\"num\">Total short</th><th class=\"num\">Total excess</th><th class=\"num\">Fines</th><th class=\"num\">Recovered</th><th class=\"num\">Waived</th><th class=\"num\">Balance due</th><th></th></tr>\n    ${r.map(x => `<tr><td class=\"fw-bold\">${esc(x.name || x.username)} <span class=\"text-mut small\">${esc(x.username)}</span></td><td>${esc(x.branch)}</td><td class=\"num\">${x.shifts}</td><td class=\"num text-danger\">${fmt2(x.short)}</td><td class=\"num\">${fmt2(x.excess)}</td>\n      <td class=\"num\">${fmt2(x.fines)}</td><td class=\"num\">${fmt2(x.recovered)}</td><td class=\"num\">${fmt2(x.waived)}</td><td class=\"num fw-bold ${x.balance > 0 ? 'text-danger' : ''}\">${fmt2(x.balance)}</td>\n      <td class=\"text-end\"><button class=\"btn btn-sm btn-outline-dark\" onclick=\"staffLedger('${x.userId}')\"><i class=\"bi bi-journal-text\"></i> Account</button></td></tr>`).join('')}</table>` : '<div class=\"empty\">No cashiers yet.</div>'}</div></div>\n    <div id=\"staffBox\" class=\"mt-3\"></div>`;\n};\nasync function staffLedger(uid) {\n  const r = await run('getStaffLedger', { userId: uid });\n  if (!r) return;\n  $('staffBox').innerHTML = (can('admin') ? `<div class=\"d-flex gap-2 mb-2 justify-content-end\"><button class=\"btn btn-sm btn-outline-primary\" onclick=\"staffEntryModal('${uid}','Recovery')\">Record recovery</button>\n    <button class=\"btn btn-sm btn-outline-success\" onclick=\"staffEntryModal('${uid}','Waive')\">Waive</button><button class=\"btn btn-sm btn-outline-danger\" onclick=\"staffEntryModal('${uid}','Fine')\">Add fine</button></div>` : '') + staffLedgerHtml(r);\n  $('staffBox').scrollIntoView({ behavior: 'smooth' });\n}\nfunction staffEntryModal(uid, type) {\n  const T = { Recovery: 'Record recovery (money received from cashier or cut from salary)', Waive: 'Waive part of the balance', Fine: 'Add a manual fine' }[type];\n  modal({\n    title: T,\n    body: `<div class=\"row g-3\">${field('seD', 'Date', inp('seD', today(), 'date'), 'col-6')}${field('seA', 'Amount', inp('seA', '', 'number', 'min=\"0\"'), 'col-6')}\n      ${type === 'Recovery' ? field('seM', 'Received in', sel('seM', opt('Cash', 'Cash') + opt('Bank', 'Bank')), 'col-6') : ''}${field('seN', 'Note', inp('seN', ''), type === 'Recovery' ? 'col-6' : 'col-12')}</div>`,\n    onSave: async () => {\n      const r = await run('saveStaffEntry', { userId: uid, type, date: val('seD'), amount: val('seA'), method: val('seM'), note: val('seN') }, 'Saved.');\n      if (r) { await PAGES.staff(); staffLedger(uid); }\n      return !!r;\n    }\n  });\n}\n\n/* ================================================================ HELP & USER GUIDE */\nconst HELP = [\n  ['start', 'Getting started', `\n    <ol>\n      <li><b>Sign in</b> as the Admin. ${WEB ? 'On a new system the first username and password you type become the Admin login.' : 'On a new system the login is <code>admin</code> / <code>admin123</code>; change it at once with the key button at the bottom of the left menu.'}</li>\n      <li><b>Settings → General</b>: business name, currency, tax %, receipt footer, order types, payment methods, expense categories, and the opening cash and bank balance on the day you start.</li>\n      <li><b>Settings → Branches</b>: rename \"Main Branch\" and add your other branches.</li>\n      <li><b>Settings → Users</b>: create a login for every staff member and give each one a role and a branch.</li>\n      <li><b>Menu &amp; Recipes → Standard Recipe Library</b>: import the dishes you sell. Then open each item and set your own quantities and prices.</li>\n      <li><b>Vendors &amp; Ledger</b>: add your suppliers with any amount you already owe them (opening balance).</li>\n      <li><b>Purchases</b>: enter your first purchase bill, or use <b>Stock → Opening Stock</b> for stock you already have.</li>\n      <li>Start selling from <b>POS / New Order</b>.</li>\n    </ol>`],\n  ['branches', 'How branches work', `\n    <ul>\n      <li>Each branch has its <b>own stock, orders, purchase bills, expenses and order numbers</b> (MAIN-1001, DHA-1001 …).</li>\n      <li>The <b>menu, recipes, deals, raw material list, vendors and units are shared</b> by all branches, so a recipe change applies everywhere.</li>\n      <li>The <b>branch selector at the top</b> decides which branch you are working in. Admins (and managers without a fixed branch) can switch it; everyone else is locked to their own branch.</li>\n      <li>Reports can show one branch or <b>All Branches</b>. The Balance Sheet is always for the whole business.</li>\n      <li>Move stock between branches with <b>Stock → Transfer</b>. It leaves the sending branch and arrives in the other branch at the same cost.</li>\n      <li>Add a branch: <b>Settings → Branches → New Branch</b> (short code + name). A branch you stop using can be made Inactive; its history stays.</li>\n    </ul>`],\n  ['users', 'Users and roles', `\n    <p>Create users in <b>Settings → Users → New User</b> (Admin only). Choose a username, password, role and branch.</p>\n    <table class=\"tbl mb-2\"><tr><th>Role</th><th>Can use</th></tr>\n      <tr><td><b>Admin</b></td><td>Everything in all branches, including Menu &amp; Recipes, Settings, users and the Balance Sheet entries.</td></tr>\n      <tr><td><b>Manager</b></td><td>POS, Cashier, Orders, Stock, Purchases, Vendors, Payments, Expenses and Reports. With a branch set, only that branch.</td></tr>\n      <tr><td><b>Cashier</b></td><td>Cash Drawer (open / close with note count), POS, Cashier (take payments, cancel pending orders), Orders History and My Account. No sales totals are shown.</td></tr>\n      <tr><td><b>Order Taker</b></td><td>POS only: takes orders and sends them to the cashier.</td></tr></table>\n    <ul><li>Forgot a password? The admin opens the user, types a new password and saves.</li>\n      <li>Someone leaves: set the user to <b>Inactive</b>. Their old orders keep their name.</li>\n      <li>Passwords are stored encrypted (hashed)${WEB ? ' and must be at least 6 characters' : ''}. A login lasts 6 hours of inactivity.</li></ul>`],\n  ['daily', 'Daily work: orders and payments', `\n    <ol>\n      <li><b>POS</b>: pick Dine-In, Takeaway or Delivery, add the table or customer, tap items. Tiles show <span class=\"pill p-bad\">OUT</span> or \"3 left\" from the current stock.</li>\n      <li><b>Send to Cashier</b> creates a pending order (stock is reserved, not yet deducted). Cashiers and above can press <b>Pay Now</b> to do it in one step.</li>\n      <li><b>Cashier</b>: open the order, enter a discount (Rs or %), choose the payment method, type the amount received; change is shown. Confirm to print the receipt.</li>\n      <li>On payment, every recipe in the order is <b>deducted from the branch stock</b> and the order's cost is saved.</li>\n      <li>Wrong order after payment? <b>Orders History → open order → Void</b> (Manager/Admin). The stock comes back and the sale leaves the reports.</li>\n    </ol>`],\n  ['stock', 'Stock and the weighted average cost', `\n    <p>Every raw material has one <b>stock unit</b> (GRM, ML or PCS is best). You can buy in KG, L, DZN or your own units; the system converts.</p>\n    <div class=\"cardx bd mb-2\" style=\"background:#fff7ed\"><b>Weighted average cost formula</b><br>\n      New average cost = (current stock × current average cost + purchased quantity × purchase rate) ÷ (current stock + purchased quantity)<br>\n      <span class=\"hint\">Example: 10 KG chicken at 800/KG in stock, buy 5 KG at 860/KG → (10×800 + 5×860) ÷ 15 = 820/KG.</span></div>\n    <ul>\n      <li>Each branch keeps its own average cost. Sales, wastage and transfers go out at the current average; they do not change it.</li>\n      <li><b>Wastage</b>: spoiled or damaged stock. <b>Stock Count</b>: enter what you physically counted; the difference is recorded. <b>Opening Stock</b>: stock you already had when starting.</li>\n      <li><b>Reorder level</b> on each material drives the Low Stock list on the dashboard.</li>\n      <li>Stock can never go below zero unless you turn on \"Allow sales when stock is short\" in Settings.</li>\n      <li><b>Stock Movements</b> shows every change with user and time. <b>Stock Report</b> gives opening, purchased, sold, wasted and closing stock for any dates.</li>\n    </ul>`],\n  ['recipes', 'Recipes, items and deals', `\n    <ul>\n      <li>A menu item's <b>recipe</b> lists the raw material for <b>one serving</b>. Quantities can be in any matching unit (for example 0.15 KG or 150 GRM).</li>\n      <li>The item form shows the <b>recipe cost</b> and <b>margin</b> using the selected branch's average cost.</li>\n      <li>Use the copy button to make a variant (for example Large from Regular) and adjust it.</li>\n      <li><b>Deals</b> are made of menu items; selling a deal deducts the recipe of every item inside it.</li>\n      <li>Items or deals with sales history are made Inactive instead of deleted, so old reports stay correct.</li>\n    </ul>`],\n  ['cash', 'Cash drawer, closing and cashier fines', `\n    <ol>\n      <li>At the start of the shift the cashier opens <b>Cash Drawer</b> and enters how many notes of each kind are in the drawer (5000, 1000, 500 … and coins). A cashier cannot take payments until the drawer is open.</li>\n      <li>During the shift the cashier only takes payments (POS / Cashier). Cash put into the drawer is a <b>Pay In</b>; cash taken out for an expense, a vendor or the manager is a <b>Pay Out</b> with a reason. Expense and vendor pay outs are also posted to Expenses / the vendor ledger.</li>\n      <li>At the end of the shift the cashier presses <b>Close Drawer</b> and counts the notes again. The cashier never sees sales totals or the expected amount (blind closing).</li>\n      <li>The system works out: <b>Expected cash = opening + cash sales + pay in − pay out</b>. Difference = counted − expected.</li>\n      <li><b>Short</b>: the shortage is fined to the cashier (default 100%). <b>Excess</b>: half of the excess is fined (default 50%), and all the cash is still handed over. Both % can be changed in Settings → General.</li>\n      <li>Fines go to the cashier's account (<b>Cashier Accounts</b>, and <b>My Account</b> for the cashier). The admin records a <b>Recovery</b> (cash received or salary cut) or <b>Waives</b> an amount.</li>\n      <li>Managers see every shift in <b>Cash Sessions</b> with the note breakdown, and can close a drawer the cashier forgot to close.</li>\n    </ol>`],\n  ['accounts', 'Vendors, ledger, payments and expenses', `\n    <ul>\n      <li><b>Purchase bill</b>: vendor, bill number, date and lines (material, quantity, unit, amount). Stock goes into the selected branch. \"Paid now\" records a payment with the bill; the rest stays payable.</li>\n      <li><b>Vendor ledger</b>: opening balance, bills (credit) and payments (debit) with a running balance. Filter by dates and print it for the vendor.</li>\n      <li><b>Vendor Payments</b>: pay any amount by cash, bank transfer or cheque at any time.</li>\n      <li><b>Expenses</b>: salaries, rent, bills and other running costs of a branch. They reduce net profit.</li>\n      <li>Editing or deleting a bill safely reverses its stock; it is blocked if that stock has already been used.</li>\n    </ul>`],\n  ['reports', 'Reports: P&amp;L and Balance Sheet', `\n    <ul>\n      <li><b>Sales Report</b>: sales, payment methods, order types, item-wise and day-wise sales.</li>\n      <li><b>Profit &amp; Loss</b>: net revenue − recipe cost = gross profit; − expenses and wastage = net profit. Per branch or all branches, any dates.</li>\n      <li><b>Balance Sheet</b> (whole business, as on a date): Cash, Bank, customer receivable and Inventory on one side; vendor payables, tax payable and owner's equity on the other. It must show <span class=\"pill p-ok\">Balanced</span>.</li>\n      <li>For a correct balance sheet set <b>Opening cash / bank</b> in Settings once, and record money the owner adds or takes with <b>Balance Sheet → Capital / Drawing</b>.</li>\n      <li>Every report has a <b>Print</b> button.</li>\n    </ul>`],\n  ['changes', 'Making changes', `\n    <table class=\"tbl\"><tr><th>I want to change…</th><th>Where</th></tr>\n      <tr><td>Prices, recipes, categories</td><td>Menu &amp; Recipes → edit item</td></tr>\n      <tr><td>Tax, currency, receipt text, payment methods, order types, expense categories</td><td>Settings → General</td></tr>\n      <tr><td>New unit (TRAY, BOX, CARTON)</td><td>Settings → Units</td></tr>\n      <tr><td>Staff logins and roles</td><td>Settings → Users</td></tr>\n      <tr><td>Branch name, address, phone on receipt</td><td>Settings → Branches</td></tr>\n      <tr><td>Receipt paper size 80 / 58 mm</td><td>Settings → General (saved per device)</td></tr></table>\n    ${WEB ? `<p class=\"mt-2\"><b>Data</b> lives in your free <b>Firebase</b> database (Google Cloud) and a copy is kept on every device, so screens open instantly and all branches stay in sync live. Every save is checked on the server, so two cashiers can never use the same stock or order number. Download a <b>backup</b> every week: Settings → Backup.</p>\n    <p><b>Internet</b>: saving needs internet. If the connection drops, the app shows \"No internet connection. Nothing was saved.\" Just try again when it is back.</p>\n    <p><b>Code changes</b>: the code is in GitHub (Code.gs + Index.html). After a change, <code>node tools/build-web.js</code> rebuilds the <code>docs</code> folder and GitHub Pages publishes it. The link stays the same.</p>`\n    : `<p class=\"mt-2\"><b>Data</b> lives in the Google Sheet (one tab per table: Orders, Materials, Stock_Moves …). Do not delete rows there by hand; use the app so stock and ledgers stay correct. Google Sheets keeps version history (File → Version history) as a backup.</p>\n    <p><b>Code changes</b>: open the Sheet → Extensions → Apps Script, edit <code>Code.gs</code> or <code>Index</code>, save, then Deploy → Manage deployments → Edit → New version → Deploy. The web address stays the same.</p>`}`],\n  ['devices', 'Mobile, tablet and desktop', `\n    <ul>\n      <li>The system is a web app: open the same link in Chrome on any phone, tablet or computer. No install needed.</li>\n      <li>On a phone, use the ☰ button for the menu; on POS the orange bar at the bottom shows the cart.</li>\n      <li>Add it to the home screen (Chrome menu → Add to Home screen / Install app) to open it like an app.</li>\n      <li>Receipts print through the browser's print dialog to any connected receipt printer.</li>\n    </ul>`]\n];\nPAGES.help = function () {\n  $('content').innerHTML = `<div class=\"chips mb-3\">${HELP.map(h => `<button class=\"chip\" onclick=\"document.getElementById('h-${h[0]}').scrollIntoView({behavior:'smooth'})\">${h[1]}</button>`).join('')}</div>\n    <div class=\"row g-3\">${HELP.map(h => `<div class=\"col-xl-6\" id=\"h-${h[0]}\"><div class=\"cardx h-100\"><div class=\"hd\"><h6>${h[1]}</h6></div><div class=\"bd help\">${h[2]}</div></div></div>`).join('')}</div>`;\n};\n\n/* ================================================================ START */\n(async function start() {\n  if (!TOKEN) return;\n  try { enterApp(await call('boot')); } catch (e) { if (e.message) { showLogin(); toast(e.message, 'danger'); } }\n})();\n</script>\n</body>\n</html>\n";
