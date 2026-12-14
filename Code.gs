/**
 * Restaurant POS & Inventory Management - Backend (Code.gs)  v2
 * ------------------------------------------------------------
 * NEW in v2
 *  - Purchase bills (bill no / vendor / date / many items) with Edit & Delete; material Edit & Delete
 *  - Units sheet (dropdown list, managed from User Management tab)
 *  - Unit conversion on Stock-In (KG -> GRM, L -> ML ...), total-amount based costing
 *  - Orders / payments are BLOCKED when stock is not enough (stock can never go negative)
 *  - Auto schema migration (new columns are added to existing sheets, old data is kept)
 *  - Faster: per-request sheet cache, setup() runs only once per schema version
 *  - Dashboard opening/closing stock is now correct for past date ranges too
 *
 * IMPORTANT after pasting this file: run  setup()  once from the editor (Run button),
 * accept permissions, then Deploy > Manage deployments > Edit > New version > Deploy.
 */
const SPREADSHEET_ID = '';
const LOW_STOCK_THRESHOLD = 10;
const DT_FMT = 'yyyy-MM-dd HH:mm:ss';
const SCHEMA_VERSION = '3';

// NOTE: new columns are ALWAYS added at the END so old sheets stay compatible.
const SCHEMA = {
  Raw_Materials:   ['Material_ID', 'Material_Name', 'Unit', 'Current_Stock', 'Avg_Cost', 'Total_Value'],
  Recipes:         ['Recipe_ID', 'Menu_Item_ID', 'Menu_Item_Name', 'Material_ID', 'Qty_Required'],
  Menu_Items:      ['Item_ID', 'Item_Name', 'Category', 'Selling_Price', 'Recipe_Cost'],
  Deals:           ['Deal_ID', 'Deal_Number', 'Deal_Name', 'Total_Cost', 'Selling_Price'],
  Deal_Items:      ['Deal_ID', 'Item_ID', 'Quantity'],
  Orders:          ['Order_ID', 'Order_Number', 'Date', 'Total_Amount', 'Status', 'Order_Taker', 'Cashier'],
  Order_Details:   ['Detail_ID', 'Order_ID', 'Item_or_Deal_ID', 'Type', 'Qty', 'Price', 'Subtotal'],
  // Purchase_Qty = qty in the material's STOCK unit, Unit_Price = rate per STOCK unit (both auto-calculated)
  Stock_Purchases: ['Purchase_ID', 'Material_ID', 'Purchase_Qty', 'Unit_Price', 'Purchase_Date', 'Purchase_Unit', 'Entered_Qty', 'Total_Amount', 'Bill_ID'],
  Purchase_Bills:  ['Bill_ID', 'Bill_No', 'Vendor', 'Bill_Date', 'Total_Amount', 'Created_By', 'Created_At'],
  Users:           ['User_ID', 'Username', 'Password', 'Role'],
  Units:           ['Unit_ID', 'Unit_Name', 'Base_Unit', 'Factor']   // Factor = how many BASE units in 1 of this unit
};

// [Unit_Name, Base_Unit, Factor]
const DEFAULT_UNITS = [
  ['GRM', 'GRM', 1], ['KG', 'GRM', 1000], ['LB', 'GRM', 453.592], ['OZ', 'GRM', 28.3495],
  ['ML', 'ML', 1],   ['L', 'ML', 1000],
  ['PCS', 'PCS', 1], ['DZN', 'PCS', 12]
];

function doGet() {
  ensureSetup_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Restaurant POS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============================ SETUP / MIGRATION ============================ */
function ensureSetup_() {
  // Works even if PropertiesService permission was not granted yet (login will never break because of it)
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
        .setFontWeight('bold').setBackground('#e9ecef');
      s.setFrozenRows(1);
    } else {
      // migration: add any missing column header at the end of the header row
      const have = s.getRange(1, 1, 1, Math.max(s.getLastColumn(), 1)).getValues()[0]
        .map(function (h) { return String(h).trim(); });
      SCHEMA[name].forEach(function (col) {
        if (have.indexOf(col) === -1) {
          const c = have.length + 1;
          s.getRange(1, c).setValue(col).setFontWeight('bold').setBackground('#e9ecef');
          have.push(col);
        }
      });
    }
  });
  try { const pb = ss.getSheetByName('Purchase_Bills'); pb.getRange(1, 2, pb.getMaxRows(), 1).setNumberFormat('@'); } catch (e) {}
  cache_ = {};

  // default users
  const usersSheet = ss.getSheetByName('Users');
  if (usersSheet.getLastRow() === 1) {
    append_('Users', { User_ID: genId_('USR'), Username: 'admin', Password: '123', Role: 'Admin' });
    append_('Users', { User_ID: genId_('USR'), Username: 'cashier1', Password: '123', Role: 'Cashier' });
    append_('Users', { User_ID: genId_('USR'), Username: 'taker1', Password: '123', Role: 'Order Taker' });
  }

  // default units
  if (ss.getSheetByName('Units').getLastRow() === 1) {
    DEFAULT_UNITS.forEach(function (u) {
      append_('Units', { Unit_ID: genId_('UNT'), Unit_Name: u[0], Base_Unit: u[1], Factor: u[2] });
    });
  }
  // every unit already used by a material must exist in the Units list (as its own base unit)
  const units = read_('Units');
  read_('Raw_Materials').forEach(function (m) {
    const u = String(m.Unit || '').trim();
    if (u && !findUnit_(units, u)) {
      const nu = u.toUpperCase();
      append_('Units', { Unit_ID: genId_('UNT'), Unit_Name: nu, Base_Unit: nu, Factor: 1 });
      units.push({ Unit_Name: nu });
      if (u !== nu) setCell_('Raw_Materials', m._row, 'Unit', nu);
    }
  });

  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
}

/* ================================ HELPERS ================================== */
let cache_ = {};
function ss_() { return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }
function tz_() { if (!cache_.__tz) cache_.__tz = ss_().getSpreadsheetTimeZone(); return cache_.__tz; }
function now_() { return Utilities.formatDate(new Date(), tz_(), DT_FMT); }
function num_(v) { return Number(v) || 0; }
function r2_(v) { return Math.round(v * 100) / 100; }
function r4_(v) { return Math.round(v * 10000) / 10000; }
function r6_(v) { return Math.round(v * 1000000) / 1000000; }
function up_(v) { return String(v == null ? '' : v).trim().toUpperCase(); }
function genId_(prefix) { return prefix + '-' + Utilities.getUuid().substring(0, 8).toUpperCase(); }
function keyBy_(arr, k) { const m = {}; arr.forEach(function (o) { m[o[k]] = o; }); return m; }

// per-request cache: sheet is read once, cache is cleared for a sheet whenever it is written
function read_(name) {
  if (!cache_[name]) {
    const v = ss_().getSheetByName(name).getDataRange().getValues();
    const h = v[0], out = [];
    for (let i = 1; i < v.length; i++) {
      if (v[i].every(function (c) { return c === ''; })) continue;
      const o = { _row: i + 1 };
      h.forEach(function (k, j) {
        let c = v[i][j];
        if (c instanceof Date) c = Utilities.formatDate(c, tz_(), DT_FMT);
        o[k] = c;
      });
      out.push(o);
    }
    cache_[name] = out;
  }
  return cache_[name].map(function (o) { return Object.assign({}, o); });
}
function append_(name, obj) {
  delete cache_[name];
  ss_().getSheetByName(name).appendRow(SCHEMA[name].map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
}
function setCell_(name, row, key, val) {
  delete cache_[name];
  ss_().getSheetByName(name).getRange(row, SCHEMA[name].indexOf(key) + 1).setValue(val);
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { cache_ = {}; return fn(); } finally { lock.releaseLock(); }
}
function nextNumber_(tab, key, prefix, start) {
  let max = start - 1;
  read_(tab).forEach(function (r) {
    const n = parseInt(String(r[key]).replace(prefix + '-', ''), 10);
    if (n > max) max = n;
  });
  return prefix + '-' + (max + 1);
}

/* ================================== LOGIN ================================== */
function loginUser(username, password) {
  ensureSetup_();
  username = String(username || '').trim().toLowerCase();
  password = String(password || '').trim();
  const users = read_('Users');
  const user = users.find(u => String(u.Username).toLowerCase() === username && String(u.Password) === password);
  if (!user) throw new Error('Invalid username or password!');
  return {
    user: { Username: user.Username, Role: user.Role },
    bootstrap: getBootstrap()
  };
}

function getBootstrap() {
  ensureSetup_();
  const bl = buildBills_();
  return {
    materials: read_('Raw_Materials'),
    units: getUnits_(),
    bills: bl.bills,
    vendors: bl.vendors,
    menu: read_('Menu_Items'),
    deals: getDeals_(),
    pending: getPendingOrders(),
    users: read_('Users').map(u => ({ User_ID: u.User_ID, Username: u.Username, Role: u.Role })),
    nextDeal: nextNumber_('Deals', 'Deal_Number', 'DEAL', 1001),
    threshold: LOW_STOCK_THRESHOLD
  };
}

function getDeals_() {
  const di = read_('Deal_Items'), menu = keyBy_(read_('Menu_Items'), 'Item_ID');
  return read_('Deals').map(function (d) {
    d.items = di.filter(function (x) { return x.Deal_ID === d.Deal_ID; }).map(function (x) {
      return { Item_ID: x.Item_ID, Item_Name: menu[x.Item_ID] ? menu[x.Item_ID].Item_Name : '?', Quantity: num_(x.Quantity) };
    });
    return d;
  });
}

function addUser(username, password, role) {
  username = String(username || '').trim();
  password = String(password || '').trim();
  role = String(role || '').trim();
  if (!username || !password || !role) throw new Error('All fields are required.');
  return withLock_(function () {
    const exists = read_('Users').some(function (u) { return String(u.Username).toLowerCase() === username.toLowerCase(); });
    if (exists) throw new Error('Username already exists.');
    append_('Users', { User_ID: genId_('USR'), Username: username, Password: password, Role: role });
    return getBootstrap();
  });
}

/* ================================== UNITS ================================== */
function getUnits_() {
  return read_('Units').map(function (u) {
    return { Unit_ID: u.Unit_ID, Unit_Name: String(u.Unit_Name), Base_Unit: String(u.Base_Unit), Factor: num_(u.Factor) };
  });
}
function findUnit_(units, name) {
  const n = up_(name);
  return units.find(function (u) { return up_(u.Unit_Name) === n; });
}
// how many `toName` units are in 1 `fromName` unit  (KG -> GRM = 1000)
function unitFactor_(units, fromName, toName) {
  if (up_(fromName) === up_(toName)) return 1;
  const f = findUnit_(units, fromName), t = findUnit_(units, toName);
  if (!f || !t) throw new Error('Unit not found in Units list (' + fromName + ' / ' + toName + ').');
  if (up_(f.Base_Unit) !== up_(t.Base_Unit))
    throw new Error('Cannot convert ' + f.Unit_Name + ' to ' + t.Unit_Name + ' (different unit types). Choose a matching unit.');
  const fa = num_(f.Factor), ta = num_(t.Factor);
  if (fa <= 0 || ta <= 0) throw new Error('Invalid conversion factor in Units list.');
  return fa / ta;
}

/** p = { id (optional, for update), name, baseUnit ('__SELF__' = this is a base unit), factor } */
function saveUnit(p) {
  let name = up_(p.name);
  let base = up_(p.baseUnit);
  let factor = num_(p.factor);
  if (!name) throw new Error('Unit name is required.');
  return withLock_(function () {
    const units = read_('Units');
    if (units.some(function (u) { return up_(u.Unit_Name) === name && u.Unit_ID !== p.id; }))
      throw new Error('Unit "' + name + '" already exists.');
    const cur = p.id ? units.find(function (u) { return u.Unit_ID === p.id; }) : null;
    if (p.id && !cur) throw new Error('Unit not found.');
    const oldName = cur ? up_(cur.Unit_Name) : '';

    if (!base || base === '__SELF__' || base === name || (cur && base === oldName)) { base = name; factor = 1; }
    else {
      const b = units.find(function (u) { return up_(u.Unit_Name) === base && u.Unit_ID !== p.id; });
      if (!b || up_(b.Base_Unit) !== up_(b.Unit_Name)) throw new Error('Base unit "' + base + '" is not a valid base unit.');
      if (factor <= 0) throw new Error('Factor must be greater than 0 (example: 1 KG = 1000 GRM -> factor 1000).');
    }

    if (!cur) {
      append_('Units', { Unit_ID: genId_('UNT'), Unit_Name: name, Base_Unit: base, Factor: factor });
      return getBootstrap();
    }
    const wasBase = up_(cur.Base_Unit) === oldName;
    const dependents = units.filter(function (u) { return u.Unit_ID !== cur.Unit_ID && up_(u.Base_Unit) === oldName; });
    if (wasBase && base !== name && dependents.length)
      throw new Error('Other units (' + dependents.map(function (d) { return d.Unit_Name; }).join(', ') + ') depend on ' + cur.Unit_Name + '. Cannot turn it into a derived unit.');

    setCell_('Units', cur._row, 'Unit_Name', name);
    setCell_('Units', cur._row, 'Base_Unit', base);
    setCell_('Units', cur._row, 'Factor', factor);
    if (name !== oldName) {
      dependents.forEach(function (d) { setCell_('Units', d._row, 'Base_Unit', name); });
      read_('Raw_Materials').forEach(function (m) {
        if (up_(m.Unit) === oldName) setCell_('Raw_Materials', m._row, 'Unit', name);
      });
    }
    return getBootstrap();
  });
}

function deleteUnit(id) {
  return withLock_(function () {
    const units = read_('Units');
    const u = units.find(function (x) { return x.Unit_ID === id; });
    if (!u) throw new Error('Unit not found.');
    const n = up_(u.Unit_Name);
    const usedBy = read_('Raw_Materials').filter(function (m) { return up_(m.Unit) === n; });
    if (usedBy.length) throw new Error('Cannot delete ' + u.Unit_Name + ': used by material "' + usedBy[0].Material_Name + '"' + (usedBy.length > 1 ? ' and ' + (usedBy.length - 1) + ' more.' : '.'));
    const dep = units.filter(function (x) { return x.Unit_ID !== id && up_(x.Base_Unit) === n; });
    if (dep.length) throw new Error('Cannot delete ' + u.Unit_Name + ': units ' + dep.map(function (d) { return d.Unit_Name; }).join(', ') + ' depend on it.');
    delete cache_['Units'];
    ss_().getSheetByName('Units').deleteRow(u._row);
    return getBootstrap();
  });
}

/* ============================ MATERIALS / STOCK ============================ */
function addMaterial(name, unit) {
  name = String(name || '').trim();
  if (!name || !String(unit || '').trim()) throw new Error('Material name and unit are required.');
  return withLock_(function () {
    const u = findUnit_(getUnits_(), unit);
    if (!u) throw new Error('Please select a unit from the list (add new units in User Management).');
    const exists = read_('Raw_Materials').some(function (m) { return String(m.Material_Name).toLowerCase() === name.toLowerCase(); });
    if (exists) throw new Error('Material already exists.');
    append_('Raw_Materials', { Material_ID: genId_('MAT'), Material_Name: name, Unit: u.Unit_Name, Current_Stock: 0, Avg_Cost: 0, Total_Value: 0 });
    return getBootstrap();
  });
}

/* ===================== PURCHASE BILLS (Stock In) ===================== */
function dateOnly_(v) { return String(v || '').substring(0, 10); }

function buildBills_() {
  const mats = keyBy_(read_('Raw_Materials'), 'Material_ID');
  const purchases = read_('Stock_Purchases');
  function line(p) {
    const m = mats[p.Material_ID];
    const qty = num_(p.Purchase_Qty);
    return {
      purchaseId: p.Purchase_ID, materialId: p.Material_ID,
      material: m ? m.Material_Name : '(deleted)', stockUnit: m ? m.Unit : '',
      enteredQty: p.Entered_Qty === '' ? qty : num_(p.Entered_Qty),
      enteredUnit: p.Purchase_Unit || (m ? m.Unit : ''),
      qty: qty, rate: num_(p.Unit_Price),
      total: p.Total_Amount === '' ? r2_(qty * num_(p.Unit_Price)) : num_(p.Total_Amount)
    };
  }
  const byBill = {};
  purchases.forEach(function (p) { if (p.Bill_ID) (byBill[p.Bill_ID] = byBill[p.Bill_ID] || []).push(line(p)); });
  const out = [];
  read_('Purchase_Bills').forEach(function (b) {
    out.push({ id: b.Bill_ID, legacy: false, billNo: String(b.Bill_No), vendor: String(b.Vendor), date: dateOnly_(b.Bill_Date),
      total: num_(b.Total_Amount), by: b.Created_By, sort: String(b.Created_At || b.Bill_Date), lines: byBill[b.Bill_ID] || [] });
  });
  purchases.forEach(function (p) {   // old entries made before bills existed
    if (p.Bill_ID) return;
    const l = line(p);
    out.push({ id: p.Purchase_ID, legacy: true, billNo: '', vendor: '', date: dateOnly_(p.Purchase_Date), total: l.total, by: '', sort: String(p.Purchase_Date), lines: [l] });
  });
  out.sort(function (a, b) { return a.sort < b.sort ? 1 : (a.sort > b.sort ? -1 : 0); });
  const seen = {}, vendors = [];
  out.forEach(function (b) { if (b.vendor && !seen[up_(b.vendor)]) { seen[up_(b.vendor)] = 1; vendors.push(b.vendor); } });
  return { bills: out.slice(0, 80), vendors: vendors };
}

function stockState_(mats, st, mid) {
  if (!st[mid]) { const m = mats[mid]; st[mid] = { m: m, stock: num_(m.Current_Stock), avg: num_(m.Avg_Cost), start: num_(m.Current_Stock) }; }
  return st[mid];
}
function applyPurchase_(s, qty, rate) {
  const base = Math.max(s.stock, 0);
  s.avg = r6_(((base * s.avg) + (qty * rate)) / (base + qty));
  s.stock = r4_(s.stock + qty);
}
// undo one purchase: stock goes down, average cost is re-adjusted
function reversePurchase_(s, qty, rate) {
  const ns = r4_(s.stock - qty);
  if (s.stock > 0 && ns > 0) {
    const val = s.stock * s.avg - qty * rate;
    if (val > 0) s.avg = r6_(val / ns);
  }
  s.stock = ns;
}
function negativeCheck_(st) {
  const bad = Object.keys(st).filter(function (k) { return st[k].stock < -0.00001 && st[k].stock < st[k].start - 0.00001; });
  if (bad.length) {
    throw new Error('Is change se stock negative ho jayega (yeh stock pehle hi orders mein use ho chuka hai):\n' +
      bad.map(function (k) { return '• ' + st[k].m.Material_Name + ' → ' + st[k].stock + ' ' + st[k].m.Unit; }).join('\n'));
  }
}
function writeStates_(st) {
  Object.keys(st).forEach(function (k) {
    const s = st[k];
    setCell_('Raw_Materials', s.m._row, 'Current_Stock', s.stock);
    setCell_('Raw_Materials', s.m._row, 'Avg_Cost', s.avg);
    setCell_('Raw_Materials', s.m._row, 'Total_Value', r2_(s.stock * s.avg));
  });
}
function deleteRows_(name, rows) {
  const sh = ss_().getSheetByName(name);
  rows.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  delete cache_[name];
}
function purchaseDate_(billDate) {
  const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  return billDate === today ? now_() : billDate + ' 12:00:00';
}

/**
 * Save (or edit) a purchase bill with many items.
 * p = { billId?, legacyId?, billNo, vendor, billDate:'yyyy-MM-dd', user, lines:[{materialId, qty, unit, total}] }
 * Each line: qty is in `unit` (e.g. 1 KG) and total is the amount paid for that line.
 * The system converts to the material's stock unit, finds rate per unit and updates average cost.
 * Editing = old lines are reversed first, then the new lines are applied (all or nothing).
 */
function saveBill(p) {
  const vendor = String(p.vendor || '').trim(), billNo = String(p.billNo || '').trim(), billDate = String(p.billDate || '').trim();
  if (!vendor) throw new Error('Vendor name is required.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(billDate)) throw new Error('Bill date is required.');
  if (!p.lines || !p.lines.length) throw new Error('Add at least one item to the bill.');
  return withLock_(function () {
    const units = getUnits_(), mats = keyBy_(read_('Raw_Materials'), 'Material_ID');
    const purchases = read_('Stock_Purchases'), bills = read_('Purchase_Bills');
    const editing = p.billId ? bills.find(function (b) { return b.Bill_ID === p.billId; }) : null;
    if (p.billId && !editing) throw new Error('Bill not found.');
    let old = [];
    if (p.billId) old = purchases.filter(function (x) { return x.Bill_ID === p.billId; });
    else if (p.legacyId) old = purchases.filter(function (x) { return x.Purchase_ID === p.legacyId && !x.Bill_ID; });
    if (billNo && bills.some(function (b) { return b.Bill_ID !== p.billId && up_(b.Bill_No) === up_(billNo) && up_(b.Vendor) === up_(vendor); }))
      throw new Error('Bill "' + billNo + '" of vendor "' + vendor + '" is already saved. Use Edit on that bill.');

    const st = {};
    old.forEach(function (o) {
      if (mats[o.Material_ID]) reversePurchase_(stockState_(mats, st, o.Material_ID), num_(o.Purchase_Qty), num_(o.Unit_Price));
    });
    const newLines = []; let billTotal = 0;
    p.lines.forEach(function (l, i) {
      const m = mats[l.materialId], n = 'Line ' + (i + 1);
      if (!m) throw new Error(n + ': material not found.');
      const qty = num_(l.qty), total = num_(l.total);
      if (qty <= 0) throw new Error(n + ' (' + m.Material_Name + '): quantity must be greater than 0.');
      if (total < 0) throw new Error(n + ' (' + m.Material_Name + '): amount cannot be negative.');
      const pUnit = String(l.unit || m.Unit).trim();
      let factor;
      try { factor = unitFactor_(units, pUnit, m.Unit); } catch (e) { throw new Error(n + ' (' + m.Material_Name + '): ' + e.message); }
      const conv = r4_(qty * factor);
      if (conv <= 0) throw new Error(n + ' (' + m.Material_Name + '): converted quantity is too small.');
      const rate = r6_(total / conv);
      applyPurchase_(stockState_(mats, st, l.materialId), conv, rate);
      billTotal += total;
      newLines.push({ mid: l.materialId, qty: qty, unit: pUnit.toUpperCase(), conv: conv, rate: rate, total: r2_(total) });
    });
    negativeCheck_(st);

    // ---- everything is valid: now write ----
    writeStates_(st);
    if (old.length) deleteRows_('Stock_Purchases', old.map(function (o) { return o._row; }));
    let billId = p.billId;
    if (editing) {
      setCell_('Purchase_Bills', editing._row, 'Bill_No', billNo);
      setCell_('Purchase_Bills', editing._row, 'Vendor', vendor);
      setCell_('Purchase_Bills', editing._row, 'Bill_Date', billDate);
      setCell_('Purchase_Bills', editing._row, 'Total_Amount', r2_(billTotal));
    } else {
      billId = genId_('BIL');
      append_('Purchase_Bills', { Bill_ID: billId, Bill_No: billNo, Vendor: vendor, Bill_Date: billDate, Total_Amount: r2_(billTotal), Created_By: String(p.user || ''), Created_At: now_() });
    }
    const pd = purchaseDate_(billDate);
    newLines.forEach(function (x) {
      append_('Stock_Purchases', { Purchase_ID: genId_('PUR'), Material_ID: x.mid, Purchase_Qty: x.conv, Unit_Price: x.rate, Purchase_Date: pd,
        Purchase_Unit: x.unit, Entered_Qty: x.qty, Total_Amount: x.total, Bill_ID: billId });
    });
    recalcCosts_();
    return getBootstrap();
  });
}

/** key = Bill_ID (BIL-...) or, for old entries made before bills existed, Purchase_ID (PUR-...) */
function deleteBill(key) {
  return withLock_(function () {
    const mats = keyBy_(read_('Raw_Materials'), 'Material_ID'), purchases = read_('Stock_Purchases');
    const isBill = String(key).indexOf('BIL-') === 0;
    const bill = isBill ? read_('Purchase_Bills').find(function (b) { return b.Bill_ID === key; }) : null;
    if (isBill && !bill) throw new Error('Bill not found.');
    const old = purchases.filter(function (x) { return isBill ? x.Bill_ID === key : (x.Purchase_ID === key && !x.Bill_ID); });
    if (!isBill && !old.length) throw new Error('Entry not found.');
    const st = {};
    old.forEach(function (o) {
      if (mats[o.Material_ID]) reversePurchase_(stockState_(mats, st, o.Material_ID), num_(o.Purchase_Qty), num_(o.Unit_Price));
    });
    negativeCheck_(st);
    writeStates_(st);
    deleteRows_('Stock_Purchases', old.map(function (o) { return o._row; }));
    if (bill) deleteRows_('Purchase_Bills', [bill._row]);
    recalcCosts_();
    return getBootstrap();
  });
}

function updateMaterial(id, name, unit) {
  name = String(name || '').trim();
  if (!name) throw new Error('Material name is required.');
  return withLock_(function () {
    const all = read_('Raw_Materials'), m = all.find(function (x) { return x.Material_ID === id; });
    if (!m) throw new Error('Material not found.');
    if (all.some(function (x) { return x.Material_ID !== id && String(x.Material_Name).toLowerCase() === name.toLowerCase(); })) throw new Error('Another material with this name already exists.');
    const u = findUnit_(getUnits_(), unit || m.Unit);
    if (!u) throw new Error('Please select a unit from the list.');
    if (up_(u.Unit_Name) !== up_(m.Unit)) {
      const used = read_('Stock_Purchases').some(function (x) { return x.Material_ID === id; }) ||
                   read_('Recipes').some(function (x) { return x.Material_ID === id; }) || num_(m.Current_Stock) !== 0;
      if (used) throw new Error('Unit cannot be changed because this material already has stock, purchases or recipes. You can only rename it.');
      setCell_('Raw_Materials', m._row, 'Unit', u.Unit_Name);
    }
    setCell_('Raw_Materials', m._row, 'Material_Name', name);
    return getBootstrap();
  });
}

function deleteMaterial(id) {
  return withLock_(function () {
    const m = read_('Raw_Materials').find(function (x) { return x.Material_ID === id; });
    if (!m) throw new Error('Material not found.');
    const rec = read_('Recipes').filter(function (x) { return x.Material_ID === id; });
    if (rec.length) throw new Error('Cannot delete "' + m.Material_Name + '": used in recipe of ' + rec[0].Menu_Item_Name + (rec.length > 1 ? ' and ' + (rec.length - 1) + ' more item(s).' : '.'));
    if (read_('Stock_Purchases').some(function (x) { return x.Material_ID === id; }))
      throw new Error('Cannot delete "' + m.Material_Name + '": it has stock-in entries. Delete those bills first.');
    deleteRows_('Raw_Materials', [m._row]);
    return getBootstrap();
  });
}

function recalcCosts_() {
  const mats = keyBy_(read_('Raw_Materials'), 'Material_ID');
  const rec = read_('Recipes'), menu = read_('Menu_Items');
  const costMap = {};
  menu.forEach(function (m) {
    let c = 0;
    rec.forEach(function (r) {
      if (r.Menu_Item_ID === m.Item_ID && mats[r.Material_ID]) c += num_(r.Qty_Required) * num_(mats[r.Material_ID].Avg_Cost);
    });
    costMap[m.Item_ID] = r4_(c);
    if (num_(m.Recipe_Cost) !== costMap[m.Item_ID]) setCell_('Menu_Items', m._row, 'Recipe_Cost', costMap[m.Item_ID]);
  });
  const di = read_('Deal_Items');
  read_('Deals').forEach(function (d) {
    let c = 0;
    di.forEach(function (x) { if (x.Deal_ID === d.Deal_ID) c += num_(costMap[x.Item_ID]) * num_(x.Quantity); });
    c = r4_(c);
    if (num_(d.Total_Cost) !== c) setCell_('Deals', d._row, 'Total_Cost', c);
  });
}

/* ============================ MENU / DEALS ================================= */
function saveMenuItem(p) {
  const name = String(p.name || '').trim();
  const price = num_(p.price);
  if (!name || price <= 0) throw new Error('Item name and a selling price > 0 are required.');
  const merged = {};
  (p.recipe || []).forEach(function (r) { if (r.materialId && num_(r.qty) > 0) merged[r.materialId] = (merged[r.materialId] || 0) + num_(r.qty); });
  if (!Object.keys(merged).length) throw new Error('Add at least one recipe ingredient.');
  return withLock_(function () {
    if (read_('Menu_Items').some(function (m) { return String(m.Item_Name).toLowerCase() === name.toLowerCase(); }))
      throw new Error('A menu item with this name already exists.');
    const mats = keyBy_(read_('Raw_Materials'), 'Material_ID');
    const id = genId_('ITM');
    Object.keys(merged).forEach(function (mid) {
      if (!mats[mid]) throw new Error('Unknown material in recipe.');
    });
    Object.keys(merged).forEach(function (mid) {
      append_('Recipes', { Recipe_ID: genId_('RCP'), Menu_Item_ID: id, Menu_Item_Name: name, Material_ID: mid, Qty_Required: merged[mid] });
    });
    append_('Menu_Items', { Item_ID: id, Item_Name: name, Category: String(p.category || 'General').trim(), Selling_Price: price, Recipe_Cost: 0 });
    recalcCosts_();
    return getBootstrap();
  });
}

function saveDeal(p) {
  const name = String(p.name || '').trim();
  const price = num_(p.price);
  if (!name || price <= 0) throw new Error('Deal name and a selling price > 0 are required.');
  const merged = {};
  (p.items || []).forEach(function (i) { if (i.itemId && num_(i.qty) > 0) merged[i.itemId] = (merged[i.itemId] || 0) + num_(i.qty); });
  if (!Object.keys(merged).length) throw new Error('Add at least one item to the deal.');
  return withLock_(function () {
    const menu = keyBy_(read_('Menu_Items'), 'Item_ID');
    let cost = 0;
    Object.keys(merged).forEach(function (id) {
      if (!menu[id]) throw new Error('Unknown menu item in deal.');
      cost += num_(menu[id].Recipe_Cost) * merged[id];
    });
    const dealId = genId_('DL');
    append_('Deals', { Deal_ID: dealId, Deal_Number: nextNumber_('Deals', 'Deal_Number', 'DEAL', 1001), Deal_Name: name, Total_Cost: r4_(cost), Selling_Price: price });
    Object.keys(merged).forEach(function (id) { append_('Deal_Items', { Deal_ID: dealId, Item_ID: id, Quantity: merged[id] }); });
    return getBootstrap();
  });
}

/* ======================= STOCK CHECK (no negative stock) =================== */
// lines: [{type:'Item'|'Deal', id, qty}]  ->  { materialId: qtyNeeded }
function addUsage_(map, type, id, qty, recipes, dealItems) {
  function item(itemId, mult) {
    recipes.forEach(function (r) {
      if (r.Menu_Item_ID === itemId) map[r.Material_ID] = (map[r.Material_ID] || 0) + num_(r.Qty_Required) * mult;
    });
  }
  if (type === 'Deal') {
    dealItems.forEach(function (x) { if (x.Deal_ID === id) item(x.Item_ID, qty * num_(x.Quantity)); });
  } else item(id, qty);
}
function usageOfLines_(lines, recipes, dealItems) {
  const use = {};
  lines.forEach(function (l) { addUsage_(use, l.type === 'Deal' ? 'Deal' : 'Item', l.id, num_(l.qty), recipes, dealItems); });
  return use;
}
function pendingReserved_(recipes, dealItems) {
  const pend = {};
  read_('Orders').forEach(function (o) { if (o.Status === 'Pending') pend[o.Order_ID] = true; });
  const res = {};
  read_('Order_Details').forEach(function (d) {
    if (pend[d.Order_ID]) addUsage_(res, d.Type, d.Item_or_Deal_ID, num_(d.Qty), recipes, dealItems);
  });
  return res;
}
function shortages_(use, reserved) {
  const mats = keyBy_(read_('Raw_Materials'), 'Material_ID'), out = [];
  Object.keys(use).forEach(function (mid) {
    const m = mats[mid];
    if (!m) return;
    const have = r4_(num_(m.Current_Stock) - ((reserved && reserved[mid]) || 0));
    const need = r4_(use[mid]);
    if (need > have + 0.00001) out.push({ name: m.Material_Name, unit: m.Unit, need: need, have: have });
  });
  return out;
}
function stockMessage_(list, withPending) {
  const rows = list.map(function (s) {
    return '• ' + s.name + ': need ' + s.need + ' ' + s.unit + ', available ' + (s.have < 0 ? 0 : s.have) + ' ' + s.unit;
  }).join('\n');
  return 'Stock is not enough, so this order cannot be processed:\n' + rows +
    '\nPehle Inventory / Stock In mein stock add karein, phir dobara try karein.' +
    (withPending ? '\n(Pending orders ka stock bhi hisab mein hai.)' : '');
}

/* ================================== ORDERS ================================= */
function createOrder(p) {
  const taker = String(p.taker || '').trim();
  if (!taker) throw new Error('Order taker name is required.');
  if (!p.lines || !p.lines.length) throw new Error('Cart is empty.');
  return withLock_(function () {
    const menu = keyBy_(read_('Menu_Items'), 'Item_ID'), deals = keyBy_(read_('Deals'), 'Deal_ID');
    const orderId = genId_('ORD'), details = [];
    let total = 0;
    p.lines.forEach(function (l) {
      const qty = num_(l.qty);
      const src = l.type === 'Deal' ? deals[l.id] : menu[l.id];
      if (!src || qty <= 0) throw new Error('Invalid line in order.');
      const price = num_(src.Selling_Price), sub = r2_(price * qty);
      total += sub;
      details.push({ Detail_ID: genId_('DTL'), Order_ID: orderId, Item_or_Deal_ID: l.id, Type: l.type === 'Deal' ? 'Deal' : 'Item', Qty: qty, Price: price, Subtotal: sub });
    });
    // ---- stock check (current stock minus what other pending orders already need) ----
    const recipes = read_('Recipes'), dealItems = read_('Deal_Items');
    const use = usageOfLines_(p.lines, recipes, dealItems);
    const short = shortages_(use, pendingReserved_(recipes, dealItems));
    if (short.length) throw new Error(stockMessage_(short, true));

    const orderNumber = nextNumber_('Orders', 'Order_Number', 'ORD', 1001);
    append_('Orders', { Order_ID: orderId, Order_Number: orderNumber, Date: now_(), Total_Amount: r2_(total), Status: 'Pending', Order_Taker: taker, Cashier: '' });
    details.forEach(function (d) { append_('Order_Details', d); });
    return { orderNumber: orderNumber, bootstrap: getBootstrap() };
  });
}

function lineName_(type, id, menu, deals) {
  if (type === 'Deal') return deals[id] ? deals[id].Deal_Number + ' ' + deals[id].Deal_Name : '(deleted deal)';
  return menu[id] ? menu[id].Item_Name : '(deleted item)';
}
function buildOrder_(o, details, menu, deals) {
  o.lines = details.filter(function (d) { return d.Order_ID === o.Order_ID; }).map(function (d) {
    return { name: lineName_(d.Type, d.Item_or_Deal_ID, menu, deals), qty: num_(d.Qty), price: num_(d.Price), subtotal: num_(d.Subtotal) };
  });
  return o;
}
function getPendingOrders() {
  const menu = keyBy_(read_('Menu_Items'), 'Item_ID'), deals = keyBy_(read_('Deals'), 'Deal_ID'), det = read_('Order_Details');
  return read_('Orders').filter(function (o) { return o.Status === 'Pending'; })
    .map(function (o) { return buildOrder_(o, det, menu, deals); });
}
function cancelOrder(orderId) {
  return withLock_(function () {
    const o = keyBy_(read_('Orders'), 'Order_ID')[orderId];
    if (!o || o.Status !== 'Pending') throw new Error('Only pending orders can be cancelled.');
    setCell_('Orders', o._row, 'Status', 'Cancelled');
    return getBootstrap();
  });
}

function confirmPayment(orderId, cashier) {
  cashier = String(cashier || '').trim();
  if (!cashier) throw new Error('Cashier name is required.');
  return withLock_(function () {
    const order = keyBy_(read_('Orders'), 'Order_ID')[orderId];
    if (!order) throw new Error('Order not found.');
    if (order.Status !== 'Pending') throw new Error('Order is already ' + order.Status + '.');
    const details = read_('Order_Details').filter(function (d) { return d.Order_ID === orderId; });
    const recipes = read_('Recipes'), dealItems = read_('Deal_Items');
    const use = usageOfLines_(details.map(function (d) { return { type: d.Type, id: d.Item_or_Deal_ID, qty: d.Qty }; }), recipes, dealItems);

    // ---- final stock check against REAL stock: nothing is changed if anything is short ----
    const short = shortages_(use, null);
    if (short.length) throw new Error(stockMessage_(short, false));

    const mats = keyBy_(read_('Raw_Materials'), 'Material_ID');
    Object.keys(use).forEach(function (mid) {
      const m = mats[mid];
      if (!m) return;
      const newStock = r4_(num_(m.Current_Stock) - use[mid]);
      setCell_('Raw_Materials', m._row, 'Current_Stock', newStock);
      setCell_('Raw_Materials', m._row, 'Total_Value', r2_(newStock * num_(m.Avg_Cost)));
    });
    setCell_('Orders', order._row, 'Status', 'Paid');
    setCell_('Orders', order._row, 'Cashier', cashier);
    order.Status = 'Paid'; order.Cashier = cashier;
    const receipt = buildOrder_(order, details, keyBy_(read_('Menu_Items'), 'Item_ID'), keyBy_(read_('Deals'), 'Deal_ID'));
    return { receipt: receipt, warnings: [], bootstrap: getBootstrap() };
  });
}

/* ================================ DASHBOARD ================================ */
function getDashboard(start, end) {
  if (!start || !end) throw new Error('Select a start and end date.');
  if (start > end) throw new Error('Start date must be before end date.');
  const from = start + ' 00:00:00', to = end + ' 23:59:59';
  const orders = read_('Orders');
  const allOrders = orders.filter(function (o) { return o.Date >= from && o.Date <= to; });
  const paidOrders = allOrders.filter(function (o) { return o.Status === 'Paid'; });
  const cancelledOrders = allOrders.filter(function (o) { return o.Status === 'Cancelled'; });
  const pendingOrders = allOrders.filter(function (o) { return o.Status === 'Pending'; });
  const paidIds = {}, paidAfterIds = {};
  paidOrders.forEach(function (o) { paidIds[o.Order_ID] = true; });
  orders.forEach(function (o) { if (o.Status === 'Paid' && o.Date > to) paidAfterIds[o.Order_ID] = true; });
  const menu = keyBy_(read_('Menu_Items'), 'Item_ID'), deals = keyBy_(read_('Deals'), 'Deal_ID');
  const recipes = read_('Recipes'), dealItems = read_('Deal_Items');

  let sales = 0, cogs = 0, units = 0;
  paidOrders.forEach(function (o) { sales += num_(o.Total_Amount); });

  const consumedMap = {}, usedAfterMap = {}, dealSalesMap = {}, itemSalesMap = {};
  read_('Order_Details').forEach(function (d) {
    const q = num_(d.Qty);
    if (paidAfterIds[d.Order_ID]) { addUsage_(usedAfterMap, d.Type, d.Item_or_Deal_ID, q, recipes, dealItems); return; }
    if (!paidIds[d.Order_ID]) return;
    const src = d.Type === 'Deal' ? deals[d.Item_or_Deal_ID] : menu[d.Item_or_Deal_ID];
    cogs += (src ? (d.Type === 'Deal' ? num_(src.Total_Cost) : num_(src.Recipe_Cost)) : 0) * q;
    units += q;
    const sub = num_(d.Subtotal);
    const map = d.Type === 'Deal' ? dealSalesMap : itemSalesMap;
    map[d.Item_or_Deal_ID] = map[d.Item_or_Deal_ID] || { qty: 0, value: 0 };
    map[d.Item_or_Deal_ID].qty += q;
    map[d.Item_or_Deal_ID].value += sub;
    addUsage_(consumedMap, d.Type === 'Deal' ? 'Deal' : 'Item', d.Item_or_Deal_ID, q, recipes, dealItems);
  });
  const dealSales = Object.keys(dealSalesMap).map(function (did) {
    const dObj = deals[did];
    return { name: dObj ? (dObj.Deal_Number + ' ' + dObj.Deal_Name) : 'Unknown Deal', qty: dealSalesMap[did].qty, value: r2_(dealSalesMap[did].value) };
  });
  const itemSales = Object.keys(itemSalesMap).map(function (iid) {
    const iObj = menu[iid];
    return { name: iObj ? iObj.Item_Name : 'Unknown Item', category: iObj ? iObj.Category : 'General', qty: itemSalesMap[iid].qty, value: r2_(itemSalesMap[iid].value) };
  });

  const receivedMap = {}, receivedAfterMap = {};
  read_('Stock_Purchases').forEach(function (p) {
    if (p.Purchase_Date >= from && p.Purchase_Date <= to) receivedMap[p.Material_ID] = (receivedMap[p.Material_ID] || 0) + num_(p.Purchase_Qty);
    else if (p.Purchase_Date > to) receivedAfterMap[p.Material_ID] = (receivedAfterMap[p.Material_ID] || 0) + num_(p.Purchase_Qty);
  });
  const materials = read_('Raw_Materials');
  const stockReport = materials.map(function (m) {
    const received = r4_(receivedMap[m.Material_ID] || 0);
    const used = r4_(consumedMap[m.Material_ID] || 0);
    // stock at END of the selected range = current stock, undo everything that happened after the range
    const closing = r4_(num_(m.Current_Stock) - (receivedAfterMap[m.Material_ID] || 0) + (usedAfterMap[m.Material_ID] || 0));
    const opening = r4_(closing - received + used);
    return { name: m.Material_Name, unit: m.Unit, opening: opening, received: received, used: used, closing: closing };
  });
  const low = materials.filter(function (m) { return num_(m.Current_Stock) <= LOW_STOCK_THRESHOLD; });
  return {
    sales: r2_(sales), cogs: r2_(cogs), profit: r2_(sales - cogs),
    totalOrdersCount: allOrders.length, paidOrdersCount: paidOrders.length,
    cancelledOrdersCount: cancelledOrders.length, pendingOrdersCount: pendingOrders.length,
    units: units, lowStock: low, stockReport: stockReport, dealSales: dealSales, itemSales: itemSales,
    threshold: LOW_STOCK_THRESHOLD
  };
}

