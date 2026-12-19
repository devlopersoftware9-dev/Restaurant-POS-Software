/* ---------------------------------------------------------------------------
 * Web runtime overrides. tools/build-web.js puts this right after Code.gs, so these
 * functions replace the Google Sheets ones: data now lives in the RPOS store (Firebase).
 * ------------------------------------------------------------------------- */
function ss_() { return null; }
function sheet_(name) { if (!RPOS.has(name)) throw new Error('Table "' + name + '" is missing.'); return name; }
function tz_() { return 'Local'; }
function headers_(name) { return RPOS.headers(name); }
function read_(name) { return RPOS.read(name); }
function append_(name, objs) { if (objs && objs.length) RPOS.append(name, objs); }
function update_(name, row, changes) { RPOS.update(name, row, changes); }
function deleteRows_(name, rows) { if (rows && rows.length) RPOS.del(name, rows); }
function withLock_(fn) { C_ = {}; return fn(); }
function ensureSetup_() { RPOS.schema(SCHEMA); }

// creates the default settings, units, first branch and the first Admin
function setup(adminUser, adminPass) {
  RPOS.schema(SCHEMA);
  C_ = {};
  const have = {};
  read_('Settings').forEach(function (r) { have[r.Key] = true; });
  const add = [];
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { if (!have[k]) add.push({ Key: k, Value: DEFAULT_SETTINGS[k] }); });
  if (add.length) append_('Settings', add);
  if (!read_('Units').length) {
    append_('Units', DEFAULT_UNITS.map(function (u) { return { Unit_ID: genId_('UNT'), Unit_Name: u[0], Base_Unit: u[1], Factor: u[2] }; }));
  }
  if (!read_('Branches').length) {
    append_('Branches', [{ Branch_ID: genId_('BR'), Branch_Code: 'MAIN', Branch_Name: 'Main Branch', Address: '', Phone: '', Active: 'Yes', Next_Order_No: 1001 }]);
  }
  if (!read_('Users').length) {
    append_('Users', [{ User_ID: genId_('USR'), Username: adminUser || 'admin', Full_Name: 'Administrator', Password_Hash: hash_(adminPass || 'admin123'),
      Role: 'Admin', Branch_ID: '', Active: 'Yes', Created_At: now_() }]);
  }
  return true;
}

// Cloud login: Firebase has already checked the password, so only the user record is checked here.
function webLogin(username, password) {
  C_ = {};
  const name = low_(username);
  const u = read_('Users').find(function (x) { return low_(x.Username) === name; });
  if (!u) throw new Error('This login has no user record. Please contact the admin.');
  if (!yes_(u.Active)) throw new Error('This user is inactive. Please contact the admin.');
  if (str_(password) && str_(u.Password_Hash) !== hash_(str_(password))) update_('Users', u._row, { Password_Hash: hash_(str_(password)) });
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, u.User_ID, SESSION_SECONDS);
  return { token: token, boot: boot_(makeCtx_(u, '')) };
}

// Old v2 import: the page reads the downloaded .xlsx file and sends its sheets here.
ACTIONS.importOld.fn = function (p, ctx) {
  if (!p.workbook) throw new Error('Choose the .xlsx file of the old system first.');
  globalThis.__oldBook = p.workbook;
  try { return importOld_(p, ctx); } finally { globalThis.__oldBook = null; }
};
