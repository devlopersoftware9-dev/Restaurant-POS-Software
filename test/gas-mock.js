/* Minimal in-memory mock of the Apps Script services used by Code.gs (for local tests only). */
(function (G) {
  function pad(n) { return String(n).padStart(2, '0'); }
  function Range(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr || 1; this.nc = nc || 1; }
  Range.prototype.getValues = function () {
    const out = [];
    for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) { const R = this.sh.d[this.r - 1 + i]; row.push(R && R[this.c - 1 + j] !== undefined ? R[this.c - 1 + j] : ''); } out.push(row); }
    return out;
  };
  Range.prototype.setValues = function (v) {
    for (let i = 0; i < this.nr; i++) { const k = this.r - 1 + i; while (this.sh.d.length <= k) this.sh.d.push([]); for (let j = 0; j < this.nc; j++) { let x = v[i][j]; if (typeof x === 'string' && x[0] === "'") x = x.slice(1); else if (typeof x === 'string' && x !== '' && !isNaN(Number(x)) && x.trim() === x) x = Number(x); this.sh.d[k][this.c - 1 + j] = x; } }
    this.sh.save(); return this;
  };
  Range.prototype.setValue = function (v) { return this.setValues([[v]]); };
  ['setFontWeight', 'setBackground', 'setFontColor', 'setNumberFormat'].forEach(f => Range.prototype[f] = function () { return this; });
  function Sheet(ss, name) { this.ss = ss; this.name = name; this.d = []; this.max = 1000; }
  Sheet.prototype.save = function () { this.ss.save(); };
  Sheet.prototype.getName = function () { return this.name; };
  Sheet.prototype.getLastRow = function () { for (let i = this.d.length - 1; i >= 0; i--) if (this.d[i] && this.d[i].some(c => c !== '' && c !== undefined)) return i + 1; return 0; };
  Sheet.prototype.getLastColumn = function () { let m = 0; this.d.forEach(r => { if (r) for (let j = r.length - 1; j >= 0; j--) if (r[j] !== '' && r[j] !== undefined) { m = Math.max(m, j + 1); break; } }); return m; };
  Sheet.prototype.getMaxRows = function () { return Math.max(this.max, this.d.length); };
  Sheet.prototype.insertRowsAfter = function (a, n) { this.max += n; };
  Sheet.prototype.getRange = function (r, c, nr, nc) {
    if (r + (nr || 1) - 1 > this.getMaxRows()) throw new Error('Range out of bounds');
    return new Range(this, r, c, nr, nc);
  };
  Sheet.prototype.getDataRange = function () { return new Range(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); };
  Sheet.prototype.deleteRow = function (r) { this.d.splice(r - 1, 1); this.save(); };
  Sheet.prototype.setFrozenRows = function () {};
  function SS(key) {
    this.key = key; this.sheets = [];
    const raw = key && G.localStorage ? G.localStorage.getItem(key) : null;
    if (raw) JSON.parse(raw).forEach(s => { const sh = new Sheet(this, s.name); sh.d = s.d; this.sheets.push(sh); });
  }
  SS.prototype.save = function () { if (this.key && G.localStorage) G.localStorage.setItem(this.key, JSON.stringify(this.sheets.map(s => ({ name: s.name, d: s.d })))); };
  SS.prototype.getSheetByName = function (n) { return this.sheets.find(s => s.name === n) || null; };
  SS.prototype.insertSheet = function (n) { const s = new Sheet(this, n); this.sheets.push(s); this.save(); return s; };
  SS.prototype.getSheets = function () { return this.sheets.slice(); };
  SS.prototype.deleteSheet = function (s) { this.sheets = this.sheets.filter(x => x !== s); this.save(); };
  SS.prototype.getSpreadsheetTimeZone = function () { return 'Local'; };
  const ACTIVE = new SS(G.MOCK_STORAGE_KEY || '');
  G.__mockSS = ACTIVE;
  G.SpreadsheetApp = { getActiveSpreadsheet: () => ACTIVE, openById: () => { throw new Error('not found'); } };
  let clock = null;
  G.__setClock = d => { clock = d; };
  G.Utilities = {
    formatDate: function (d, tz, f) {
      return f.replace('yyyy', d.getFullYear()).replace('MM', pad(d.getMonth() + 1)).replace('dd', pad(d.getDate()))
        .replace('HH', pad(d.getHours())).replace('mm', pad(d.getMinutes())).replace('ss', pad(d.getSeconds()));
    },
    getUuid: function () { return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }); },
    computeDigest: function (alg, s) {           // NOT sha256: deterministic stand-in for tests
      const out = []; let h1 = 2166136261, h2 = 5381;
      for (let i = 0; i < 32; i++) { for (let j = 0; j < s.length; j++) { h1 = Math.imul(h1 ^ s.charCodeAt(j) ^ i, 16777619); h2 = (h2 * 33 + s.charCodeAt(j) + i) | 0; } out.push(((h1 ^ h2) & 0xff) - 128); }
      return out;
    },
    DigestAlgorithm: { SHA_256: 'SHA_256' }, Charset: { UTF_8: 'UTF_8' }
  };
  const cache = {};
  G.CacheService = { getScriptCache: () => ({ get: k => cache[k] || null, put: (k, v) => { cache[k] = v; }, remove: k => { delete cache[k]; } }) };
  G.LockService = { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) };
  const props = {};
  G.PropertiesService = { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) };
})(typeof window !== 'undefined' ? window : globalThis);
