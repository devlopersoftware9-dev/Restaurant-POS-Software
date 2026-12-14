/*
 * Builds a single HTML file that runs the whole app in a browser WITHOUT Google:
 * Code.gs runs in the page on top of an in-memory Sheets mock (saved in localStorage).
 *   node test/build-harness.js out.html [vendorDir|-] [--demo]
 * vendorDir (optional): local folder with bootstrap + bootstrap-icons, used instead of the CDN ("-" = CDN).
 * --demo: on first open, fills the mock with the recipe library, a vendor and stock, and shows the demo login.
 */
const fs = require('fs'), path = require('path');
const out = process.argv[2] || path.join(__dirname, 'harness.html');
const vendor = process.argv[3] && process.argv[3] !== '-' ? process.argv[3] : '';
const demo = process.argv.includes('--demo');
let html = fs.readFileSync(path.join(__dirname, '..', 'Index.html'), 'utf8');
const mock = fs.readFileSync(path.join(__dirname, 'gas-mock.js'), 'utf8');
const code = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
if (vendor) {
  html = html.replace('https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css', vendor + '/bootstrap/dist/css/bootstrap.min.css')
    .replace('https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js', vendor + '/bootstrap/dist/js/bootstrap.bundle.min.js')
    .replace('https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css', vendor + '/bootstrap-icons/font/bootstrap-icons.min.css');
}
const shim = `<script>window.MOCK_STORAGE_KEY = 'rpos_mock_db';</script>
<script>${mock}</script>
<script>window.BACKEND = (function () {\n${code}\n;return { api: api, login: login, logout: logout, setup: setup };})();
(function () {
  function runner(s, f) {
    const r = { withSuccessHandler: fn => runner(fn, f), withFailureHandler: fn => runner(s, fn) };
    ['api', 'login', 'logout'].forEach(name => r[name] = function () {
      const args = JSON.parse(JSON.stringify(Array.from(arguments)));
      setTimeout(() => { try { const res = BACKEND[name].apply(null, args); s && s(res === undefined ? null : JSON.parse(JSON.stringify(res))); } catch (e) { f && f(e); } }, 40);
    });
    return r;
  }
  window.google = { script: { get run() { return runner(null, null); } } };
})();</script>`;
const seed = `<script>(function () {
  try { if (localStorage.getItem('rpos_mock_db')) return; } catch (e) { return; }
  const A = BACKEND;
  A.setup();
  const t = A.login('admin', 'admin123').token;
  A.api(t, 'saveSettings', { Opening_Cash: '150000', Opening_Bank: '50000' });
  const lib = A.api(t, 'getLibrary', {});
  const b = A.api(t, 'importLibrary', { items: lib.items.map(i => i.name), deals: lib.deals.map(d => d.name) }).boot;
  const v = A.api(t, 'saveVendor', { name: 'City Wholesale', phone: '0300-0000000', opening: 15000 }).id;
  const d = new Date(), today = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  const lines = b.materials.map(m => m.unit === 'GRM' ? { materialId: m.id, qty: 20, unit: 'KG', amount: 20 * 600 }
    : m.unit === 'ML' ? { materialId: m.id, qty: 20, unit: 'L', amount: 20 * 450 } : { materialId: m.id, qty: 200, unit: 'PCS', amount: 200 * 25 });
  A.api(t, 'saveBill', { vendorId: v, billNo: 'DEMO-1', date: today, lines: lines, paidNow: 100000, payMethod: 'Cash' });
  A.api(t, 'saveUser', { username: 'cashier', name: 'Demo Cashier', password: '1234', role: 'Cashier', userBranch: b.branchId });
  A.logout(t);
})();</script>`;
const note = '<div class="alert alert-warning small py-2 mt-3 mb-0">Demo: login <b>admin / admin123</b> or cashier <b>cashier / 1234</b>. Is demo ka data sirf is browser mein save hota hai.</div>';
html = html.replace('<base target="_top">', '<base target="_top">\n' + shim + (demo ? seed : ''));
if (demo) html = html.replace('<button id="lb" class="btn btn-brand btn-lg w-100" onclick="doLogin()">Login</button>', '<button id="lb" class="btn btn-brand btn-lg w-100" onclick="doLogin()">Login</button>' + note)
  .replace('<title>Restaurant POS</title>', '<title>Restaurant POS demo</title>\n<meta name="claude:search" content="Restaurant point of sale and inventory demo. Take orders on a touch-friendly POS, collect payment as cashier, buy raw material stock, edit recipes that deduct stock, and see vendor ledgers and profit reports. Dark sidebar with orange accents, works on phone and desktop.">');
fs.writeFileSync(out, html);
console.log('written ' + out);
