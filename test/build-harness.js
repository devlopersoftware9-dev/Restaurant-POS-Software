/*
 * Builds a single HTML file that runs the whole app in a browser WITHOUT Google:
 * Code.gs runs in the page on top of an in-memory Sheets mock (saved in localStorage).
 *   node test/build-harness.js out.html [vendorDir]
 * vendorDir (optional): local folder with bootstrap + bootstrap-icons, used instead of the CDN.
 */
const fs = require('fs'), path = require('path');
const out = process.argv[2] || path.join(__dirname, 'harness.html');
const vendor = process.argv[3];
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
html = html.replace('<base target="_top">', '<base target="_top">\n' + shim);
fs.writeFileSync(out, html);
console.log('written ' + out);
