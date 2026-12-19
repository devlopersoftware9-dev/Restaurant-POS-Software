/*
 * Builds dist/Code.gs: Code.gs + Index.html in ONE file, so installing needs only one paste.
 *   node tools/build-single.js
 */
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
let code = fs.readFileSync(path.join(root, 'Code.gs'), 'utf8');
const html = fs.readFileSync(path.join(root, 'Index.html'), 'utf8');
const from = "HtmlService.createHtmlOutputFromFile('Index')";
if (!code.includes(from)) throw new Error('doGet not found');
code = code.replace(from, 'HtmlService.createHtmlOutput(INDEX_HTML)');
const head = `/**
 * RESTAURANT POS & ERP - single-file version (backend + web page in one file)
 * Paste this whole file into Code.gs of an Apps Script project, run setup() once, then Deploy as Web app.
 * Generated from Code.gs + Index.html by tools/build-single.js. Do not edit the INDEX_HTML string by hand.
 */
`;
const out = head + code + '\n\n/* ============================ WEB PAGE (Index.html) ============================ */\nconst INDEX_HTML = ' + JSON.stringify(html) + ';\n';
fs.mkdirSync(path.join(root, 'dist'), { recursive: true });
fs.writeFileSync(path.join(root, 'dist', 'Code.gs'), out);
console.log('dist/Code.gs written, ' + Math.round(out.length / 1024) + ' KB');
