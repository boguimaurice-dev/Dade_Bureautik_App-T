// End-to-end: real files -> real server -> real UI (jsdom fetch against 127.0.0.1:8000)
const fs = require('fs');
const { JSDOM, VirtualConsole } = require('jsdom');

const path = require('path');
const ROOT = path.resolve(__dirname, '..');
const BASE_URL = process.env.DBAPP_URL || 'http://127.0.0.1:8000';
const FIXTURES = path.join(__dirname, 'fixtures');
const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
const errors = [];
const vc = new VirtualConsole();
vc.on('jsdomError', (e) => errors.push('jsdomError: ' + (e && e.message)));
vc.on('error', (...a) => errors.push('console.error: ' + a.join(' ')));
vc.on('warn', () => {});

const dom = new JSDOM(html, { runScripts: 'dangerously', pretendToBeVisual: true, url: BASE_URL + '/', virtualConsole: vc });
const { window } = dom;
const document = window.document;
const $ = (s) => document.querySelector(s);
const $$ = (s) => [...document.querySelectorAll(s)];
window.HTMLElement.prototype.scrollIntoView = function () {};
window.HTMLElement.prototype.focus = function () {};

// Real fetch bound to Node's global fetch, with JSDOM-compatible File bodies.
window.fetch = (url, opts) => {
  const options = { ...opts };
  if (options.body && options.body.__path) {
    options.body = fs.readFileSync(options.body.__path);
  }
  return global.fetch(new URL(url, BASE_URL + '/'), options);
};

const results = [];
const check = (name, cond, detail) => results.push({ name, ok: !!cond, detail: cond ? '' : String(detail ?? '') });
const S = () => window.eval('state');
const E = (c) => window.eval(c);
const tick = (ms = 40) => new Promise((r) => setTimeout(r, ms));
window.URL.createObjectURL = () => 'blob:x';
window.URL.revokeObjectURL = () => {};

async function uploadPath(path, name) {
  const buf = fs.readFileSync(path);
  const file = new window.File([buf], name);
  Object.defineProperty(file, 'size', { value: buf.length });
  file.__path = path;
  const input = document.getElementById('fileInput');
  Object.defineProperty(input, 'files', { value: [file], configurable: true });
  input.dispatchEvent(new window.Event('change', { bubbles: true }));
  await tick(300);
}

(async () => {
  await uploadPath(path.join(FIXTURES, 'ventes.xlsx'), 'ventes.xlsx');
  check('e2e xlsx opens editor', !!$('#appTitleInput'), $('#screen').textContent.slice(0, 150));
  check('e2e xlsx title', $('#appTitleInput').value === 'Ventes', $('#appTitleInput') && $('#appTitleInput').value);
  check('e2e xlsx 2 sheets', $('#sheetSelect').options.length === 2, $('#sheetSelect') && $('#sheetSelect').options.length);
  check('e2e xlsx 30 rows', E('currentSheet().rowCount') === 30, E('currentSheet().rowCount'));
  check('e2e xlsx money kpi', /FCFA/.test($('.kpi-grid').textContent), $('.kpi-grid') && $('.kpi-grid').textContent);
  check('e2e xlsx chart bars', $$('.bar-row').length >= 2, $$('.bar-row').length);
  check('e2e xlsx table rows', $$('#previewTableBody tr').length > 0);

  await uploadPath(path.join(FIXTURES, 'semicolon.csv'), 'ventes_semaine.csv');
  check('e2e csv opens', !!$('#appTitleInput'));
  check('e2e csv title cleaned', $('#appTitleInput').value === 'Ventes semaine', $('#appTitleInput').value);
  check('e2e csv 3 rows', E('currentSheet().rowCount') === 3, E('currentSheet().rowCount'));
  check('e2e csv numeric type', E("currentSheet().headers.find(h=>h.label==='Montant').type") === 'number', E('currentSheet().headers'));
  check('e2e csv decimale value', E('currentSheet().rows[0].c2') === 1200.5, E('currentSheet().rows[0].c2'));

  await uploadPath(path.join(FIXTURES, 'form.xlsx'), 'saisie_contacts.xlsx');
  check('e2e form fixture opens', !!$('#dynamicForm'), $('#editorContent') && $('#editorContent').textContent.slice(0, 120));
  check('e2e form title', $('#appTitleInput').value === 'Saisie contacts', $('#appTitleInput').value);

  await uploadPath(path.join(FIXTURES, 'empty.xlsx'), 'vide.xlsx');
  check('e2e empty xlsx error toast', /Aucun tableau exploitable/.test($('#toast').textContent), $('#toast').textContent);
  check('e2e editor survived', !!$('#appTitleInput'));

  await uploadPath(path.join(FIXTURES, 'offset.xlsx'), 'decale.xlsx');
  check('e2e offset headers', E("currentSheet().headers.map(h=>h.label).join('|')") === 'Colonne 1|Produit|Qté', E('currentSheet().headers.map(h=>h.label)'));

  await uploadPath(path.join(FIXTURES, 'factures.csv'), 'factures_octobre.csv');
  check('e2e factures title', $('#appTitleInput').value === 'Factures octobre', $('#appTitleInput').value);
  check('e2e factures 6 rows', E('currentSheet().rowCount') === 6, E('currentSheet().rowCount'));
  check('e2e factures 8 cols', E('currentSheet().headers.length') === 8, E('currentSheet().headers.length'));
  check('e2e phone kept text', E("currentSheet().rows[0].c3") === '0102030405', E('currentSheet().rows[0].c3'));
  check('e2e amount numeric', E("currentSheet().rows[0].c5") === 1250000, E('currentSheet().rows[0].c5'));
  check('e2e money KPI total', /5[\s\u00a0\u202f]125[\s\u00a0\u202f]000 FCFA/.test($('.kpi-grid').textContent), $('.kpi-grid').textContent);
  check('e2e city bars', $$('.bar-row').length >= 2, $$('.bar-row').length);
  check('e2e preview caps at 6 columns', $$('#previewTableBody tr:first-child td').length === 6, $$('#previewTableBody tr:first-child td').length);
  check('e2e no title row leak', !/Rapport des factures/.test($('#previewTableBody').textContent), $('#previewTableBody').textContent.slice(0,100));
  console.log('=== ERRORS ===');
  console.log(errors.join('\n') || '(none)');
  console.log('\n=== E2E RESULTS ===');
  let failed = 0;
  for (const r of results) {
    if (!r.ok) failed++;
    console.log((r.ok ? 'PASS' : 'FAIL') + ' - ' + r.name + (r.ok ? '' : ' :: ' + r.detail));
  }
  console.log(`\n${results.length - failed}/${results.length} passed`);
  process.exit(failed || errors.length ? 1 : 0);
})().catch((e) => { console.error('E2E HARNESS FAIL', e); process.exit(2); });
