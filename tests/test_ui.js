const fs = require('fs');
const { JSDOM, VirtualConsole } = require('jsdom');

const path = require('path');
const ROOT = path.resolve(__dirname, '..');
const BASE_URL = process.env.DBAPP_URL || 'http://127.0.0.1:8000';
const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
const errors = [];
const vc = new VirtualConsole();
vc.on('jsdomError', (e) => errors.push('jsdomError: ' + (e && e.message)));
vc.on('error', (...a) => errors.push('console.error: ' + a.join(' ')));
vc.on('warn', () => {});

const dom = new JSDOM(html, {
  runScripts: 'dangerously',
  pretendToBeVisual: true,
  url: BASE_URL + '/',
  virtualConsole: vc,
});
const { window } = dom;
const document = window.document;
const $ = (s) => document.querySelector(s);
const $$ = (s) => [...document.querySelectorAll(s)];

window.HTMLElement.prototype.scrollIntoView = function () {};
window.HTMLElement.prototype.focus = function () {};

const results = [];
const check = (name, cond, detail) => results.push({ name, ok: !!cond, detail: cond ? '' : String(detail ?? '') });
const S = () => window.eval('state');
const E = (code) => window.eval(code);
const click = (el) => el.dispatchEvent(new window.MouseEvent('click', { bubbles: true, cancelable: true }));
const clickAction = (action, sel = '') => {
  const el = document.querySelector(`[data-action="${action}"]${sel}`);
  if (!el) throw new Error('missing data-action=' + action + sel);
  click(el);
  return el;
};
const tick = (ms = 10) => new Promise((r) => setTimeout(r, ms));

// Mock network: POST returns a canned payload; other requests fail loudly.
let lastRequest = null;
window.fetch = async (url, opts) => {
  lastRequest = { url, opts };
  const payload = JSON.parse(window.__mockPayload || '{}');
  return {
    ok: payload.__status === undefined || payload.__status < 400,
    status: payload.__status || 200,
    json: async () => {
      if (payload.__raw) return payload.__raw;
      const copy = { ...payload };
      delete copy.__status;
      delete copy.__raw;
      return copy;
    },
  };
};
const setMock = (payload) => { window.__mockPayload = JSON.stringify(payload); };

let downloaded = null;
const origCreate = document.createElement.bind(document);
document.createElement = function (tag, opts) {
  const el = origCreate(tag, opts);
  if (tag === 'a') el.click = function () { downloaded = { name: this.download, href: this.href }; };
  return el;
};
window.URL.createObjectURL = () => 'blob:fake';
window.URL.revokeObjectURL = () => {};

const fileOf = (name, content = 'x', type = '') => {
  const f = new window.File([content], name, { type });
  return f;
};
const upload = async (name, content = 'x', type = '') => {
  const input = document.getElementById('fileInput');
  const file = fileOf(name, content, type);
  Object.defineProperty(input, 'files', { value: [file], configurable: true });
  input.dispatchEvent(new window.Event('change', { bubbles: true }));
  await tick(80);
};

(async () => {
  /* ---------- Home ---------- */
  check('home renders', /Un tableur/.test($('#screen').textContent));
  check('dropzone present', !!$('#dropzone'));
  check('demo card present', /Suivi des ventes/.test($('#screen').textContent));

  /* ---------- Demo ---------- */
  clickAction('demo');
  await tick();
  check('demo opens editor', /Suivi des ventes/.test($('#screen').textContent));
  check('demo rows 16', E('currentSheet().rows.length') === 16, E('currentSheet().rows.length'));
  check('preview table filled', $$('#previewTableBody tr').length === 16, $$('#previewTableBody tr').length);
  check('kpi cards 3', $$('.kpi-card').length === 3, $$('.kpi-card').length);

  /* ---------- Number/money formatting ---------- */
  const moneyKpi = $$('.kpi-value').map((n) => n.textContent);
  check('money KPI formatted', moneyKpi.some((t) => /FCFA/.test(t)), moneyKpi);
  check('money KPI grouped', moneyKpi.some((t) => /\d\s\d{3}/.test(t)), moneyKpi);

  /* ---------- Title editing ---------- */
  const titleInput = $('#appTitleInput');
  titleInput.value = 'Suivi commercial 2026';
  titleInput.dispatchEvent(new window.Event('input', { bubbles: true }));
  check('title syncs', /Suivi commercial 2026/.test($('.gen-brand').textContent), $('.gen-brand').textContent);
  titleInput.value = '   ';
  titleInput.dispatchEvent(new window.Event('input', { bubbles: true }));
  check('blank title falls back in preview', /Ma nouvelle application/.test($('.gen-brand').textContent), $('.gen-brand').textContent);
  titleInput.dispatchEvent(new window.Event('blur', { bubbles: true }));
  check('blank title reset on blur', titleInput.value === 'Ma nouvelle application', titleInput.value);
  check('title persists across tabs', (() => {
    titleInput.value = 'Titre persistant';
    titleInput.dispatchEvent(new window.Event('input', { bubbles: true }));
    clickAction('tab', '[data-tab="structure"]');
    return S().titleOverride === 'Titre persistant';
  })(), S().titleOverride);

  /* ---------- Structure tab ---------- */
  check('structure fields', $$('.field-row').length === 6, $$('.field-row').length);
  check('structure mode note', /détection/i.test($('.detection-card').textContent), $('.detection-card').textContent.slice(0, 200));

  /* ---------- Theme ---------- */
  click($$('.swatch')[1]);
  await tick();
  check('theme applied', S().accent === '#6d75e8', S().accent);
  check('theme visible in preview', (() => { clickAction('tab', '[data-tab="preview"]'); return $('#screen').innerHTML.includes('#6d75e8'); })());

  /* ---------- Mode switch ---------- */
  check('mode switch present', $$('.mode-switch button').length === 2, $$('.mode-switch button').length);
  clickAction('mode', '[data-mode="form"]');
  await tick();
  check('switched to form', !!$('#dynamicForm'), $('#editorContent') && $('#editorContent').textContent.slice(0, 120));
  check('form has 6 fields', $$('.dynamic-form input, .dynamic-form select, .dynamic-form textarea').length === 6,
    $$('.dynamic-form input, .dynamic-form select, .dynamic-form textarea').length);
  clickAction('mode', '[data-mode="dashboard"]');
  await tick();
  check('switched back to dashboard', !!$('.kpi-grid'));

  /* ---------- Search (accent + case insensitive, numeric) ---------- */
  const search = $('#tableSearch');
  search.value = 'kawa';
  search.dispatchEvent(new window.Event('input', { bubbles: true }));
  await tick();
  check('search case-insensitive', $$('#previewTableBody tr').length === 1, $$('#previewTableBody tr').length);
  search.value = 'SOTRA';
  search.dispatchEvent(new window.Event('input', { bubbles: true }));
  await tick();
  check('search uppercase', $$('#previewTableBody tr').length === 1, $$('#previewTableBody tr').length);
  search.value = 'zzzzz';
  search.dispatchEvent(new window.Event('input', { bubbles: true }));
  await tick();
  check('empty search state', $('#previewTableBody').textContent.includes('Aucune ligne'), $('#previewTableBody').textContent.trim());
  search.value = '';
  search.dispatchEvent(new window.Event('input', { bubbles: true }));
  await tick();
  check('search cleared', $$('#previewTableBody tr').length === 16, $$('#previewTableBody tr').length);

  /* ---------- Chart filter ---------- */
  const bar = $('[data-action="chart-filter"]');
  click(bar);
  await tick();
  check('chart filter applied', !!S().filterValue, S().filterValue);
  check('filter select reflects state', $('#categoryFilter') && $('#categoryFilter').value === S().filterValue);
  const filteredCount = Number(S().filterValue ? $$('#previewTableBody tr').length : 0);
  check('filter reduces rows', filteredCount > 0 && filteredCount < 16, filteredCount);
  // toggling same bar clears
  const activeBar = $('.bar-row.selected');
  check('selected bar highlighted', !!activeBar);
  click(activeBar);
  await tick();
  check('toggle bar clears filter', S().filterValue === '', S().filterValue);

  /* ---------- Select filter ---------- */
  const sel = $('#categoryFilter');
  sel.value = sel.options[2].value;
  sel.dispatchEvent(new window.Event('change', { bubbles: true }));
  await tick();
  check('select filter applied', S().filterValue === sel.options[2].value, S().filterValue);
  check('filter survives re-render', $('#categoryFilter') && $('#categoryFilter').value === S().filterValue, $('#categoryFilter') && $('#categoryFilter').value);
  clickAction('clear-filter');
  await tick();
  check('clear filter button', S().filterValue === '' && S().filterKey === '');

  /* ---------- Export ---------- */
  downloaded = null;
  clickAction('export');
  check('csv download triggered', !!downloaded, downloaded);
  check('csv name sane', downloaded && /^[a-z0-9-]+-donnees\.csv$/.test(downloaded.name), downloaded && downloaded.name);

  /* ---------- Modals ---------- */
  clickAction('publish');
  check('publish modal', !!$('.modal') && /aperçu est prêt/.test($('#modalRoot').textContent));
  clickAction('help');
  check('help modal', /Comment DBApp/.test($('#modalRoot').textContent));
  clickAction('close-modal');
  check('help closes', !$('.modal'));
  clickAction('publish');
  click($('.modal h2'));
  check('click inside modal keeps it open', !!$('.modal'));
  click($('.modal-backdrop'));
  check('backdrop click closes', !$('.modal'));
  clickAction('help');
  document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
  check('escape closes modal', !$('.modal'));

  /* ---------- Data tab ---------- */
  clickAction('tab', '[data-tab="data"]');
  await tick();
  check('data table rows', $$('#dataTableBody tr').length === 16, $$('#dataTableBody tr').length);
  check('data table 6 columns', $$('#dataTableBody tr:first-child td').length === 6, $$('#dataTableBody tr:first-child td').length);
  const dataSearch = $('#dataSearch');
  dataSearch.value = 'Abidjan';
  dataSearch.dispatchEvent(new window.Event('input', { bubbles: true }));
  await tick();
  check('data search filters', $$('#dataTableBody tr').length < 16 && $$('#dataTableBody tr').length > 0, $$('#dataTableBody tr').length);
  dataSearch.value = '';
  dataSearch.dispatchEvent(new window.Event('input', { bubbles: true }));

  /* ---------- Upload happy path ---------- */
  setMock({
    fileName: 'clients_2026.xlsx', format: 'XLSX', warnings: ['Ceci est un avertissement de test.'],
    sheets: [
      { name: 'Clients', headers: [{ key: 'c0', label: 'Nom', type: 'text' }, { key: 'c1', label: 'Montant', type: 'number' }, { key: 'c2', label: 'Statut', type: 'category' }],
        rows: [{ c0: 'A', c1: 10, c2: 'ok' }, { c0: 'B', c1: 20, c2: 'ko' }, { c0: 'C', c1: 30, c2: 'ok' }, { c0: 'D', c1: 40, c2: 'ko' }],
        rowCount: 4, mode: 'dashboard', truncated: false, columnsTruncated: false },
      { name: 'Saisie', headers: [{ key: 'c0', label: 'Nom', type: 'text' }, { key: 'c1', label: 'Description', type: 'text' }],
        rows: [{ c0: 'x', c1: 'y' }], rowCount: 1, mode: 'form', truncated: false, columnsTruncated: false },
    ],
  });
  await upload('clients_2026.xlsx');
  check('upload -> editor', /Clients 2026/.test($('#appTitleInput') && $('#appTitleInput').value), $('#appTitleInput') && $('#appTitleInput').value);
  check('upload fileName shown', /clients_2026\.xlsx/.test($('#screen').textContent));
  check('upload warnings shown', /avertissement de test/.test($('#screen').textContent));
  check('sheet select 2 options', $('#sheetSelect').options.length === 2, $('#sheetSelect').options.length);
  check('request sends encoded filename', lastRequest && lastRequest.opts.headers['X-File-Name'] === encodeURIComponent('clients_2026.xlsx'), lastRequest && lastRequest.opts.headers);
  check('request content-type xlsx', lastRequest && /spreadsheetml/.test(lastRequest.opts.headers['Content-Type']));

  /* ---------- Sheet switching keeps title ---------- */
  const ti = $('#appTitleInput');
  ti.value = 'Titre gardé';
  ti.dispatchEvent(new window.Event('input', { bubbles: true }));
  const ss = $('#sheetSelect');
  ss.value = '1';
  ss.dispatchEvent(new window.Event('change', { bubbles: true }));
  await tick();
  check('sheet switch -> form preview', !!$('#dynamicForm'));
  check('title survives sheet switch', S().titleOverride === 'Titre gardé', S().titleOverride);
  check('title input shows kept title', $('#appTitleInput').value === 'Titre gardé', $('#appTitleInput').value);

  /* ---------- Form submission ---------- */
  const form = $('#dynamicForm');
  form.querySelectorAll('input, select, textarea').forEach((el) => {
    el.value = el.tagName === 'SELECT' ? (el.options[1] ? el.options[1].value : '') : 'Valeur test';
  });
  const before = E('currentSheet().rows.length');
  form.dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
  await tick(30);
  check('form adds a row', E('currentSheet().rows.length') === before + 1, E('currentSheet().rows.length'));
  check('form counter increments', /1/.test($('.summary-big') && $('.summary-big').textContent), $('.summary-big') && $('.summary-big').textContent);
  check('form clears after submit', [...$$('#dynamicForm input')].every((i) => i.value === ''), [...$$('#dynamicForm input')].map((i) => i.value));
  check('notification shown', /Réponse ajoutée/.test($('#toast').textContent), $('#toast').textContent);

  /* ---------- Sheet bounds ---------- */
  // Simulate an out-of-range value reaching the handler (invalid DOM value).
  const ss2 = $('#sheetSelect');
  ss2.value = '99';
  check('test precondition: invalid select value', ss2.value === '', ss2.value);
  ss2.dispatchEvent(new window.Event('change', { bubbles: true }));
  await tick();
  check('invalid sheet index falls back to 0', S().sheetIndex === 0, S().sheetIndex);
  check('editor still renders', !!$('#appTitleInput'));

  /* ---------- Empty response -> toast error ---------- */
  setMock({ __status: 200, fileName: 'x.xlsx', format: 'XLSX', sheets: [] });
  await upload('x.xlsx');
  check('empty sheets rejected', /Aucune feuille exploitable/.test($('#toast').textContent), $('#toast').textContent);
  check('editor still on previous data', E('currentSheet()') !== undefined);

  /* ---------- Server error -> message ---------- */
  setMock({ __status: 422, error: 'Fichier corrompu (test).' });
  await upload('broken.xlsx');
  check('server error surfaced', /Fichier corrompu \(test\)/.test($('#toast').textContent), $('#toast').textContent);

  /* ---------- Invalid JSON -> friendly message ---------- */
  setMock({ __status: 500, __raw: null });
  const origFetch = window.fetch;
  window.fetch = async () => ({ ok: false, status: 500, json: async () => { throw new Error('bad json'); } });
  await upload('weird.xlsx');
  check('invalid json handled', /erreur inattendue|illisible/i.test($('#toast').textContent), $('#toast').textContent);
  window.fetch = origFetch;

  /* ---------- Network failure ---------- */
  window.fetch = async () => { throw new TypeError('Failed to fetch'); };
  await upload('offline.xlsx');
  check('network failure message', /Impossible de joindre le serveur/.test($('#toast').textContent), $('#toast').textContent);
  window.fetch = origFetch;
  check('busy overlay hidden after error', $('#busyOverlay').classList.contains('hidden'));

  /* ---------- Validation ---------- */
  window.fetch = origFetch; // restore mock before validation tests
  await E('analyzeFile')(fileOf('virus.exe'));
  check('bad extension rejected', /xlsx ou .csv/i.test($('#toast').textContent), $('#toast').textContent);
  const bigFile = fileOf('big.csv'); Object.defineProperty(bigFile, 'size', { value: 13 * 1024 * 1024 });
  await E('analyzeFile')(bigFile);
  check('oversize rejected', /12 Mo/.test($('#toast').textContent), $('#toast').textContent);
  const emptyFile = fileOf('empty.csv', '');
  Object.defineProperty(emptyFile, 'size', { value: 0 });
  await E('analyzeFile')(emptyFile);
  check('empty file rejected', /vide/.test($('#toast').textContent), $('#toast').textContent);

  /* ---------- Stats with blanks and numeric strings ---------- */
  E(`state.sheets = [{
    name:'T', mode:'dashboard', truncated:false,
    headers:[{key:'c0',label:'Nom',type:'text'},{key:'c1',label:'Montant',type:'number'},{key:'c2',label:'Statut',type:'category'}],
    rows:[{c0:'a',c1:5,c2:'ok'},{c0:'b',c1:'',c2:'ok'},{c0:'c',c1:7,c2:'ko'},{c0:'d',c1:'15',c2:'ok'},{c0:'e',c1:null,c2:''}]
  }]; state.sheetIndex=0; state.tab='preview'; state.viewModeReset=1;`);
  E('renderEditor()');
  const stats = E('getStats(currentSheet())');
  check('stats skips blanks', stats.values.length === 3, JSON.stringify(stats.values));
  check('stats parses numeric strings', stats.sum === 27, stats.sum);
  check('stats avg correct', stats.average === 9, stats.average);
  check('blank category grouped', /Non renseigné/.test($('.bar-list').textContent), $('.bar-list').textContent);

  /* ---------- Insight dates sorted ---------- */
  E(`state.sheets = [{ name:'D', mode:'dashboard', truncated:false,
    headers:[{key:'c0',label:'Date',type:'date'},{key:'c1',label:'Montant',type:'number'},{key:'c2',label:'Statut',type:'category'}],
    rows:[{c0:'2026-11-25',c1:10,c2:'ok'},{c0:'2026-11-03',c1:20,c2:'ok'},{c0:'2026-11-17',c1:30,c2:'ko'}]
  }]; state.sheetIndex=0; state.tab='preview';`);
  E('renderEditor()');
  check('date range chronological', /03\/11\/2026 — 25\/11\/2026/.test($('.insight-list').textContent), $('.insight-list').textContent);

  /* ---------- Date insight with FR format ---------- */
  E(`state.sheets = [{ name:'D2', mode:'dashboard', truncated:false,
    headers:[{key:'c0',label:'Date',type:'date'},{key:'c1',label:'Montant',type:'number'}],
    rows:[{c0:'25/11/2026',c1:10},{c0:'03/11/2026',c1:20},{c0:'17/11/2026',c1:30}]
  }]; state.sheetIndex=0; state.tab='preview';`);
  E('renderEditor()');
  check('FR dates chronological', /03\/11\/2026 — 25\/11\/2026/.test($('.insight-list').textContent), $('.insight-list').textContent);

  /* ---------- Empty sheet (no rows) ---------- */
  E(`state.sheets = [{ name:'Vide', mode:'form', truncated:false,
    headers:[{key:'c0',label:'Nom',type:'text'},{key:'c1',label:'Montant',type:'number'}], rows:[], rowCount:0
  }]; state.sheetIndex=0; state.tab='preview';`);
  E('renderEditor()');
  check('empty form renders', !!$('#dynamicForm'), $('#editorContent') && $('#editorContent').textContent.slice(0, 120));
  clickAction('tab', '[data-tab="structure"]');
  check('structure with zero rows', $$('.field-row').length === 2, $$('.field-row').length);
  clickAction('tab', '[data-tab="data"]');
  check('data tab zero rows', /Aucune ligne/.test($('#dataTableBody').textContent), $('#dataTableBody').textContent.trim());

  /* ---------- HTML escaping / XSS ---------- */
  E(`state.sheets = [{ name:'<img src=x onerror=alert(1)>', mode:'dashboard', truncated:false,
    headers:[{key:'c0',label:'<script>bad()</script>',type:'text'},{key:'c1',label:'Montant"x',type:'number'}],
    rows:[{c0:'<b>bold</b>',c1:1},{c0:'"><svg/onload=1>',c1:2},{c0:'ok',c1:3}]
  }]; state.sheetIndex=0; state.tab='preview'; state.fileName='esc.xlsx'; state.isDemo=false;`);
  E('renderEditor()');
  check('no injected img in table', $$('#previewTableBody img').length === 0, $$('#previewTableBody img').length);
  check('no injected script', $$('#editorContent script').length === 0, $$('script').length);
  check('escaped label rendered literally', $('#previewTableBody').textContent.includes('<b>bold</b>'), $('#previewTableBody').textContent.slice(0, 80));
  clickAction('tab', '[data-tab="structure"]');
  check('no script in structure', $$('#editorContent script').length === 0);
  clickAction('tab', '[data-tab="data"]');
  check('no script in data', $$('#editorContent script').length === 0);

  /* ---------- 18-column data tab notice ---------- */
  E(`state.sheets = [{ name:'Large', mode:'form', truncated:false,
    headers: Array.from({length:25},(_,i)=>({key:'c'+i,label:'Col '+i,type:'text'})),
    rows:[Object.fromEntries(Array.from({length:25},(_,i)=>['c'+i,'v'+i]))], rowCount:1
  }]; state.sheetIndex=0; state.tab='data';`);
  E('renderEditor()');
  check('data tab caps columns at 18', $$('#dataTableBody tr:first-child td').length === 18, $$('#dataTableBody tr:first-child td').length);
  check('data tab warns about columns', /18 premières colonnes/.test($('.data-warning').textContent), $('.data-warning') && $('.data-warning').textContent);

  /* ---------- Table row cap message ---------- */
  E(`state.sheets = [{ name:'Many', mode:'dashboard', truncated:false,
    headers:[{key:'c0',label:'Nom',type:'text'},{key:'c1',label:'Montant',type:'number'},{key:'c2',label:'Statut',type:'category'}],
    rows: Array.from({length:150},(_,i)=>({c0:'n'+i,c1:i,c2:i%2?'ok':'ko'})), rowCount:150
  }]; state.sheetIndex=0; state.tab='preview';`);
  E('renderEditor()');
  const bodyRows = $$('#previewTableBody tr');
  check('table capped at 80 + notice', bodyRows.length === 81, bodyRows.length);
  check('cap notice visible', /Affichage limité/.test($('#previewTableBody').textContent), $('#previewTableBody').textContent.slice(-120));

  /* ---------- Sidebar / mobile ---------- */
  clickAction('menu');
  check('mobile menu opens', document.body.classList.contains('sidebar-open'));
  click(document.body);
  check('outside click closes menu', !document.body.classList.contains('sidebar-open'));
  clickAction('home');
  await tick();
  check('home from sidebar', !!$('#dropzone'));
  clickAction('demo');
  check('demo from sidebar again', /Suivi des ventes/.test($('#screen').textContent));

  /* ---------- Cross-sheet stale filter ---------- */
  E(`state.sheets = [
    { name:'A', mode:'dashboard', truncated:false,
      headers:[{key:'c0',label:'Nom',type:'text'},{key:'c1',label:'Statut',type:'category'}],
      rows:[{c0:'a1',c1:'ok'},{c0:'a2',c1:'ko'},{c0:'a3',c1:'ok'}], rowCount:3 },
    { name:'B', mode:'dashboard', truncated:false,
      headers:[{key:'x0',label:'Ville',type:'text'},{key:'x1',label:'Total',type:'number'}],
      rows:[{x0:'Abidjan',x1:1},{x0:'Bouaké',x1:2},{x0:'Daloa',x1:3}], rowCount:3 }
  ]; state.sheetIndex=0; state.tab='preview'; state.search='';`);
  E('renderEditor()');
  click($('[data-action="chart-filter"]'));
  check('filter set on sheet A', S().filterValue !== '', S().filterValue);
  const selectB = $('#sheetSelect');
  selectB.value = '1';
  selectB.dispatchEvent(new window.Event('change', { bubbles: true }));
  await tick();
  check('stale filter ignored on sheet B', $$('#previewTableBody tr').length === 3, $$('#previewTableBody tr').length);
  const bSearch = $('#tableSearch');
  bSearch.value = 'Abid';
  bSearch.dispatchEvent(new window.Event('input', { bubbles: true }));
  await tick();
  check('search works with stale filter', $$('#previewTableBody tr').length === 1, $$('#previewTableBody tr').length);
  check('count mentions search', /recherche/.test($('#rowCountText').textContent), $('#rowCountText').textContent);

  /* ---------- Reset on new upload clears filter ---------- */
  setMock({ fileName:'n.xlsx', format:'XLSX', warnings:[], sheets:[{ name:'N', headers:[{key:'c0',label:'N',type:'text'}], rows:[{c0:'1'},{c0:'2'},{c0:'3'}], rowCount:3, mode:'dashboard', truncated:false }] });
  await upload('n.xlsx');
  check('new upload resets filter', S().filterKey === '' && S().filterValue === '' && S().search === '', [S().filterKey, S().filterValue, S().search]);
  check('new upload resets sheet index', S().sheetIndex === 0, S().sheetIndex);

  /* ---------- Nav chrome ---------- */
  clickAction('home');
  await tick();
  check('badge keeps app count on home', /^1$/.test($('.nav-badge').textContent), $('.nav-badge').textContent);
  clickAction('demo');
  await tick();
  check('badge shows 1 with app', $('.nav-badge').textContent === '1', $('.nav-badge').textContent);
  check('demo nav active', $('.nav-item[data-action="demo"]').classList.contains('active'));
  check('home nav inactive in demo', !$('.nav-item[data-action="home"]').classList.contains('active'));
  clickAction('home');
  await tick();
  check('home nav active again', $('.nav-item[data-action="home"]').classList.contains('active'));
  check('document title on home', /Vos fichiers deviennent des applications/.test(document.title), document.title);

  /* ---------- Form label association ---------- */
  clickAction('demo');
  clickAction('mode', '[data-mode="form"]');
  await tick();
  const labels = $$('.dynamic-form label');
  check('form labels wrap controls', labels.length === 6 && labels.every(l => l.querySelector('input, select, textarea')), labels.length);
  check('no dangling for= attributes', $$('.dynamic-form label[for]').length === 0);

  /* ---------- Date formatting in table ---------- */
  clickAction('mode', '[data-mode="dashboard"]');
  await tick();
  const firstDate = $$('#previewTableBody tr')[0].querySelector('td').textContent;
  check('ISO dates displayed as fr dates', /^\d{2}\/\d{2}\/\d{4}$/.test(firstDate), firstDate);

  /* ---------- Export uses visible filtered rows ---------- */
  const csvSearch = $('#tableSearch');
  csvSearch.value = 'Abidjan';
  csvSearch.dispatchEvent(new window.Event('input', { bubbles: true }));
  downloaded = null;
  clickAction('export');
  check('export triggers with filter', !!downloaded);
  csvSearch.value = '';
  csvSearch.dispatchEvent(new window.Event('input', { bubbles: true }));

  /* ---------- Report ---------- */
  console.log('=== ERRORS ===');
  console.log(errors.join('\n') || '(none)');
  console.log('\n=== RESULTS ===');
  let failed = 0;
  for (const r of results) {
    if (!r.ok) failed++;
    console.log((r.ok ? 'PASS' : 'FAIL') + ' - ' + r.name + (r.ok ? '' : ' :: ' + r.detail));
  }
  console.log(`\n${results.length - failed}/${results.length} passed`);
  process.exit(failed || errors.length ? 1 : 0);
})().catch((e) => { console.error('HARNESS FAIL', e); process.exit(2); });
