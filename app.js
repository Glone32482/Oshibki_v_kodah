/* Інтерфейс: завантаження файлу, показ результатів, історія запусків, звіти. Логіка перевірок — у rules.js. */
'use strict';

var BASE_URL = 'https://apis-data.com/products/product/';
var HISTORY_KEY = 'dqc-codes:history:v1';   // короткі підсумки останніх запусків
var LAST_KEYS = 'dqc-codes:last-items:v2';  // відкриті проблеми після останнього запуску (для порівняння та «відкритих з минулих експортів»)
var PAGE = 100;

var state = { base: null, wb: null, fileName: '', sheet: '', data: [], cols: null, result: null, delta: null, prevItems: null, prevInfo: null, carried: [], shown: {}, open: {} };

var dz = document.getElementById('dz');
dz.addEventListener('dragover', function (e) { e.preventDefault(); dz.classList.add('drag'); });
dz.addEventListener('dragleave', function () { dz.classList.remove('drag'); });
dz.addEventListener('drop', function (e) { e.preventDefault(); dz.classList.remove('drag'); if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]); });
document.getElementById('fi').addEventListener('change', function (e) { if (e.target.files[0]) handleFile(e.target.files[0]); });
document.getElementById('q').addEventListener('input', function () { state.shown = {}; renderSections(); renderCarried(); });
document.getElementById('opt-cross').addEventListener('change', function () { if (state.data.length) runAnalysis(); });
document.getElementById('sheet-sel').addEventListener('change', function (e) { loadSheet(e.target.value); });

function storeGet(key) { try { return JSON.parse(localStorage.getItem(key)); } catch (e) { return null; } }
function storeSet(key, val) { try { localStorage.setItem(key, JSON.stringify(val)); return true; } catch (e) { return false; } }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function productUrl(id) { return BASE_URL + DQC.cleanId(id); }

// ── читання файлу ──
function handleFile(file) {
  var reader = new FileReader();
  reader.onload = function (e) {
    try {
      state.wb = XLSX.read(e.target.result, { type: 'array' });
      state.fileName = file.name;
      state.base = loadBase();
      var best = null, bestScore = -1, options = [];
      state.wb.SheetNames.forEach(function (name) {
        var t = tableFromSheet(state.wb.Sheets[name]);
        var s = t ? DQC.score(t.cols) : 0;
        if (s >= 3) options.push(name);
        if (s > bestScore) { bestScore = s; best = name; }
      });
      if (!best || bestScore < 2) throw new Error('Не знайдено колонок з кодами (Штрих-код, Коди Морион тощо) в жодному аркуші.');
      var sel = document.getElementById('sheet-sel');
      sel.classList.toggle('hidden', options.length < 2);
      sel.innerHTML = options.map(function (n) { return '<option value="' + esc(n) + '">Аркуш: ' + esc(n) + '</option>'; }).join('');
      sel.value = best;
      loadSheet(best);
    } catch (ex) { alert('Помилка читання файлу: ' + ex.message); }
  };
  reader.readAsArrayBuffer(file);
}

// Шукаємо рядок заголовків серед перших 10 рядків (у файлі можуть бути шапки/порожні рядки зверху)
function tableFromSheet(ws) {
  var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  var bestIdx = -1, bestScore = 0, bestCols = null;
  for (var i = 0; i < Math.min(rows.length, 10); i++) {
    var headers = rows[i].map(function (h) { return String(h).trim(); });
    var cols = DQC.mapColumns(headers);
    var s = DQC.score(cols);
    if (s > bestScore) { bestScore = s; bestIdx = i; bestCols = cols; }
  }
  if (bestIdx < 0) return null;
  var headers2 = rows[bestIdx].map(function (h) { return String(h).trim(); });
  var data = rows.slice(bestIdx + 1).map(function (row) {
    var o = {}; headers2.forEach(function (h, i) { if (h && o[h] === undefined) o[h] = String(row[i] == null ? '' : row[i]).trim(); }); return o;
  }).filter(function (r) { return Object.keys(r).some(function (k) { return r[k]; }); });
  return { data: data, cols: DQC.mapColumns(headers2) };
}

function loadSheet(name) {
  var t = tableFromSheet(state.wb.Sheets[name]);
  state.sheet = name; state.data = t.data; state.cols = t.cols;
  runAnalysis();
}

// Що було в попередньому запуску: читаємо один раз при завантаженні файлу, до того як перезапишемо
function loadBase() {
  var hist = storeGet(HISTORY_KEY) || [];
  var out = {};
  [true, false].forEach(function (cross) {
    out[cross ? 'x' : 'n'] = { items: storeGet(LAST_KEYS + ':' + (cross ? 'x' : 'n')), info: hist.filter(function (h) { return h.cross === cross; }).slice(-1)[0] || null };
  });
  return out;
}

// ── аналіз ──
function runAnalysis() {
  var cross = document.getElementById('opt-cross').checked;
  state.result = DQC.analyze(state.data, state.cols, { crossProduct: cross });
  var items = [];
  Object.keys(state.result.groups).forEach(function (k) {
    state.result.groups[k].forEach(function (it) { items.push({ key: it.key, id: it.id, rule: it.rule, bad: it.bad, detail: it.detail, fix: it.fix }); });
  });
  var curIds = {};
  state.result.rows.forEach(function (r) { curIds[r.id] = 1; });
  var base = state.base[cross ? 'x' : 'n'];
  state.prevItems = base.items;
  state.prevInfo = base.info;
  state.delta = state.prevItems ? DQC.diffItems(state.prevItems, items, curIds) : null;
  state.carried = state.delta ? state.delta.carried : [];
  state.isNew = {};
  if (state.prevItems) { var p = {}; state.prevItems.forEach(function (i) { p[i.key] = 1; }); items.forEach(function (i) { state.isNew[i.key] = !p[i.key]; }); }
  saveRun(cross, items.concat(state.carried));
  state.shown = {};
  render();
}

function saveRun(cross, stored) {
  var r = state.result;
  var hist = (storeGet(HISTORY_KEY) || []).filter(function (h) { return !(h.file === state.fileName && h.total === r.total && h.issues === r.issueCount && h.cross === cross && h.ts && Date.now() - h.ts < 60000); });
  hist.push({ ts: Date.now(), file: state.fileName, sheet: state.sheet, total: r.total, errors: r.withErrors, issues: r.issueCount, cross: cross });
  storeSet(HISTORY_KEY, hist.slice(-10));
  storeSet(LAST_KEYS + ':' + (cross ? 'x' : 'n'), stored);
}

// ── відображення ──
function render() {
  var r = state.result;
  document.getElementById('file-info').textContent = 'Файл: ' + state.fileName + (state.wb.SheetNames.length > 1 ? ' · аркуш: ' + state.sheet : '') + ' · рядків: ' + r.total;
  document.getElementById('s-total').textContent = r.total;
  document.getElementById('s-ok').textContent = r.total - r.withErrors;
  document.getElementById('s-errors').textContent = r.withErrors;
  document.getElementById('s-issues').textContent = r.issueCount;
  renderDelta();
  renderHistory();
  renderSections();
  renderCarried();
  document.getElementById('results').classList.remove('hidden');
  dz.classList.add('hidden');
  document.getElementById('opts').classList.add('hidden');
}

function fmtDate(ts) { var d = new Date(ts); return d.toLocaleDateString('uk-UA') + ' ' + d.toLocaleTimeString('uk-UA', { hour: '2-digit', minute: '2-digit' }); }

function renderDelta() {
  var el = document.getElementById('delta');
  if (!state.delta || !state.prevInfo) { el.classList.add('hidden'); return; }
  var carried = state.carried.length;
  var d = state.delta;
  var trend = d.fixed > d.added ? 'good' : d.fixed < d.added ? 'bad' : 'neutral';
  el.classList.remove('hidden');
  el.innerHTML = 'Порівняно з попереднім запуском (' + fmtDate(state.prevInfo.ts) + ', ' + esc(state.prevInfo.file) + '): ' +
    '<b class="good">виправлено ' + d.fixed + '</b> · <b class="bad">нових ' + d.added + '</b> · <b class="' + trend + '">залишилось ' + d.remaining + '</b>' +
    (carried ? ' · <b class="neutral">ще відкрито з минулих експортів: ' + carried + '</b>' : '') +
    '<div class="small">Виправленими вважаємо помилки товарів, які є в цьому файлі й уже без проблеми. Товари, яких у файлі немає (експорт за датою модифікації), лишаються відкритими. <button class="link" onclick="clearHistory()">Скинути історію</button></div>';
}

function renderHistory() {
  var hist = (storeGet(HISTORY_KEY) || []).slice(-5).reverse();
  document.getElementById('history').innerHTML = hist.length > 1
    ? 'Останні запуски: ' + hist.map(function (h) { return fmtDate(h.ts) + ': ' + h.issues + ' проблем у ' + h.errors + ' товарах'; }).join(' · ')
    : '';
}

function clearHistory() {
  try { Object.keys(localStorage).filter(function (k) { return k.indexOf('dqc-codes:') === 0; }).forEach(function (k) { localStorage.removeItem(k); }); } catch (e) {}
  state.prevItems = null; state.prevInfo = null; state.delta = null; state.carried = []; state.isNew = {};
  renderDelta(); renderHistory(); renderSections(); renderCarried();
}

function matchQuery(it, q) { return !q || String(it.id).toLowerCase().indexOf(q) !== -1 || it.bad.some(function (b) { return String(b).toLowerCase().indexOf(q) !== -1; }); }

function renderSections() {
  var q = document.getElementById('q').value.trim().toLowerCase();
  var sec = document.getElementById('err-sections');
  sec.innerHTML = '';
  DQC.RULES.forEach(function (rule) {
    var all = state.result.groups[rule.key];
    var items = all.filter(function (it) { return matchQuery(it, q); });
    var open = state.open[rule.key] !== undefined ? state.open[rule.key] : items.length > 0;
    var shown = state.shown[rule.key] || PAGE;
    var div = document.createElement('div');
    div.className = 'section';
    div.innerHTML =
      '<div class="section-head" onclick="toggleSec(\'' + rule.key + '\')">' +
        '<span>' + rule.icon + '</span>' + esc(rule.label) +
        '<span class="tag ' + (rule.auto ? 'auto' : 'manual') + '">' + (rule.auto ? 'є автовиправлення' : 'потрібне рішення') + '</span>' +
        '<span class="badge ' + (all.length ? 'danger' : 'ok') + '">' + (all.length ? (q ? items.length + ' з ' + all.length : all.length + ' шт.') : 'OK') + '</span>' +
        '<span class="chevron ' + (open ? 'open' : '') + '">▼</span></div>' +
      '<div class="' + (open ? '' : 'hidden') + '">' +
        '<div class="section-desc">' + rule.desc + '</div>' +
        (items.length ? '<div class="section-tools"><button onclick="copyIds(\'' + rule.key + '\')">Копіювати ID (' + uniqIds(items).length + ')</button></div>' : '') +
        (items.length ? buildTable(items.slice(0, shown), rule) + (items.length > shown ? '<button class="more" onclick="showMore(\'' + rule.key + '\')">Показати ще (залишилось ' + (items.length - shown) + ')</button>' : '')
                      : '<div class="empty-state">' + (all.length ? 'Нічого не знайдено за запитом' : 'Помилок не знайдено ✓') + '</div>') +
      '</div>';
    sec.appendChild(div);
  });
}

function renderCarried() {
  var el = document.getElementById('carried');
  if (!state.carried.length) { el.innerHTML = ''; return; }
  var q = document.getElementById('q').value.trim().toLowerCase();
  var items = state.carried.filter(function (it) { return matchQuery(it, q); });
  var open = state.open.__carried !== undefined ? state.open.__carried : false;
  el.innerHTML = '<div class="section"><div class="section-head" onclick="toggleCarried()"><span>📌</span>Відкриті з минулих експортів' +
    '<span class="badge danger">' + state.carried.length + ' шт.</span><span class="chevron ' + (open ? 'open' : '') + '">▼</span></div>' +
    '<div class="' + (open ? '' : 'hidden') + '"><div class="section-desc">Ці помилки знайдено в попередніх перевірках, а самих товарів у цьому файлі немає (їх не змінювали після минулої перевірки), тому вони досі вважаються невиправленими. Коли товар зміниться й потрапить в новий експорт, помилка зникне зі списку або підтвердиться.</div>' +
    (items.length ? '<table><colgroup><col style="width:100px"><col style="width:160px"><col></colgroup><tr><th>ID товару</th><th>Проблемне значення</th><th>Проблема</th></tr>' +
      items.slice(0, 300).map(function (it) { return '<tr><td><a class="id-link" href="' + productUrl(it.id) + '" target="_blank" rel="noopener">' + esc(it.id) + ' ↗</a></td><td>' +
        it.bad.map(function (b) { return '<span class="pill">' + esc(b) + '</span>'; }).join('') + '</td><td>' + esc(DQC.RULE[it.rule] ? DQC.RULE[it.rule].label : it.rule) + '<div class="detail">' + esc(it.detail || '') + '</div></td></tr>'; }).join('') +
      '</table>' + (items.length > 300 ? '<div class="empty-state">Показано 300 з ' + items.length + ', повний список у звіті</div>' : '') : '<div class="empty-state">Нічого не знайдено за запитом</div>') +
    '</div></div>';
}
function toggleCarried() { state.open.__carried = !state.open.__carried; renderCarried(); }

function uniqIds(items) { var s = {}; items.forEach(function (i) { s[i.id] = 1; }); return Object.keys(s); }
function toggleSec(key) {
  var q = document.getElementById('q').value.trim().toLowerCase();
  var cur = state.open[key] !== undefined ? state.open[key] : state.result.groups[key].filter(function (it) { return matchQuery(it, q); }).length > 0;
  state.open[key] = !cur; renderSections();
}
function showMore(key) { state.shown[key] = (state.shown[key] || PAGE) + PAGE; renderSections(); }
function copyIds(key) {
  var q = document.getElementById('q').value.trim().toLowerCase();
  var ids = uniqIds(state.result.groups[key].filter(function (it) { return matchQuery(it, q); })).join('\n');
  var done = function () { alert('Скопійовано ID: ' + ids.split('\n').length); };
  if (navigator.clipboard) navigator.clipboard.writeText(ids).then(done, function () { window.prompt('Скопіюйте ID:', ids); });
  else window.prompt('Скопіюйте ID:', ids);
}

function buildTable(items, rule) {
  return '<table><colgroup><col style="width:100px"><col style="width:160px"><col><col style="width:80px"></colgroup>' +
    '<tr><th>ID товару</th><th>Проблемне значення</th><th>Що зробити / деталі</th><th>Статус</th></tr>' +
    items.map(function (it) {
      var st = state.prevItems ? '<span class="tag ' + (state.isNew[it.key] ? 'new' : 'old') + '">' + (state.isNew[it.key] ? 'нова' : 'була раніше') + '</span>' : '';
      return '<tr><td><a class="id-link" href="' + productUrl(it.id) + '" target="_blank" rel="noopener">' + esc(it.id) + ' ↗</a></td>' +
        '<td>' + it.bad.map(function (b) { return '<span class="pill">' + esc(b) + '</span>'; }).join('') + '</td>' +
        '<td>' + (it.fix ? '<div class="fix">✓ ' + esc(it.fix) + '</div>' : '<div class="fix manual">⚠ Потрібне рішення вручну</div>') + '<div class="detail">' + esc(it.detail || '') + '</div></td>' +
        '<td>' + st + '</td></tr>';
    }).join('') + '</table>';
}

// ── звіти ──
function stamp() { var d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }

function downloadFixes() {
  var rows = [['ID товару', 'Посилання', 'Поле', 'Було', 'Стало']];
  var manual = [['ID товару', 'Посилання', 'Проблема', 'Проблемне значення', 'Деталі']];
  state.result.rows.forEach(function (r) {
    r.changes.forEach(function (c) { rows.push([r.id, { f: 'HYPERLINK("' + productUrl(r.id) + '","Відкрити товар")' }, c.field, c.before, c.after]); });
    r.issues.filter(function (i) { return !i.auto; }).forEach(function (i) {
      manual.push([r.id, { f: 'HYPERLINK("' + productUrl(r.id) + '","Відкрити товар")' }, DQC.RULE[i.rule].label, i.bad.join(', '), i.detail]);
    });
  });
  if (rows.length === 1 && manual.length === 1) { alert('Немає що виправляти'); return; }
  var wb = XLSX.utils.book_new();
  var ws1 = XLSX.utils.aoa_to_sheet(rows); ws1['!cols'] = [{ wch: 12 }, { wch: 18 }, { wch: 22 }, { wch: 50 }, { wch: 50 }];
  XLSX.utils.book_append_sheet(wb, ws1, 'Виправлення (авто)');
  var ws2 = XLSX.utils.aoa_to_sheet(manual); ws2['!cols'] = [{ wch: 12 }, { wch: 18 }, { wch: 46 }, { wch: 28 }, { wch: 70 }];
  XLSX.utils.book_append_sheet(wb, ws2, 'Потрібне рішення');
  XLSX.writeFile(wb, 'codes_fixes_' + stamp() + '.xlsx');
}

function downloadReport() {
  var r = state.result, carriedSheet = null;
  if (!r.issueCount) { alert('Помилок не знайдено!'); return; }
  var head = ['ID товару', 'Посилання', 'Тип помилки', 'Опис', 'Проблемні значення', 'Що зробити'];
  if (state.prevItems) head.push('Статус');
  var data = [head];
  r.rows.forEach(function (row) {
    row.issues.forEach(function (i) {
      var line = [row.id, { f: 'HYPERLINK("' + productUrl(row.id) + '","Відкрити товар")' }, DQC.RULE[i.rule].label, i.detail, i.bad.join(', '), i.fix || 'Потрібне рішення вручну'];
      if (state.prevItems) line.push(state.isNew[i.key] ? 'нова' : 'була раніше');
      data.push(line);
    });
  });
  var summary = [['Файл', state.fileName], ['Аркуш', state.sheet], ['Дата', stamp()], ['Всього товарів', r.total], ['З помилками', r.withErrors], ['Проблем знайдено', r.issueCount], []];
  if (state.delta) summary.push(['Порівняно з попереднім запуском', fmtDate(state.prevInfo.ts)], ['Виправлено', state.delta.fixed], ['Нових', state.delta.added], ['Залишилось', state.delta.remaining], ['Ще відкрито з минулих експортів', state.carried.length], []);
  summary.push(['Тип помилки', 'Кількість']);
  DQC.RULES.forEach(function (rule) { summary.push([rule.label, r.groups[rule.key].length]); });
  var wb = XLSX.utils.book_new();
  var ws0 = XLSX.utils.aoa_to_sheet(summary); ws0['!cols'] = [{ wch: 50 }, { wch: 40 }];
  XLSX.utils.book_append_sheet(wb, ws0, 'Підсумок');
  if (state.carried.length) {
    var cd = [['ID товару', 'Посилання', 'Тип помилки', 'Проблемні значення', 'Деталі']];
    state.carried.forEach(function (i) { cd.push([i.id, { f: 'HYPERLINK("' + productUrl(i.id) + '","Відкрити товар")' }, DQC.RULE[i.rule] ? DQC.RULE[i.rule].label : i.rule, i.bad.join(', '), i.detail]); });
    var wsc = XLSX.utils.aoa_to_sheet(cd); wsc['!cols'] = [{ wch: 12 }, { wch: 18 }, { wch: 46 }, { wch: 30 }, { wch: 60 }];
    carriedSheet = wsc;
  }
  var ws = XLSX.utils.aoa_to_sheet(data); ws['!cols'] = [{ wch: 12 }, { wch: 18 }, { wch: 46 }, { wch: 60 }, { wch: 30 }, { wch: 50 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, ws, 'Помилки');
  if (carriedSheet) XLSX.utils.book_append_sheet(wb, carriedSheet, 'Відкриті з минулих');
  XLSX.writeFile(wb, 'errors_report_' + stamp() + '.xlsx');
}

function resetTool() {
  state = { base: null, wb: null, fileName: '', sheet: '', data: [], cols: null, result: null, delta: null, prevItems: null, prevInfo: null, carried: [], shown: {}, open: {} };
  document.getElementById('results').classList.add('hidden');
  dz.classList.remove('hidden');
  document.getElementById('opts').classList.remove('hidden');
  document.getElementById('fi').value = '';
  document.getElementById('q').value = '';
}
