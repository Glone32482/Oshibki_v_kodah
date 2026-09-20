/* Інтерфейс: завантаження файлу, показ результатів, історія запусків, звіти. Логіка перевірок — у rules.js. */
'use strict';

var BASE_URL = 'https://apis-data.com/products/product/';
var HISTORY_KEY = 'dqc-codes:history:v1';   // короткі підсумки останніх запусків
var LAST_KEYS = 'dqc-codes:last-items:v2';  // відкриті проблеми після останнього запуску (порівняння + «відкриті з минулих експортів»)
var PAGE = 100;
var EXPORT_FIELDS = ['ID эталонного товара', 'Штрих-код', 'Главный код Мориона', 'Коды Морион', 'Коды Оптима', 'Коды БАДМ', 'Дата модификации'];

var state = null;
function freshState() {
  return { base: null, wb: null, fileName: '', sheet: '', data: [], cols: null, result: null, delta: null, prevItems: null, prevInfo: null,
           carried: [], isNew: {}, changesById: {}, shown: {}, open: {}, filter: 'all' };
}
state = freshState();

var dz = document.getElementById('dz');
function $(id) { return document.getElementById(id); }
dz.addEventListener('dragover', function (e) { e.preventDefault(); dz.classList.add('drag'); });
dz.addEventListener('dragleave', function () { dz.classList.remove('drag'); });
dz.addEventListener('drop', function (e) { e.preventDefault(); dz.classList.remove('drag'); if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]); });
$('fi').addEventListener('change', function (e) { if (e.target.files[0]) handleFile(e.target.files[0]); });
$('q').addEventListener('input', function () { state.shown = {}; renderBody(); });
$('opt-cross').addEventListener('change', function () { if (state.data.length) runAnalysis(); });
$('sheet-sel').addEventListener('change', function (e) { loadSheet(e.target.value); });

function storeGet(key) { try { return JSON.parse(localStorage.getItem(key)); } catch (e) { return null; } }
function storeSet(key, val) { try { localStorage.setItem(key, JSON.stringify(val)); return true; } catch (e) { return false; } }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function productUrl(id) { return BASE_URL + DQC.cleanId(id); }
function fmtDate(ts) { var d = new Date(ts); return d.toLocaleDateString('uk-UA') + ' ' + d.toLocaleTimeString('uk-UA', { hour: '2-digit', minute: '2-digit' }); }
function plural(n, one, few, many) { var m = n % 100, d = n % 10; return (m > 10 && m < 20) ? many : d === 1 ? one : (d >= 2 && d <= 4) ? few : many; }

var toastTimer = null;
function toast(msg) {
  var t = $('toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.classList.add('hidden'); }, 2600);
}
function setStep(n) {
  [1, 2, 3].forEach(function (i) { var el = $('st' + i); el.classList.toggle('on', i === n); el.classList.toggle('done', i < n); });
}

// ── стартовий екран ──
$('fields').innerHTML = EXPORT_FIELDS.map(function (f) { return '<span class="chip-field">' + esc(f) + '</span>'; }).join('');
function copyFields() {
  var text = EXPORT_FIELDS.join('\n');
  if (navigator.clipboard) navigator.clipboard.writeText(text).then(function () { toast('Список полів скопійовано'); }, function () { window.prompt('Скопіюйте список полів:', text); });
  else window.prompt('Скопіюйте список полів:', text);
}
function renderLastRun() {
  var hist = storeGet(HISTORY_KEY) || [], last = hist[hist.length - 1];
  var open = storeGet(LAST_KEYS + ':n') || storeGet(LAST_KEYS + ':x') || [];
  $('last-run').innerHTML = last
    ? 'Остання перевірка: ' + fmtDate(last.ts) + ' (' + esc(last.file) + '). Відкритих помилок з неї: <b>' + open.length + '</b>. Завантажте новий експорт, щоб побачити, що виправлено. <button class="link" onclick="clearHistory()">Скинути історію</button>'
    : '';
}
renderLastRun();

function showError(msg) { var e = $('start-error'); e.innerHTML = msg; e.classList.remove('hidden'); }
function clearError() { $('start-error').classList.add('hidden'); }

// ── читання файлу ──
function handleFile(file) {
  clearError();
  dz.classList.add('loading');
  var reader = new FileReader();
  reader.onerror = function () { dz.classList.remove('loading'); showError('Не вдалося прочитати файл. Спробуйте зберегти його як .xlsx і завантажити ще раз.'); };
  reader.onload = function (e) {
    setTimeout(function () { // даємо браузеру показати «завантаження»
      try {
        state = freshState();
        state.wb = XLSX.read(e.target.result, { type: 'array' });
        state.fileName = file.name;
        state.base = loadBase();
        var best = null, bestScore = -1, options = [], seen = '';
        state.wb.SheetNames.forEach(function (name) {
          var t = tableFromSheet(state.wb.Sheets[name]);
          var s = t ? DQC.score(t.cols) : 0;
          if (s >= 3) options.push(name);
          if (s > bestScore) { bestScore = s; best = name; seen = t ? t.headers.filter(Boolean).slice(0, 12).join(', ') : ''; }
        });
        if (!best || bestScore < 3) {
          showError('<b>Не знайшов потрібні колонки.</b> Мають бути: ' + EXPORT_FIELDS.slice(0, 6).map(esc).join(', ') + '.' +
            (seen ? '<br>У файлі бачу: ' + esc(seen) + '.' : '') + '<br>Перевірте поля експорту в ADH (див. список вище).');
          dz.classList.remove('loading'); $('fi').value = ''; return;
        }
        var sel = $('sheet-sel');
        sel.classList.toggle('hidden', options.length < 2);
        sel.innerHTML = options.map(function (n) { return '<option value="' + esc(n) + '">Аркуш: ' + esc(n) + '</option>'; }).join('');
        sel.value = best;
        loadSheet(best);
      } catch (ex) {
        showError('<b>Помилка читання файлу:</b> ' + esc(ex.message));
        dz.classList.remove('loading'); $('fi').value = '';
      }
    }, 30);
  };
  reader.readAsArrayBuffer(file);
}

// Шукаємо рядок заголовків серед перших 10 рядків (у файлі можуть бути шапки/порожні рядки зверху)
function tableFromSheet(ws) {
  var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  var bestIdx = -1, bestScore = 0;
  for (var i = 0; i < Math.min(rows.length, 10); i++) {
    var s = DQC.score(DQC.mapColumns(rows[i].map(function (h) { return String(h).trim(); })));
    if (s > bestScore) { bestScore = s; bestIdx = i; }
  }
  if (bestIdx < 0) return { data: [], cols: DQC.mapColumns([]), headers: (rows[0] || []).map(String) };
  var headers = rows[bestIdx].map(function (h) { return String(h).trim(); });
  var data = rows.slice(bestIdx + 1).map(function (row) {
    var o = {}; headers.forEach(function (h, i) { if (h && o[h] === undefined) o[h] = String(row[i] == null ? '' : row[i]).trim(); }); return o;
  }).filter(function (r) { return Object.keys(r).some(function (k) { return r[k]; }); });
  return { data: data, cols: DQC.mapColumns(headers), headers: headers };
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
  var cross = $('opt-cross').checked;
  state.result = DQC.analyze(state.data, state.cols, { crossProduct: cross });
  var items = [], curIds = {};
  Object.keys(state.result.groups).forEach(function (k) {
    state.result.groups[k].forEach(function (it) { items.push({ key: it.key, id: it.id, rule: it.rule, bad: it.bad, detail: it.detail, fix: it.fix }); });
  });
  state.changesById = {};
  state.result.rows.forEach(function (r) { curIds[r.id] = 1; if (r.changes.length) state.changesById[r.id] = r.changes; });
  var base = state.base[cross ? 'x' : 'n'];
  state.prevItems = base.items; state.prevInfo = base.info;
  state.delta = state.prevItems ? DQC.diffItems(state.prevItems, items, curIds) : null;
  state.carried = state.delta ? state.delta.carried : [];
  state.isNew = {};
  if (state.prevItems) { var p = {}; state.prevItems.forEach(function (i) { p[i.key] = 1; }); items.forEach(function (i) { state.isNew[i.key] = !p[i.key]; }); }
  saveRun(cross, items.concat(state.carried));
  state.shown = {}; state.open = {}; state.filter = 'all';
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
function autoCount() { var n = 0; DQC.RULES.forEach(function (r) { if (r.auto) state.result.groups[r.key].forEach(function (i) { if (i.fix) n++; }); }); return n; }

function render() {
  var r = state.result;
  $('file-name').textContent = state.fileName;
  $('file-meta').textContent = (state.wb.SheetNames.length > 1 ? 'аркуш «' + state.sheet + '» · ' : '') + r.total + ' ' + plural(r.total, 'товар', 'товари', 'товарів');
  $('s-total').textContent = r.total; $('s-ok').textContent = r.total - r.withErrors;
  $('s-errors').textContent = r.withErrors; $('s-issues').textContent = r.issueCount;
  renderVerdict(); renderDelta(); renderNext(); renderHistory(); renderBody();
  $('start').classList.add('hidden'); $('results').classList.remove('hidden'); $('actionbar').classList.remove('hidden');
  dz.classList.remove('loading');
  setStep(state.result.issueCount ? 2 : 3);
  window.scrollTo(0, 0);
}

function renderVerdict() {
  var r = state.result, el = $('verdict');
  if (!r.issueCount) {
    el.className = 'verdict ok';
    el.innerHTML = '<b>🎉 Помилок не знайдено.</b><div class="sub">Усі ' + r.total + ' ' + plural(r.total, 'товар', 'товари', 'товарів') + ' пройшли перевірки кодів.' + (state.carried.length ? ' Але є ' + state.carried.length + ' відкритих з минулих експортів (нижче).' : '') + '</div>';
    return;
  }
  var a = autoCount(), m = r.issueCount - a;
  el.className = 'verdict warn';
  el.innerHTML = '<b>Знайдено ' + r.issueCount + ' ' + plural(r.issueCount, 'проблему', 'проблеми', 'проблем') + ' у ' + r.withErrors + ' ' + plural(r.withErrors, 'товарі', 'товарах', 'товарах') + '.</b>' +
    '<div class="sub">' + (a ? a + ' можна виправити за готовою підказкою' : '') + (a && m ? ', ' : '') + (m ? m + ' потребують вашого рішення' : '') + '.</div>';
}

function renderDelta() {
  var el = $('delta');
  if (!state.delta || !state.prevInfo) { el.classList.add('hidden'); return; }
  var d = state.delta, carried = state.carried.length;
  var trend = d.fixed > d.added ? 'good' : d.fixed < d.added ? 'bad' : 'neutral';
  el.classList.remove('hidden');
  el.innerHTML = '📈 Порівняно з минулою перевіркою (' + fmtDate(state.prevInfo.ts) + '): ' +
    '<b class="good">виправлено ' + d.fixed + '</b> · <b class="bad">нових ' + d.added + '</b> · <b class="' + trend + '">залишилось ' + d.remaining + '</b>' +
    (carried ? ' · <b class="neutral">ще відкрито з минулих експортів: ' + carried + '</b>' : '') +
    '<div class="small">Виправленими вважаємо помилки товарів, які є в цьому файлі й уже без проблеми. Товари, яких у файлі немає (експорт за датою модифікації), лишаються відкритими. <button class="link" onclick="clearHistory()">Скинути історію</button></div>';
}

function renderNext() {
  var r = state.result, a = autoCount(), m = r.issueCount - a, steps = [];
  if (a) steps.push('<li>Завантажте <b>«Виправлення (Excel)»</b>. Для <b>' + a + '</b> ' + plural(a, 'проблеми', 'проблем', 'проблем') + ' там написано, що було і що має стати. Відкривайте картку кліком по ID й вносьте зміни в адмінці.</li>');
  if (m) steps.push('<li><b>' + m + '</b> ' + plural(m, 'проблема', 'проблеми', 'проблем') + ' з жовтою міткою «потрібне рішення» без однозначної підказки: перегляньте їх нижче або на другому аркуші Excel.</li>');
  if (r.issueCount) steps.push('<li>Після виправлень зробіть новий експорт (фільтр: дата модифікації після сьогоднішньої) і завантажте сюди: побачите, що вдалось виправити.</li>');
  var el = $('next');
  if (!steps.length) { el.classList.add('hidden'); return; }
  el.classList.remove('hidden'); $('next-steps').innerHTML = steps.join('');
}

function renderHistory() {
  var hist = (storeGet(HISTORY_KEY) || []).slice(-5).reverse();
  $('history').innerHTML = hist.length > 1 ? 'Останні перевірки: ' + hist.map(function (h) { return fmtDate(h.ts) + ' — ' + h.issues + ' ' + plural(h.issues, 'проблема', 'проблеми', 'проблем'); }).join(' · ') : '';
}

function clearHistory() {
  try { Object.keys(localStorage).filter(function (k) { return k.indexOf('dqc-codes:') === 0; }).forEach(function (k) { localStorage.removeItem(k); }); } catch (e) {}
  if (state.base) state.base = { x: { items: null, info: null }, n: { items: null, info: null } };
  state.prevItems = null; state.prevInfo = null; state.delta = null; state.carried = []; state.isNew = {};
  renderLastRun();
  if (state.result) { renderDelta(); renderHistory(); renderBody(); renderVerdict(); }
  toast('Історію скинуто');
}

function matchQuery(it, q) { return !q || String(it.id).toLowerCase().indexOf(q) !== -1 || it.bad.some(function (b) { return String(b).toLowerCase().indexOf(q) !== -1; }); }
function passFilter(it) {
  if (state.filter === 'auto') return !!it.fix;
  if (state.filter === 'manual') return !it.fix;
  if (state.filter === 'new') return !!state.isNew[it.key];
  return true;
}

function renderChips() {
  var g = state.result.groups, all = 0, auto = 0, isnew = 0;
  Object.keys(g).forEach(function (k) { g[k].forEach(function (i) { all++; if (i.fix) auto++; if (state.isNew[i.key]) isnew++; }); });
  var chips = [['all', 'Усі', all], ['auto', 'З підказкою виправлення', auto], ['manual', 'Потрібне рішення', all - auto]];
  if (state.prevItems) chips.push(['new', 'Нові', isnew]);
  $('chips').innerHTML = all ? chips.map(function (c) {
    return '<button class="chipbtn ' + (state.filter === c[0] ? 'on' : '') + '" onclick="setFilter(\'' + c[0] + '\')">' + c[1] + ' (' + c[2] + ')</button>';
  }).join('') : '';
}
function setFilter(f) { state.filter = f; state.shown = {}; renderBody(); }

function renderBody() {
  renderChips();
  var q = $('q').value.trim().toLowerCase();
  var sec = $('err-sections'); sec.innerHTML = '';
  var okLabels = [], rendered = 0;
  var rules = DQC.RULES.slice().sort(function (a, b) { return state.result.groups[b.key].length - state.result.groups[a.key].length; });
  rules.forEach(function (rule) {
    var all = state.result.groups[rule.key];
    if (!all.length) { okLabels.push(rule.label); return; }
    var items = all.filter(function (it) { return matchQuery(it, q) && passFilter(it); });
    if (!items.length) return;
    var open = state.open[rule.key] !== undefined ? state.open[rule.key] : rendered < 2;
    rendered++;
    var shown = state.shown[rule.key] || PAGE;
    var div = document.createElement('div');
    div.className = 'section';
    div.innerHTML =
      '<div class="section-head" onclick="toggleSec(\'' + rule.key + '\')">' +
        '<span>' + rule.icon + '</span>' + esc(rule.label) +
        '<span class="tag ' + (rule.auto ? 'auto' : 'manual') + '">' + (rule.auto ? 'є підказка виправлення' : 'потрібне рішення') + '</span>' +
        '<span class="badge danger">' + (items.length !== all.length ? items.length + ' з ' + all.length : all.length + ' шт.') + '</span>' +
        '<span class="chevron ' + (open ? 'open' : '') + '">▼</span></div>' +
      '<div class="' + (open ? '' : 'hidden') + '">' +
        '<div class="section-desc">' + rule.desc + '</div>' +
        '<div class="section-tools"><button onclick="copyIds(\'' + rule.key + '\')" title="Скопіювати ID цих товарів (для тікета чи пошуку в адмінці)">Копіювати ID (' + uniqIds(items).length + ')</button></div>' +
        buildTable(items.slice(0, shown), rule) + (items.length > shown ? '<button class="more" onclick="showMore(\'' + rule.key + '\')">Показати ще (залишилось ' + (items.length - shown) + ')</button>' : '') +
      '</div>';
    sec.appendChild(div);
  });
  if (!rendered && state.result.issueCount) sec.innerHTML = '<div class="empty-state">Нічого не знайдено за цим запитом або фільтром.</div>';
  $('oklist').innerHTML = okLabels.length && !q && state.filter === 'all' ? '<div class="oklist">✓ Без помилок за перевірками: ' + okLabels.map(esc).join(' · ') + '</div>' : '';
  renderCarried();
}

function renderCarried() {
  var el = $('carried');
  if (!state.carried.length) { el.innerHTML = ''; return; }
  var q = $('q').value.trim().toLowerCase();
  var items = state.carried.filter(function (it) { return matchQuery(it, q); });
  var open = !!state.open.__carried;
  el.innerHTML = '<div class="section"><div class="section-head" onclick="toggleCarried()"><span>📌</span>Відкриті з минулих експортів' +
    '<span class="badge danger">' + state.carried.length + ' шт.</span><span class="chevron ' + (open ? 'open' : '') + '">▼</span></div>' +
    '<div class="' + (open ? '' : 'hidden') + '"><div class="section-desc">Ці помилки знайдено в попередніх перевірках, а самих товарів у цьому файлі немає (їх не змінювали після минулої перевірки), тому вони досі вважаються невиправленими. Коли товар змінять і він потрапить у новий експорт, помилка зникне зі списку або підтвердиться.</div>' +
    (items.length ? '<table><colgroup><col style="width:100px"><col style="width:160px"><col></colgroup><tr><th>ID товару</th><th>Проблемне значення</th><th>Проблема</th></tr>' +
      items.slice(0, 300).map(function (it) { return '<tr><td><a class="id-link" href="' + productUrl(it.id) + '" target="_blank" rel="noopener">' + esc(it.id) + ' ↗</a></td><td>' +
        it.bad.map(function (b) { return '<span class="pill">' + esc(b) + '</span>'; }).join('') + '</td><td>' + esc(DQC.RULE[it.rule] ? DQC.RULE[it.rule].label : it.rule) + '<div class="detail">' + esc(it.detail || '') + '</div></td></tr>'; }).join('') +
      '</table>' + (items.length > 300 ? '<div class="empty-state">Показано 300 з ' + items.length + ', повний список у звіті</div>' : '') : '<div class="empty-state">Нічого не знайдено за запитом</div>') +
    '</div></div>';
}
function toggleCarried() { state.open.__carried = !state.open.__carried; renderCarried(); }

function uniqIds(items) { var s = {}; items.forEach(function (i) { s[i.id] = 1; }); return Object.keys(s); }
function toggleSec(key) {
  var el = document.querySelector('[onclick="toggleSec(\'' + key + '\')"]');
  var body = el.nextElementSibling; var willOpen = body.classList.contains('hidden');
  state.open[key] = willOpen; body.classList.toggle('hidden', !willOpen); el.querySelector('.chevron').classList.toggle('open', willOpen);
}
function showMore(key) { state.shown[key] = (state.shown[key] || PAGE) + PAGE; renderBody(); }
function copyIds(key) {
  var q = $('q').value.trim().toLowerCase();
  var ids = uniqIds(state.result.groups[key].filter(function (it) { return matchQuery(it, q) && passFilter(it); })).join('\n');
  var n = ids.split('\n').length;
  if (navigator.clipboard) navigator.clipboard.writeText(ids).then(function () { toast('Скопійовано ID: ' + n); }, function () { window.prompt('Скопіюйте ID:', ids); });
  else window.prompt('Скопіюйте ID:', ids);
}

function beforeAfter(id) {
  var ch = state.changesById[id]; if (!ch) return '';
  return ch.map(function (c) { return '<div class="ba">' + esc(c.field) + ': <s>' + esc(c.before || '(порожньо)') + '</s> → <i>' + esc(c.after || '(порожньо)') + '</i></div>'; }).join('');
}

function buildTable(items, rule) {
  return '<table><colgroup><col style="width:100px"><col style="width:150px"><col><col style="width:78px"></colgroup>' +
    '<tr><th>ID товару</th><th>Проблемне значення</th><th>Що зробити</th><th>Статус</th></tr>' +
    items.map(function (it) {
      var st = state.prevItems ? '<span class="tag ' + (state.isNew[it.key] ? 'new' : 'old') + '" title="' + (state.isNew[it.key] ? 'Не було в минулій перевірці' : 'Уже була в минулій перевірці') + '">' + (state.isNew[it.key] ? 'нова' : 'була раніше') + '</span>' : '';
      return '<tr><td><a class="id-link" href="' + productUrl(it.id) + '" target="_blank" rel="noopener" title="Відкрити картку товару">' + esc(it.id) + ' ↗</a></td>' +
        '<td>' + it.bad.map(function (b) { return '<span class="pill">' + esc(b) + '</span>'; }).join('') + '</td>' +
        '<td>' + (it.fix ? '<div class="fix">✓ ' + esc(it.fix) + '</div>' + beforeAfter(it.id) : '<div class="fix manual">⚠ Потрібне ваше рішення</div>') + '<div class="detail">' + esc(it.detail || '') + '</div></td>' +
        '<td>' + st + '</td></tr>';
    }).join('') + '</table>';
}

// ── звіти ──
function stamp() { var d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
function link(id) { return { f: 'HYPERLINK("' + productUrl(id) + '","Відкрити товар")' }; }

function downloadFixes() {
  var rows = [['ID товару', 'Посилання', 'Поле', 'Було', 'Стало']];
  var manual = [['ID товару', 'Посилання', 'Проблема', 'Проблемне значення', 'Деталі']];
  state.result.rows.forEach(function (r) {
    r.changes.forEach(function (c) { rows.push([r.id, link(r.id), c.field, c.before, c.after]); });
    r.issues.filter(function (i) { return !i.auto; }).forEach(function (i) { manual.push([r.id, link(r.id), DQC.RULE[i.rule].label, i.bad.join(', '), i.detail]); });
  });
  if (rows.length === 1 && manual.length === 1) { toast('Немає що виправляти'); return; }
  var wb = XLSX.utils.book_new();
  var ws1 = XLSX.utils.aoa_to_sheet(rows); ws1['!cols'] = [{ wch: 12 }, { wch: 18 }, { wch: 22 }, { wch: 50 }, { wch: 50 }];
  XLSX.utils.book_append_sheet(wb, ws1, 'Виправлення (авто)');
  var ws2 = XLSX.utils.aoa_to_sheet(manual); ws2['!cols'] = [{ wch: 12 }, { wch: 18 }, { wch: 46 }, { wch: 28 }, { wch: 70 }];
  XLSX.utils.book_append_sheet(wb, ws2, 'Потрібне рішення');
  XLSX.writeFile(wb, 'codes_fixes_' + stamp() + '.xlsx');
  toast('Файл з виправленнями завантажено');
}

function downloadReport() {
  var r = state.result;
  if (!r.issueCount && !state.carried.length) { toast('Помилок не знайдено'); return; }
  var head = ['ID товару', 'Посилання', 'Тип помилки', 'Опис', 'Проблемні значення', 'Що зробити'];
  if (state.prevItems) head.push('Статус');
  var data = [head];
  r.rows.forEach(function (row) {
    row.issues.forEach(function (i) {
      var line = [row.id, link(row.id), DQC.RULE[i.rule].label, i.detail, i.bad.join(', '), i.fix || 'Потрібне рішення вручну'];
      if (state.prevItems) line.push(state.isNew[i.key] ? 'нова' : 'була раніше');
      data.push(line);
    });
  });
  var summary = [['Файл', state.fileName], ['Аркуш', state.sheet], ['Дата', stamp()], ['Всього товарів', r.total], ['З помилками', r.withErrors], ['Проблем знайдено', r.issueCount], []];
  if (state.delta) summary.push(['Порівняно з минулою перевіркою', fmtDate(state.prevInfo.ts)], ['Виправлено', state.delta.fixed], ['Нових', state.delta.added], ['Залишилось', state.delta.remaining], ['Ще відкрито з минулих експортів', state.carried.length], []);
  summary.push(['Тип помилки', 'Кількість']);
  DQC.RULES.forEach(function (rule) { summary.push([rule.label, r.groups[rule.key].length]); });
  var wb = XLSX.utils.book_new();
  var ws0 = XLSX.utils.aoa_to_sheet(summary); ws0['!cols'] = [{ wch: 50 }, { wch: 40 }];
  XLSX.utils.book_append_sheet(wb, ws0, 'Підсумок');
  var ws = XLSX.utils.aoa_to_sheet(data); ws['!cols'] = [{ wch: 12 }, { wch: 18 }, { wch: 46 }, { wch: 60 }, { wch: 30 }, { wch: 50 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, ws, 'Помилки');
  if (state.carried.length) {
    var cd = [['ID товару', 'Посилання', 'Тип помилки', 'Проблемні значення', 'Деталі']];
    state.carried.forEach(function (i) { cd.push([i.id, link(i.id), DQC.RULE[i.rule] ? DQC.RULE[i.rule].label : i.rule, i.bad.join(', '), i.detail]); });
    var wsc = XLSX.utils.aoa_to_sheet(cd); wsc['!cols'] = [{ wch: 12 }, { wch: 18 }, { wch: 46 }, { wch: 30 }, { wch: 60 }];
    XLSX.utils.book_append_sheet(wb, wsc, 'Відкриті з минулих');
  }
  XLSX.writeFile(wb, 'errors_report_' + stamp() + '.xlsx');
  toast('Звіт завантажено');
}

function resetTool() {
  state = freshState();
  $('results').classList.add('hidden'); $('actionbar').classList.add('hidden'); $('start').classList.remove('hidden');
  $('fi').value = ''; $('q').value = ''; clearError(); dz.classList.remove('loading');
  renderLastRun(); setStep(1); window.scrollTo(0, 0);
}
