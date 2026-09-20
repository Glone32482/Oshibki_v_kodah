/* Правила перевірки кодів еталонних товарів.
 * Чиста логіка без DOM: працює і в браузері (window.DQC), і в Node (module.exports) — для тестів. */
(function (root) {
  'use strict';

  // Ключові слова назв колонок (нижній регістр, порівнюємо через includes)
  var COLS = {
    id:      ['id эталонного товара', 'id товару', 'id'],
    barcode: ['штрих-код', 'штрихкод', 'barcode', 'штрих'],
    gkm:     ['главный код мориона', 'головний код моріона', 'гкм', 'gkm'],
    morion:  ['коды морион', 'коди моріон', 'morion'],
    optima:  ['коды оптима', 'коди оптима', 'optima'],
    badm:    ['коды бадм', 'коди бадм', 'бадм', 'badm']
  };
  var FIELD_LABEL = { barcode: 'Штрих-код', morion: 'Коди Морион', optima: 'Коди Оптима', badm: 'Коди БАДМ', gkm: 'Главный код Мориона' };

  // Правила. auto=true — інструмент сам пропонує нове значення поля; false — потрібне рішення людини.
  var RULES = [
    { key: 'bc_has_morion', icon: '🔢', auto: true, label: 'Штрих-код містить коди Моріона',
      desc: 'У полі "Штрих-код" знайдено значення з 4–8 цифр, яке схоже на код Моріона (8 цифр з коректною контрольною сумою EAN-8 вважаємо штрих-кодом). Такі коди мають бути тільки в полі "Коди Морион".' },
    { key: 'morion_has_bc', icon: '⚠️', auto: true, label: 'Коди Моріона містять штрих-коди',
      desc: 'У полі "Коди Морион" знайдено значення з 9+ цифр (або 8 цифр з коректною контрольною сумою EAN-8), схоже на штрих-код. Штрих-коди мають бути тільки в полі "Штрих-код".' },
    { key: 'bc_555', icon: '🚫', auto: true, label: 'Штрих-код починається на 555',
      desc: 'Штрих-коди, що починаються на 555, зазвичай помилкові або тестові. Пропонуємо прибрати їх з поля.' },
    { key: 'cross_opt_badm', icon: '🔀', auto: false, label: 'Коди Оптима містять коди БАДМ (або навпаки)',
      desc: 'Одне й те саме значення знайдено одночасно в полях "Коди Оптима" і "Коди БАДМ". Кожен код має бути тільки в одному полі: потрібне рішення, де саме.' },
    { key: 'gkm_without_morion', icon: '🔗', auto: true, label: 'ГКМ заповнено, але "Коди Морион" порожні',
      desc: 'В адмінці неможливо зберегти товар, де Главный код Мориона заповнено, а поле "Коди Морион" порожнє. Пропонуємо додати ГКМ у "Коди Морион".' },
    { key: 'gkm_not_morion', icon: '🔑', auto: true, label: 'ГКМ відсутній у "Коди Морион"',
      desc: 'Главный код Мориона (ГКМ) обов\'язково має бути серед значень поля "Коди Морион". Пропонуємо додати його.' },
    { key: 'gkm_invalid', icon: '❌', auto: false, label: 'ГКМ має невалідне значення',
      desc: 'Главный код Мориона має бути числом від 4 до 8 цифр. Знайдено значення, що не відповідає цьому формату: потрібна перевірка вручну.' },
    { key: 'bc_checksum', icon: '🧮', auto: false, label: 'Штрих-код з невірною контрольною цифрою',
      desc: 'Штрих-код довжиною 8, 12, 13 або 14 цифр не проходить перевірку контрольної цифри (EAN/UPC/GTIN). Ймовірно, друкарська помилка: звірте з упаковкою.' },
    { key: 'bc_bad_format', icon: '🔤', auto: false, label: 'Штрих-код неправильного формату',
      desc: 'У полі "Штрих-код" знайдено значення з літерами/символами або довжиною 9–11 чи 15+ цифр. Допустимі довжини: 8, 12, 13, 14.' },
    { key: 'morion_bad_format', icon: '🔠', auto: false, label: 'Код Моріона неправильного формату',
      desc: 'У полі "Коди Морион" знайдено значення, що не складається з 4–8 цифр (і не схоже на штрих-код).' },
    { key: 'dup_in_field', icon: '♻️', auto: true, label: 'Повтор коду в одному полі',
      desc: 'Одне й те саме значення записано двічі в межах одного поля товару. Пропонуємо залишити один раз.' },
    { key: 'cross_product', icon: '👥', auto: false, label: 'Той самий код у різних товарах',
      desc: 'Одне й те саме значення (штрих-код, Морион, Оптима або БАДМ) стоїть одразу в кількох товарах файлу. Це кандидати на дублі: об\'єднайте товари або виправте код.' }
  ];
  var RULE = {};
  RULES.forEach(function (r) { RULE[r.key] = r; });

  function mapColumns(headers) {
    var lowers = headers.map(function (h) { return String(h).toLowerCase(); });
    var out = {};
    Object.keys(COLS).forEach(function (key) {
      var idx = -1;
      for (var i = 0; i < lowers.length && idx < 0; i++) {
        for (var k = 0; k < COLS[key].length; k++) { if (lowers[i].indexOf(COLS[key][k]) !== -1) { idx = i; break; } }
      }
      out[key] = idx >= 0 ? headers[idx] : null;
    });
    return out;
  }
  function score(cols) {
    return ['id', 'barcode', 'gkm', 'morion', 'optima', 'badm'].filter(function (k) { return cols[k]; }).length;
  }

  function cleanId(raw) { return String(raw).replace(/\.0$/, '').trim(); }
  function split(str) { return String(str || '').split(/[,;\s|\/]+/).map(function (s) { return s.trim(); }).filter(Boolean); }
  function uniq(list) { var seen = {}; return list.filter(function (x) { if (seen[x]) return false; seen[x] = 1; return true; }); }

  // GTIN-8/12/13/14: контрольна цифра — останній розряд
  function gtinValid(s) {
    if (!/^\d+$/.test(s) || [8, 12, 13, 14].indexOf(s.length) === -1) return false;
    var d = s.split('').map(Number), check = d.pop(), sum = 0;
    for (var i = d.length - 1, w = 3; i >= 0; i--, w = 4 - w) sum += d[i] * w;
    return (10 - (sum % 10)) % 10 === check;
  }
  function isMorionFmt(s) { return /^\d{4,8}$/.test(s); }
  // У полі "Штрих-код" схоже на Морион: 4–8 цифр, але не валідний EAN-8
  function barcodeLooksLikeMorion(s) { return isMorionFmt(s) && !(s.length === 8 && gtinValid(s)); }
  // У полі "Коди Морион" схоже на штрих-код
  function morionLooksLikeBarcode(s) { return /^\d+$/.test(s) && (s.length >= 9 || (s.length === 8 && gtinValid(s))); }

  function analyzeRow(row, cols) {
    var val = function (k) { return cols[k] ? String(row[cols[k]] == null ? '' : row[cols[k]]).trim() : ''; };
    var raw = { barcode: val('barcode'), morion: val('morion'), optima: val('optima'), badm: val('badm'), gkm: val('gkm') };
    var tok = { barcode: split(raw.barcode), morion: split(raw.morion), optima: split(raw.optima), badm: split(raw.badm) };
    var gkm = raw.gkm;
    var issues = [];
    var add = function (rule, bad, detail, fix) { issues.push({ rule: rule, bad: bad, detail: detail, fix: fix || '', auto: RULE[rule].auto && !!fix }); };

    // ── штрих-код ──
    var bc555 = [], bcMorion = [], bcChecksum = [], bcFormat = [];
    tok.barcode.forEach(function (b) {
      if (b.indexOf('555') === 0) bc555.push(b);
      else if (!/^\d+$/.test(b) || b.length < 4 || b.length > 14 || [9, 10, 11].indexOf(b.length) !== -1) bcFormat.push(b);
      else if (barcodeLooksLikeMorion(b)) bcMorion.push(b);
      else if (!gtinValid(b)) bcChecksum.push(b);
    });
    if (bcMorion.length) add('bc_has_morion', bcMorion, 'Поле "Штрих-код": ' + raw.barcode, 'Перенести в "Коди Морион": ' + bcMorion.join(', '));
    if (bc555.length) add('bc_555', bc555, 'Штрих-коди товару: ' + raw.barcode, 'Прибрати з поля "Штрих-код": ' + bc555.join(', '));
    if (bcChecksum.length) add('bc_checksum', bcChecksum, 'Штрих-код: ' + raw.barcode, '');
    if (bcFormat.length) add('bc_bad_format', bcFormat, 'Штрих-код: ' + raw.barcode, '');

    // ── морион ──
    var morBc = tok.morion.filter(morionLooksLikeBarcode);
    var morBad = tok.morion.filter(function (m) { return !isMorionFmt(m) && !morionLooksLikeBarcode(m); });
    if (morBc.length) add('morion_has_bc', morBc, 'Поле "Коди Морион": ' + raw.morion, 'Перенести в "Штрих-код": ' + morBc.join(', '));
    if (morBad.length) add('morion_bad_format', morBad, 'Поле "Коди Морион": ' + raw.morion, '');

    // ── Оптима / БАДМ ──
    if (tok.optima.length && tok.badm.length) {
      var cross = uniq(tok.optima.filter(function (o) { return tok.badm.indexOf(o) !== -1; }));
      if (cross.length) add('cross_opt_badm', cross, 'Оптима: ' + raw.optima + ' | БАДМ: ' + raw.badm, '');
    }

    // ── повтор у межах поля ──
    var dups = [];
    ['barcode', 'morion', 'optima', 'badm'].forEach(function (f) {
      var seen = {};
      tok[f].forEach(function (t) { if (seen[t] === 1) dups.push(FIELD_LABEL[f] + ': ' + t); seen[t] = (seen[t] || 0) + 1; });
    });
    if (dups.length) add('dup_in_field', dups, '', 'Залишити кожен код один раз');

    // ── ГКМ ──
    var gkmOk = isMorionFmt(gkm);
    if (gkm && tok.morion.length === 0) add('gkm_without_morion', [gkm], 'ГКМ = ' + gkm + ', поле "Коди Морион" порожнє', gkmOk ? 'Додати ' + gkm + ' у "Коди Морион"' : '');
    if (gkm && tok.morion.length > 0 && tok.morion.indexOf(gkm) === -1) add('gkm_not_morion', [gkm], 'ГКМ = ' + gkm + ' | Коди Морион: ' + raw.morion, gkmOk ? 'Додати ' + gkm + ' у "Коди Морион"' : '');
    if (gkm && !gkmOk) add('gkm_invalid', [gkm], 'ГКМ = "' + gkm + '", очікується 4–8 цифр', '');

    // ── застосовуємо всі автовиправлення разом, щоб не було суперечливих правок ──
    var a = { barcode: tok.barcode.slice(), morion: tok.morion.slice(), optima: tok.optima.slice(), badm: tok.badm.slice() };
    a.barcode = a.barcode.filter(function (b) { return b.indexOf('555') !== 0; });
    var toMorion = a.barcode.filter(barcodeLooksLikeMorion);
    a.barcode = a.barcode.filter(function (b) { return !barcodeLooksLikeMorion(b); });
    var toBarcode = a.morion.filter(morionLooksLikeBarcode);
    a.morion = a.morion.filter(function (m) { return !morionLooksLikeBarcode(m); });
    a.morion = a.morion.concat(toMorion);
    a.barcode = a.barcode.concat(toBarcode);
    if (gkmOk && a.morion.indexOf(gkm) === -1) a.morion.push(gkm);
    Object.keys(a).forEach(function (f) { a[f] = uniq(a[f]); });

    var changes = [];
    ['barcode', 'morion'].forEach(function (f) {
      var before = tok[f].join(','), after = a[f].join(',');
      if (before !== after) changes.push({ field: FIELD_LABEL[f], before: raw[f], after: after });
    });
    ['optima', 'badm'].forEach(function (f) {
      var before = tok[f].join(','), after = a[f].join(',');
      if (before !== after) changes.push({ field: FIELD_LABEL[f], before: raw[f], after: after });
    });
    return { issues: issues, changes: changes };
  }

  // Той самий код у кількох товарах (за полями: штрих-код, Морион, Оптима, БАДМ)
  function crossProduct(data, cols) {
    var out = {}; // id -> [{field, code, ids}]
    ['barcode', 'morion', 'optima', 'badm'].forEach(function (f) {
      if (!cols[f]) return;
      var map = {};
      data.forEach(function (row) {
        var id = cols.id ? cleanId(row[cols.id]) : '?';
        uniq(split(row[cols[f]])).forEach(function (t) { (map[t] = map[t] || []).push(id); });
      });
      Object.keys(map).forEach(function (code) {
        var ids = uniq(map[code]);
        if (ids.length < 2) return;
        ids.forEach(function (id) { (out[id] = out[id] || []).push({ field: FIELD_LABEL[f], code: code, ids: ids }); });
      });
    });
    return out;
  }

  function analyze(data, cols, opts) {
    opts = opts || {};
    var groups = {};
    RULES.forEach(function (r) { groups[r.key] = []; });
    var rows = [];
    var cross = opts.crossProduct === false ? {} : crossProduct(data, cols);
    data.forEach(function (row) {
      var id = cols.id ? cleanId(row[cols.id]) : '?';
      var res = analyzeRow(row, cols);
      (cross[id] || []).forEach(function (c) {
        res.issues.push({ rule: 'cross_product', bad: [c.code], auto: false, fix: '',
          detail: c.field + ': код також у товарах ' + c.ids.filter(function (x) { return x !== id; }).slice(0, 6).join(', ') + (c.ids.length > 7 ? ' …' : '') });
      });
      res.issues.forEach(function (is) {
        is.id = id;
        is.key = id + '|' + is.rule + '|' + is.bad.join(',');
        groups[is.rule].push(is);
      });
      rows.push({ id: id, issues: res.issues, changes: res.changes });
    });
    var withIssues = rows.filter(function (r) { return r.issues.length; });
    var issueCount = 0;
    Object.keys(groups).forEach(function (k) { issueCount += groups[k].length; });
    return { rows: rows, groups: groups, total: data.length, withErrors: withIssues.length, issueCount: issueCount };
  }

  // Порівняння з попереднім запуском. Експорт робиться за датою модифікації, тому в новому файлі є лише змінені товари:
  // - «виправлено» рахуємо тільки для товарів, які є в новому файлі і в яких проблеми вже нема;
  // - проблеми товарів, яких у новому файлі немає, лишаються відкритими (carried) — їх ніхто не перевіряв.
  function diffItems(prev, cur, curIds) {
    var curKeys = {}, prevKeys = {};
    cur.forEach(function (i) { curKeys[i.key] = 1; });
    prev.forEach(function (i) { prevKeys[i.key] = 1; });
    var fixed = 0, carried = [];
    prev.forEach(function (i) {
      if (curKeys[i.key]) return;
      if (curIds[i.id]) fixed++; else carried.push(i);
    });
    var added = cur.filter(function (i) { return !prevKeys[i.key]; }).length;
    return { fixed: fixed, added: added, remaining: cur.length - added, carried: carried };
  }

  var API = { COLS: COLS, RULES: RULES, RULE: RULE, FIELD_LABEL: FIELD_LABEL, mapColumns: mapColumns, score: score, cleanId: cleanId, split: split,
              gtinValid: gtinValid, analyzeRow: analyzeRow, analyze: analyze, diffItems: diffItems };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else root.DQC = API;
})(typeof window !== 'undefined' ? window : globalThis);
