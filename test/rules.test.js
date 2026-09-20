// Запуск: node test/rules.test.js
const assert = require('assert');
const D = require('../rules.js');

const cols = { id: 'ID', barcode: 'Штрих-код', gkm: 'ГКМ', morion: 'Коды Морион', optima: 'Коды Оптима', badm: 'Коды БАДМ' };
const run = (row) => D.analyzeRow({ ID: '1', 'Штрих-код': '', ГКМ: '', 'Коды Морион': '', 'Коды Оптима': '', 'Коды БАДМ': '', ...row }, cols);
const rules = (r) => r.issues.map((i) => i.rule).sort();
let n = 0;
const t = (name, fn) => { fn(); n++; console.log('ok  ', name); };

t('gtinValid: EAN-13, EAN-8, UPC-A', () => {
  assert.ok(D.gtinValid('4820104880249'));
  assert.ok(D.gtinValid('73513537')); // EAN-8
  assert.ok(D.gtinValid('036000291452')); // UPC-A
  assert.ok(!D.gtinValid('4820104880240'));
  assert.ok(!D.gtinValid('12345'));
});

t('чистий товар — без проблем', () => {
  const r = run({ 'Штрих-код': '4820104880249', ГКМ: '4900', 'Коды Морион': '4900,193135' });
  assert.deepStrictEqual(r.issues, []);
  assert.deepStrictEqual(r.changes, []);
});

t('Морион у штрих-коді: переносимо в Коди Морион', () => {
  const r = run({ 'Штрих-код': '4820104880249,4900', 'Коды Морион': '193135' });
  assert.deepStrictEqual(rules(r), ['bc_has_morion']);
  assert.strictEqual(r.changes.find((c) => c.field === 'Штрих-код').after, '4820104880249');
  assert.strictEqual(r.changes.find((c) => c.field === 'Коди Морион').after, '193135,4900');
});

t('EAN-8 з валідною контрольною сумою не вважається Моріоном', () => {
  const r = run({ 'Штрих-код': '73513537' });
  assert.deepStrictEqual(r.issues, []);
});

t('штрих-код у Морионі: переносимо в Штрих-код', () => {
  const r = run({ 'Коды Морион': '4900,4820104880249' });
  assert.deepStrictEqual(rules(r), ['morion_has_bc']);
  assert.strictEqual(r.changes.find((c) => c.field === 'Штрих-код').after, '4820104880249');
  assert.strictEqual(r.changes.find((c) => c.field === 'Коди Морион').after, '4900');
});

t('8-цифровий Морион без валідної суми лишається Моріоном', () => {
  const r = run({ 'Коды Морион': '12345678' });
  assert.deepStrictEqual(r.issues, []);
});

t('555: прибрати', () => {
  const r = run({ 'Штрих-код': '5551234567890,4820104880249' });
  assert.deepStrictEqual(rules(r), ['bc_555']);
  assert.strictEqual(r.changes[0].after, '4820104880249');
});

t('ГКМ без Мориона / не в списку: додати', () => {
  let r = run({ ГКМ: '4900' });
  assert.deepStrictEqual(rules(r), ['gkm_without_morion']);
  assert.strictEqual(r.changes[0].after, '4900');
  r = run({ ГКМ: '4900', 'Коды Морион': '193135' });
  assert.deepStrictEqual(rules(r), ['gkm_not_morion']);
  assert.strictEqual(r.changes[0].after, '193135,4900');
});

t('ГКМ невалідний: тільки ручне рішення, без автозаміни', () => {
  const r = run({ ГКМ: 'ABC', 'Коды Морион': '193135' });
  assert.deepStrictEqual(rules(r), ['gkm_invalid', 'gkm_not_morion']);
  assert.ok(r.issues.every((i) => !i.auto));
  assert.deepStrictEqual(r.changes, []);
});

t('контрольна цифра та формат штрих-коду', () => {
  assert.deepStrictEqual(rules(run({ 'Штрих-код': '4820104880240' })), ['bc_checksum']);
  assert.deepStrictEqual(rules(run({ 'Штрих-код': '48201048802' })), ['bc_bad_format']); // 11 цифр
  assert.deepStrictEqual(rules(run({ 'Штрих-код': '48201O4880249' })), ['bc_bad_format']); // буква O
});

t('Оптима ∩ БАДМ: ручне рішення', () => {
  const r = run({ 'Коды Оптима': '100,200', 'Коды БАДМ': '200,300' });
  assert.deepStrictEqual(rules(r), ['cross_opt_badm']);
  assert.deepStrictEqual(r.issues[0].bad, ['200']);
  assert.ok(!r.issues[0].auto);
});

t('повтор коду в полі: прибираємо дубль', () => {
  const r = run({ 'Коды Морион': '4900,4900,193135' });
  assert.deepStrictEqual(rules(r), ['dup_in_field']);
  assert.strictEqual(r.changes[0].after, '4900,193135');
});

t('кілька виправлень разом не суперечать одне одному', () => {
  const r = run({ 'Штрих-код': '5551234567890,4900,4820104880249', ГКМ: '4900', 'Коды Морион': '4820104880249' });
  const bc = r.changes.find((c) => c.field === 'Штрих-код').after;
  const mo = r.changes.find((c) => c.field === 'Коди Морион').after;
  assert.strictEqual(bc, '4820104880249');
  assert.strictEqual(mo, '4900');
});

t('той самий код у різних товарах', () => {
  const data = [
    { ID: '1', 'Штрих-код': '4820104880249' },
    { ID: '2', 'Штрих-код': '4820104880249' },
    { ID: '3', 'Штрих-код': '4820241311255' },
  ];
  const res = D.analyze(data, cols);
  assert.strictEqual(res.groups.cross_product.length, 2);
  assert.strictEqual(res.withErrors, 2);
  assert.strictEqual(D.analyze(data, cols, { crossProduct: false }).issueCount, 0);
});

t('mapColumns і score', () => {
  const m = D.mapColumns(['ID эталонного товара', 'Название', 'Штрих-код', 'Главный код Мориона', 'Коды Морион', 'Коды Оптима', 'Коды БАДМ']);
  assert.strictEqual(m.id, 'ID эталонного товара');
  assert.strictEqual(m.gkm, 'Главный код Мориона');
  assert.strictEqual(D.score(m), 6);
});

t('diffItems: виправлені лише серед товарів з нового файлу, інші лишаються відкритими', () => {
  const it = (id, rule) => ({ id, key: id + '|' + rule + '|x', rule });
  const prev = [it('1', 'a'), it('2', 'a'), it('3', 'a')];
  const cur = [it('2', 'a'), it('4', 'a')];
  const d = D.diffItems(prev, cur, { 1: 1, 2: 1, 4: 1 }); // товар 3 у новому файлі відсутній
  assert.strictEqual(d.fixed, 1);            // товар 1 є в файлі й помилки вже нема
  assert.strictEqual(d.added, 1);            // товар 4
  assert.strictEqual(d.remaining, 1);        // товар 2
  assert.deepStrictEqual(d.carried.map((x) => x.id), ['3']); // товар 3 не перевіряли
});

console.log(`\n${n} тестів пройдено`);
