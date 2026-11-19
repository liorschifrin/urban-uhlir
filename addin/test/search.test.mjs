// Run with: npm test  (from addin/), or: node --test addin/test
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  normalize, tokenize, categoryKey, buildIndex, search, prefixDistance,
  highlight, codeCellValue, nameCellValue, formatPrice,
} from '../web/search.js';

// excel/sample_products.csv, the products every template carries.
function sampleRows() {
  const text = readFileSync(new URL('../../excel/sample_products.csv', import.meta.url), 'utf8').replace(/^﻿/, '');
  const rows = [];
  for (const line of text.trim().split(/\r?\n/).slice(1)) {
    const cells = [];
    let cur = '', quoted = false;
    for (const ch of line) {
      if (ch === '"') quoted = !quoted;
      else if (ch === ',' && !quoted) { cells.push(cur); cur = ''; }
      else cur += ch;
    }
    cells.push(cur);
    rows.push({ category: 'Kování a doplňkový materiál', code: cells[3], name: cells[4], price: cells[8], unit: cells[9] });
  }
  return rows;
}

const ROWS = [
  { category: 'Kování', code: 1001, name: 'Závěs nábytkový naložený 110°, 35 mm', price: 45.9, unit: 'ks' },
  { category: 'Kování', code: 1002, name: 'Podložka k závěsu křížová', price: 12.4, unit: 'ks' },
  { category: 'Kování', code: '09461', name: 'Eurošroub 6,3 x 14,5 mm zinek', price: '   2,10', unit: 'ks' },
  { category: 'Desky', code: 2001, name: 'Deska dřevotřísková 2800x2070 mm bílá', price: 1999, unit: 'ks' },
  { category: 'Desky', code: 2002, name: 'Deska dřevotřísková 2800 × 2070 mm dub', price: 2199, unit: 'ks' },
  { category: 'Desky', code: 2003, name: 'Hrana ABS 22 x 2 mm bílá', price: 9.5, unit: 'm' },
  { category: 'Kování', code: 100200, name: 'Úchytka kovová 128 mm', price: 55, unit: 'ks' },
];
const INDEX = buildIndex(ROWS);
const names = (r) => r.items.map((h) => h.item.name);
const codes = (r) => r.items.map((h) => h.item.codeText);

test('normalize folds Czech accents and case', () => {
  assert.equal(normalize('ŽLUŤOUČKÝ KŮŇ úpěl ďábelské ódy'), 'zlutoucky kun upel dabelske ody');
  assert.equal(normalize('  a   b  '), 'a b');
  assert.equal(normalize(null), '');
});

test('normalize writes dimensions, decimals and units one way', () => {
  assert.equal(normalize('2800 x 2070'), '2800x2070');
  assert.equal(normalize('2800×2070'), '2800x2070');
  assert.equal(normalize('2800 * 2070'), '2800x2070');
  assert.equal(normalize('22 x 2 x 3'), '22x2x3');
  assert.equal(normalize('45x9.5'), '45x9,5');
  assert.equal(normalize('tl. 32 mm'), 'tl. 32mm');
  assert.equal(normalize('Box X 5'), 'box x 5', 'a letter x not between numbers stays');
});

test('tokenize drops edge punctuation only', () => {
  assert.deepEqual(tokenize('Závěs, (bílý) 6,3x14'), ['zaves', 'bily', '6,3x14']);
  assert.deepEqual(tokenize('110° 20%'), ['110°', '20%']);
  assert.deepEqual(tokenize('  '), []);
});

test('categoryKey: Vše and empty mean all', () => {
  assert.equal(categoryKey('Vše'), '');
  assert.equal(categoryKey('vse'), '');
  assert.equal(categoryKey(''), '');
  assert.equal(categoryKey(' Kování '), 'kovani');
});

test('keywords in any order, accents ignored', () => {
  assert.deepEqual(names(search(INDEX, 'nalozeny zaves')), ['Závěs nábytkový naložený 110°, 35 mm']);
  assert.deepEqual(names(search(INDEX, 'ZÁVĚS')).length, 2);
  assert.deepEqual(names(search(INDEX, 'drevotriskova dub')), ['Deska dřevotřísková 2800 × 2070 mm dub']);
});

test('names starting with the first keyword come first', () => {
  assert.deepEqual(names(search(INDEX, 'zaves')), [
    'Závěs nábytkový naložený 110°, 35 mm',
    'Podložka k závěsu křížová',
  ]);
  // the prefix match wins although it is later in the catalog
  assert.deepEqual(codes(search(INDEX, 'hrana')), ['2003']);
});

test('code search: exact code first, then code prefix, leading zeros kept', () => {
  assert.deepEqual(codes(search(INDEX, '1002')), ['1002', '100200']);
  assert.deepEqual(codes(search(INDEX, '09461')), ['09461']);
  assert.deepEqual(codes(search(INDEX, '0946')), ['09461']);
});

test('dimension keywords match however they are written', () => {
  for (const q of ['2800x2070', '2800 x 2070', '2800×2070', '2800X2070']) {
    assert.deepEqual(codes(search(INDEX, q)), ['2001', '2002'], q);
  }
  assert.deepEqual(codes(search(INDEX, '6,3x14')), ['09461']);
  assert.deepEqual(codes(search(INDEX, '14.5mm')), ['09461']);
});

test('typos are tolerated only when exact matches are scarce', () => {
  const r = search(INDEX, 'drevotriskvoa');
  assert.ok(r.fuzzyUsed);
  assert.deepEqual(codes(r), ['2001', '2002']);
  assert.ok(r.items.every((h) => h.fuzzy));
  assert.deepEqual(codes(search(INDEX, 'uchytak')), ['100200']);
  assert.equal(search(INDEX, 'qqqq').total, 0);
  const exact = search(INDEX, 'deska');
  assert.equal(exact.fuzzyUsed, false);
});

test('short keywords never match by typo', () => {
  assert.equal(search(INDEX, 'dyb').total, 0);
});

test('category filter', () => {
  assert.deepEqual(codes(search(INDEX, 'bila', { category: 'Desky' })), ['2001', '2003']);
  assert.equal(search(INDEX, 'zaves', { category: 'Desky' }).total, 0);
  assert.equal(search(INDEX, 'zaves', { category: 'Vše' }).total, 2);
  assert.equal(search(INDEX, 'zaves', { category: 'Kovani' }).total, 2);
});

test('recent picks: listed for an empty query, ranked up otherwise', () => {
  assert.deepEqual(codes(search(INDEX, '', { recent: ['2002', '09461', 'gone'] })), ['2002', '09461']);
  assert.deepEqual(codes(search(INDEX, '', { recent: ['2002', '09461'], category: 'Desky' })), ['2002']);
  assert.deepEqual(codes(search(INDEX, 'deska', { recent: ['2002'] })), ['2002', '2001']);
});

test('limit caps the list but total counts everything', () => {
  const r = search(INDEX, 'mm', { limit: 2 });
  assert.equal(r.items.length, 2);
  assert.equal(r.total, 6);
});

test('prefixDistance', () => {
  assert.equal(prefixDistance('zavse', 'zavesny', 1), 1);
  assert.equal(prefixDistance('zaves', 'zavesny', 1), 0);
  assert.equal(prefixDistance('abcd', 'wxyz', 1), Infinity);
  assert.equal(prefixDistance('deks', 'deska', 1), 1);
});

test('highlight keeps the original accents', () => {
  const parts = highlight('Závěs bílý', ['zaves', 'bil']);
  assert.deepEqual(parts, [
    { text: 'Závěs', hit: true }, { text: ' ', hit: false },
    { text: 'bíl', hit: true }, { text: 'ý', hit: false },
  ]);
});

test('cell values for the kalkulace row', () => {
  assert.equal(codeCellValue('09461'), "'09461");
  assert.equal(codeCellValue('123'), "'123");
  assert.equal(codeCellValue(123), 123);
  assert.equal(codeCellValue('AB-12'), 'AB-12');
  assert.equal(nameCellValue('=SUM(A1)'), "'=SUM(A1)");
  assert.equal(nameCellValue('Závěs'), 'Závěs');
  assert.equal(formatPrice('   45,90 '), '45,90');
  assert.match(formatPrice(1999), /^1\s?999,00$/);
});

test('sample products from the templates are searchable', () => {
  const idx = buildIndex(sampleRows());
  assert.equal(idx.items.length, 20);
  assert.deepEqual(codes(search(idx, 'zaves 110 tlumenim')), ['990002']);
  assert.ok(search(idx, 'ukazka').total === 20);
});

test('fast on a large catalog', () => {
  const words = ['závěs', 'deska', 'šroub', 'úchytka', 'hrana', 'výsuv', 'pant', 'lišta', 'kolejnice', 'madlo'];
  const extra = ['bílá', 'dub', 'zinek', 'nerez', 'černá', 'ořech', 'buk', 'antracit'];
  const rows = [];
  for (let i = 0; i < 80000; i++) {
    rows.push({
      category: i % 3 ? 'Kování' : 'Desky',
      code: String(100000 + i),
      name: `${words[i % 10]} ${extra[i % 8]} ${(i % 50) * 10 + 100} x ${(i % 7) * 100 + 300} mm typ${i % 997}`,
      price: i / 10,
      unit: 'ks',
    });
  }
  const t0 = performance.now();
  const idx = buildIndex(rows);
  const tIndex = performance.now() - t0;
  const queries = ['z', 'za', 'zav', 'zaves', 'zaves b', 'zaves bila', 'zaves bila 300', '1000', 'kolejnicr', 'xxxxxyz'];
  const t1 = performance.now();
  for (const q of queries) search(idx, q, { recent: ['100005'] });
  const perQuery = (performance.now() - t1) / queries.length;
  assert.ok(tIndex < 3000, `index took ${tIndex.toFixed(0)} ms`);
  assert.ok(perQuery < 150, `search took ${perQuery.toFixed(1)} ms per keystroke`);
});
