// web/workbook.js against the in-memory workbook in dev/fake-excel.js.
import { test, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { installFakeOffice, templateWorkbook, addOrderTable, FakeWorkbook } from '../dev/fake-excel.js';
import * as wbApi from '../web/workbook.js';
import { codeCellValue, nameCellValue } from '../web/search.js';

const PRODUCTS = [
  { category: 'Kování', code: '09461', name: 'Eurošroub 6,3 x 14 mm', price: '   2,10', unit: 'ks' },
  { category: 'Kování', code: 1001, name: 'Závěs naložený', price: 45.9, unit: 'ks' },
  { category: 'Desky', code: 2001, name: 'Deska 2800x2070', price: 1999, unit: 'ks' },
];
const cellValues = (p) => ({ code: codeCellValue(p.code), name: nameCellValue(p.name) });
let wb;
let kalk;

beforeEach(() => {
  wb = templateWorkbook(PRODUCTS);
  kalk = wb.sheets.get('kalkulace');
  installFakeOffice(wb);
});

test('loadCatalog reads A, D, E, I, J from row 2 down', async () => {
  const rows = await wbApi.loadCatalog();
  assert.equal(rows.length, 3);
  assert.deepEqual(rows[0], { category: 'Kování', code: '09461', name: 'Eurošroub 6,3 x 14 mm', price: '   2,10', unit: 'ks' });
  assert.equal(rows[1].code, 1001);
});

test('loadCatalog: missing sheet is a clear error', async () => {
  wb.sheets.delete('produkty');
  await assert.rejects(wbApi.loadCatalog(), /produkty/);
});

test('target: first empty order line when the selection is elsewhere', async () => {
  kalk.set(33, 2, 'Něco'); kalk.set(33, 1, 5);
  const t = await wbApi.getTarget();
  assert.equal(t.row, 34);
  assert.equal(t.fromSelection, false);
  assert.equal(t.freeRows, 49);
});

test('target: the selected order line, with its category, any column', async () => {
  kalk.set(40, 0, 'Desky');
  wb.select('kalkulace', 40, 6);
  const t = await wbApi.getTarget();
  assert.equal(t.row, 40);
  assert.equal(t.category, 'Desky');
  assert.equal(t.fromSelection, true);
});

test('target: a row outside the order lines does not count', async () => {
  wb.select('kalkulace', 20, 2);
  assert.equal((await wbApi.getTarget()).row, 33);
  wb.select('produkty', 40, 2);
  assert.equal((await wbApi.getTarget()).row, 33);
});

test('order lines are found by the kód | popis header, wherever it is', async () => {
  const other = new FakeWorkbook();
  addOrderTable(other.addSheet('kalkulace'), 29, 50);      // the client's layout: header row 30, lines 32-81
  other.addSheet('produkty');
  other.select('kalkulace', 0, 0);
  installFakeOffice(other);
  const t = await wbApi.getTarget();
  assert.equal(t.row, 31);
  assert.equal(t.freeRows, 50);
  other.select('kalkulace', 81, 2);                        // row 82: just below the last order line
  assert.equal((await wbApi.getTarget()).fromSelection, false);
  other.select('kalkulace', 80, 2);                        // row 81: the last one
  assert.equal((await wbApi.getTarget()).fromSelection, true);
});

test('a price typed over the formula does not cut the order lines short', async () => {
  kalk.set(40, 3, 199);                                     // row 41: manual price, no formula
  kalk.set(41, 3, 250);
  assert.equal((await wbApi.getTarget()).freeRows, 50);
  wb.select('kalkulace', 41, 2);
  assert.equal((await wbApi.getTarget()).fromSelection, true);
});

test('findOrderLines: accents and case in the header do not matter', () => {
  const values = [['', '', ''], ['KOD', 'Popis ', 'cena'], ['', '', 'Kč'], ['', '', ''], ['', '', ''], ['', '', 'součet']];
  const formulas = [['', '', ''], ['KOD', 'Popis ', 'cena'], ['', '', 'Kč'], ['', '', '=A1'], ['', '', '=A2'], ['', '', 'součet']];
  assert.deepEqual(wbApi.findOrderLines(values, formulas),
    { headerRow: 1, catCol: -1, codeCol: 0, nameCol: 1, rows: [3, 4] });
});

// The shipped templates: one long table with section headings between blocks of order lines.
function sectionedWorkbook() {
  const other = new FakeWorkbook();
  const k = other.addSheet('kalkulace');
  other.addSheet('produkty');
  ['Kategorie', 'kód', 'popis', 'ceníková cena'].forEach((h, c) => k.set(31, c, h));   // row 32
  k.set(32, 3, 'Kč');                                                                    // row 33: units
  k.set(33, 2, 'Section A');                                                             // row 34
  for (let r = 34; r <= 63; r++) { k.set(r, 0, 'Vše'); k.setFormula(r, 3, '=1'); k.setFormula(r, 4, '=0.2'); }   // rows 35-64
  k.set(64, 2, 'Section B');                                                             // row 65
  for (let r = 65; r <= 70; r++) { k.set(r, 0, 'Vše'); k.setFormula(r, 3, '=1'); k.setFormula(r, 4, '=0.2'); }   // rows 66-71
  other.select('kalkulace', 0, 0);
  installFakeOffice(other);
  return { other, k };
}

test('section headings inside the table are never order lines', async () => {
  const { other, k } = sectionedWorkbook();
  const first = await wbApi.getTarget();
  assert.equal(first.row, 34);                               // row 35, not the "Section A" row
  assert.equal(first.freeRows, 36);
  other.select('kalkulace', 64, 2);                          // the user clicks "Section B"
  const t = await wbApi.getTarget();
  assert.equal(t.fromSelection, false);                      // not a target: falls back to the first empty line
  await wbApi.writeProducts([PRODUCTS[1]], cellValues);
  assert.equal(k.get(64, 2), 'Section B');                   // untouched
  assert.equal(k.get(34, 2), 'Závěs naložený');
});

test('filling runs on past a section heading', async () => {
  const { other, k } = sectionedWorkbook();
  for (let r = 34; r <= 62; r++) k.set(r, 2, 'x');           // rows 35-63 filled, 64 free
  other.select('kalkulace', 63, 2);
  const res = await wbApi.writeProducts(PRODUCTS, cellValues);
  assert.deepEqual(res.rows, [63, 65, 66]);                  // row 64, then 66 and 67: never 65
  assert.equal(k.get(64, 2), 'Section B');
  assert.deepEqual([other.active.row, other.active.col], [67, 2]);
});

test('findOrderLines: the headings with the most order lines under them win', () => {
  const blank = () => ['', '', '', ''];
  const values = Array.from({ length: 14 }, blank);
  const formulas = Array.from({ length: 14 }, blank);
  for (const r of [0, 6]) { values[r] = ['kód', 'popis', 'cena', '']; formulas[r] = [...values[r]]; }
  formulas[1][2] = '=A1';                                    // a small look-alike block above the real table
  for (const r of [7, 8, 9, 11]) formulas[r][2] = '=A1';
  formulas[10][2] = 150; formulas[10][3] = '=B1';            // a price typed over the formula: still an order line
  formulas[12][2] = 'celkem';                                // a label under the table: not one
  const found = wbApi.findOrderLines(values, formulas);
  assert.equal(found.headerRow, 6);
  assert.deepEqual(found.rows, [7, 8, 9, 10, 11]);
});

test('findOrderLines: an empty row inside the table is skipped, not written to', () => {
  const blank = () => ['', '', ''];
  const values = Array.from({ length: 8 }, blank);
  const formulas = Array.from({ length: 8 }, blank);
  values[0] = ['kód', 'popis', 'cena']; formulas[0] = [...values[0]];
  for (const r of [1, 2, 4, 5]) formulas[r][2] = '=A1';
  assert.deepEqual(wbApi.findOrderLines(values, formulas).rows, [1, 2, 4, 5]);
});

test('text in a price cell does not make a section heading an order line', async () => {
  const { other, k } = sectionedWorkbook();
  k.set(64, 3, 'cena dohodou');                              // a label typed next to "Section B"
  other.select('kalkulace', 64, 2);
  assert.equal((await wbApi.getTarget()).fromSelection, false);
  await wbApi.writeProducts([PRODUCTS[1]], cellValues);
  assert.equal(k.get(64, 2), 'Section B');
  k.set(40, 3, '1 250,50');                                  // a price typed as text is still a price
  other.select('kalkulace', 40, 2);
  assert.equal((await wbApi.getTarget()).fromSelection, true);
});

test('findOrderLines: a second table right below is not swallowed by the first', () => {
  const blank = () => ['', '', ''];
  const values = Array.from({ length: 12 }, blank);
  const formulas = Array.from({ length: 12 }, blank);
  for (const r of [0, 4]) { values[r] = ['kód', 'popis', 'cena']; formulas[r] = [...values[r]]; }
  for (const r of [1, 2, 5, 6, 7, 8]) formulas[r][2] = '=A1';
  const found = wbApi.findOrderLines(values, formulas);
  assert.equal(found.headerRow, 4);                          // the larger table, and only its own rows
  assert.deepEqual(found.rows, [5, 6, 7, 8]);
});

test('findOrderLines: a second table with its headings in other columns ends the first', () => {
  const blank = () => ['', '', '', '', '', ''];
  const values = Array.from({ length: 12 }, blank);
  const formulas = Array.from({ length: 12 }, blank);
  values[0] = ['kód', 'popis', 'cena', '', '', '']; formulas[0] = [...values[0]];
  values[4] = ['', '', '', 'kód', 'popis', 'cena']; formulas[4] = [...values[4]];
  for (const r of [1, 2]) formulas[r][2] = '=A1';
  for (const r of [5, 6, 7]) { formulas[r][2] = '=A1'; formulas[r][5] = '=A1'; }   // formulas beside the second table too
  const found = wbApi.findOrderLines(values, formulas);
  assert.deepEqual([found.codeCol, found.rows], [3, [5, 6, 7]]);                     // the second table, in its own columns
  formulas[6][5] = ''; formulas[7][5] = '';                                          // a smaller second table: the first wins,
  const first = wbApi.findOrderLines(values, formulas);                              // and still ends above the other header
  assert.deepEqual([first.codeCol, first.rows], [0, [1, 2]]);
});

test('findOrderLines: only an amount counts as a typed price', () => {
  const rows = (typed, discount = '=B1') => {
    const values = [['kód', 'popis', 'cena', 'rabat'], ['', '', '', ''], ['', '', '', ''], ['', '', '', ''], ['', '', '', '']];
    const formulas = values.map((row) => [...row]);
    formulas[1][2] = '=A1'; formulas[2][2] = typed; formulas[3][2] = '=A1';
    formulas[2][3] = discount;                               // the cell after the price
    return wbApi.findOrderLines(values, formulas).rows;
  };
  for (const price of [150, 0, '150', '1 250,50', '1250.5', '12,90']) assert.deepEqual(rows(price), [1, 2, 3], String(price));
  for (const label of ['2026.12.08', '12 %', 'Kč', 'cena dohodou', '1.2.3', '']) assert.deepEqual(rows(label), [1, 3], label);
  // A dated note between order lines: Excel hands a date over as a number, but the row has no formulas of its own.
  assert.deepEqual(rows(46364, ''), [1, 3]);
  assert.deepEqual(rows(46364, 'dodáno'), [1, 3]);
});

test('a pick stops when the order tab changed since the pane showed its target', async () => {
  const shown = await wbApi.getTarget();                    // on kalkulace
  wb.addSheet('zakázka');
  addOrderTable(wb.sheets.get('zakázka'));
  await wbApi.setSheetNames({ catalog: 'produkty', order: 'zakázka' });
  const res = await wbApi.writeProducts([PRODUCTS[0]], cellValues, true,
    { row: shown.row, filled: shown.filled, sheetName: shown.sheetName });
  assert.deepEqual(res, { written: 0, rows: [], changed: true });
  assert.equal(wb.sheets.get('zakázka').get(33, 2), '');
});

test('missing header or order tab is a clear error', async () => {
  kalk.set(31, 1, 'číslo');
  await assert.rejects(wbApi.getTarget(), (e) => e.code === 'noHeader' && e.sheet === 'kalkulace');
  wb.sheets.delete('kalkulace');
  await assert.rejects(wbApi.getTarget(), (e) => e.code === 'noOrderSheet');
});

test('a header without order rows under it is a clear error', async () => {
  for (let r = 33; r <= 82; r++) kalk.formulaCells.delete(`${r},3`);
  await assert.rejects(wbApi.getTarget(), (e) => e.code === 'noOrderRows');
});

test('tab names can be changed and are remembered in the workbook', async () => {
  const other = templateWorkbook(PRODUCTS, { catalog: 'ceník', order: 'zakázka' });
  installFakeOffice(other);
  await assert.rejects(wbApi.loadCatalog(), (e) => e.code === 'noCatalogSheet' && e.sheet === 'produkty');
  await wbApi.setSheetNames({ catalog: ' ceník ', order: 'zakázka' });
  assert.deepEqual(wbApi.getSheetNames(), { catalog: 'ceník', order: 'zakázka' });
  assert.equal((await wbApi.loadCatalog()).length, 3);
  assert.equal((await wbApi.getTarget()).sheetName, 'zakázka');
  await wbApi.setSheetNames({ catalog: '', order: 'kalkulace' });   // empty or default: back to the defaults
  assert.deepEqual(wbApi.getSheetNames(), wbApi.DEFAULT_SHEETS);
  assert.equal(other.settings.size, 0);
});

test('one pick writes code to B and name to C, keeps text codes text, moves down', async () => {
  wb.select('kalkulace', 35, 2);
  const res = await wbApi.writeProducts([PRODUCTS[0]], cellValues);
  assert.deepEqual(res, { written: 1, rows: [35] });
  assert.equal(kalk.get(35, 1), '09461');           // still text, leading zero kept
  assert.equal(kalk.get(35, 2), 'Eurošroub 6,3 x 14 mm');
  assert.deepEqual([wb.active.row, wb.active.col], [36, 2]);
  await wbApi.writeProducts([PRODUCTS[1]], cellValues);
  assert.equal(kalk.get(36, 1), 1001);              // numeric code stays a number
});

test('one pick replaces the product on a selected filled row', async () => {
  kalk.set(33, 1, 1001); kalk.set(33, 2, 'Závěs naložený');
  wb.select('kalkulace', 33, 2);
  await wbApi.writeProducts([PRODUCTS[2]], cellValues);
  assert.equal(kalk.get(33, 1), 2001);
  assert.deepEqual([wb.active.row, wb.active.col], [34, 2]);
});

test('basket fills consecutive empty rows from the selection, skipping filled ones', async () => {
  kalk.set(36, 2, 'Ručně'); kalk.set(36, 1, 5);
  wb.select('kalkulace', 35, 2);
  const res = await wbApi.writeProducts(PRODUCTS, cellValues);
  assert.deepEqual(res.rows, [35, 37, 38]);
  assert.equal(kalk.get(36, 2), 'Ručně');
  assert.deepEqual([wb.active.row, wb.active.col], [39, 2]);
});

test('basket stops when the order lines run out', async () => {
  for (let r = 33; r <= 80; r++) { kalk.set(r, 1, 1); kalk.set(r, 2, 'x'); }
  const res = await wbApi.writeProducts(PRODUCTS, cellValues);
  assert.deepEqual(res.rows, [81, 82]);
});

test('catalog change events reach the callback', async () => {
  let calls = 0;
  await wbApi.onCatalogChanged(() => { calls++; });
  wb.userEdit('produkty', 5, 4, 'Nový');
  assert.equal(calls, 1);
});

test('auto-open setting', async () => {
  assert.equal(wbApi.getAutoOpen(), false);
  await wbApi.setAutoOpen(true);
  assert.equal(wbApi.getAutoOpen(), true);
  await wbApi.setAutoOpen(false);
  assert.equal(wbApi.getAutoOpen(), false);
});

test('a pick stops when the selection moved since the pane showed its target', async () => {
  kalk.set(34, 1, 1001); kalk.set(34, 2, 'Závěs naložený');
  const shown = await wbApi.getTarget();                 // row 33, the first empty one
  wb.select('kalkulace', 34, 2);                           // then the user clicks the filled row 35
  const res = await wbApi.writeProducts([PRODUCTS[2]], cellValues, true, { row: shown.row, filled: shown.filled });
  assert.deepEqual(res, { written: 0, rows: [], changed: true });
  assert.equal(kalk.get(34, 1), 1001);                     // untouched
  const again = await wbApi.getTarget();
  const ok = await wbApi.writeProducts([PRODUCTS[2]], cellValues, true, { row: again.row, filled: again.filled });
  assert.deepEqual(ok, { written: 1, rows: [34] });          // after a refresh the replace goes through
});

test('after a pick the selection skips filled rows', async () => {
  kalk.set(34, 1, 1001); kalk.set(34, 2, 'Závěs naložený');
  wb.select('kalkulace', 33, 2);
  await wbApi.writeProducts([PRODUCTS[0]], cellValues);
  assert.deepEqual([wb.active.row, wb.active.col], [35, 2]);
});

test('after filling the last free row the selection leaves the order lines', async () => {
  for (let r = 33; r < 82; r++) { kalk.set(r, 1, 1001); kalk.set(r, 2, 'Závěs naložený'); }
  wb.select('kalkulace', 82, 2);
  const res = await wbApi.writeProducts([PRODUCTS[0]], cellValues);
  assert.deepEqual(res, { written: 1, rows: [82] });
  assert.equal(wb.active.row, 83);                         // below the order lines
  assert.equal((await wbApi.getTarget()).row, null);       // "all order rows are filled", no silent replace
});
