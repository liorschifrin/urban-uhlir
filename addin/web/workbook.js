// Everything the task pane reads from or writes to the workbook, via Office.js.
//
// The pane finds its data by tab name, not by named ranges:
//   - the price list is the tab called "produkty" (columns A, D, E, I, J);
//   - the order lines are on the tab called "kalkulace": the rows under the
//     header cells "kód" and "popis" whose price cell (right of popis) holds a
//     formula.
// Both tab names can be changed in the pane's settings; they are saved in the workbook.
/* global Excel, Office */

export const DEFAULT_SHEETS = { catalog: 'produkty', order: 'kalkulace' };
const SETTING = { catalog: 'uu.catalogSheet', order: 'uu.orderSheet' };
const FIRST_DATA_ROW = 1;                     // 0-based: row 2
const COL_CATEGORY = 0;                       // A  Kategorie
const COL_CODE = 3;                           // D  Cislo_zbozi2 (E = name follows)
const COL_PRICE = 8;                          // I  Cena_mj      (J = unit follows)
const CHUNK = 5000;                           // rows per request (Excel on the web limits payloads)
const SCAN_ROWS = 2000;                       // how much of the order tab is searched for the header
const SCAN_COLS = 12;
const HEADER_GAP = 3;                         // rows allowed between the header and the first order line (units row)
const TABLE_GAP = 2;                          // rows without a price formula tolerated inside the order lines

const isEmpty = (v) => v === null || v === undefined || String(v).trim() === '';
const plain = (v) => String(v ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').trim().toLowerCase();
const isFormula = (v) => typeof v === 'string' && v.startsWith('=');

// An error the pane can show in the user's language: code + the tab it is about.
export class WorkbookError extends Error {
  constructor(code, sheet, message) {
    super(message);
    this.code = code;
    this.sheet = sheet;
  }
}

// ---- which tabs -------------------------------------------------------------
export function getSheetNames() {
  const s = Office.context.document.settings;
  const read = (key) => {
    const v = s.get(SETTING[key]);
    return typeof v === 'string' && v.trim() ? v.trim() : DEFAULT_SHEETS[key];
  };
  return { catalog: read('catalog'), order: read('order') };
}

export function setSheetNames(names) {
  return new Promise((resolve, reject) => {
    const s = Office.context.document.settings;
    for (const key of ['catalog', 'order']) {
      const v = String(names[key] ?? '').trim();
      if (!v || v === DEFAULT_SHEETS[key]) s.remove(SETTING[key]); else s.set(SETTING[key], v);
    }
    s.saveAsync((r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error)));
  });
}

// ---- price list -------------------------------------------------------------
// produkty -> [{category, code, name, price, unit}]
export async function loadCatalog(onProgress) {
  const name = getSheetNames().catalog;
  return Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(name);
    await ctx.sync();
    if (ws.isNullObject) throw new WorkbookError('noCatalogSheet', name, `The workbook has no tab named "${name}".`);
    const used = ws.getUsedRangeOrNullObject(true);
    used.load('rowIndex,rowCount');
    await ctx.sync();
    if (used.isNullObject) return [];
    const end = used.rowIndex + used.rowCount;
    const rows = [];
    for (let start = FIRST_DATA_ROW; start < end; start += CHUNK) {
      const n = Math.min(CHUNK, end - start);
      const cat = ws.getRangeByIndexes(start, COL_CATEGORY, n, 1).load('values');
      const codeName = ws.getRangeByIndexes(start, COL_CODE, n, 2).load('values');
      const priceUnit = ws.getRangeByIndexes(start, COL_PRICE, n, 2).load('values');
      await ctx.sync();
      for (let k = 0; k < n; k++) {
        rows.push({
          category: cat.values[k][0],
          code: codeName.values[k][0],
          name: codeName.values[k][1],
          price: priceUnit.values[k][0],
          unit: priceUnit.values[k][1],
        });
      }
      if (onProgress) onProgress(Math.min(end - 1, start + n - 1), end - 1);
    }
    return rows;
  });
}

// ---- order lines ------------------------------------------------------------
// Where the order lines are, from the top-left block of the order tab (0-based
// indexes): {headerRow, catCol (-1 = none), codeCol, nameCol, first, last}, or
// {error: 'noHeader' | 'noOrderRows'}.
export function findOrderLines(values, formulas) {
  let headerRow = -1;
  let codeCol = -1;
  for (let r = 0; r < values.length && headerRow < 0; r++) {
    for (let c = 0; c + 1 < values[r].length; c++) {
      if (plain(values[r][c]) === 'kod' && plain(values[r][c + 1]) === 'popis') { headerRow = r; codeCol = c; break; }
    }
  }
  if (headerRow < 0) return { error: 'noHeader' };
  const priceCol = codeCol + 2;
  const priced = (r) => r < formulas.length && isFormula(formulas[r][priceCol]);
  let first = -1;
  for (let r = headerRow + 1; r <= headerRow + 1 + HEADER_GAP; r++) if (priced(r)) { first = r; break; }
  if (first < 0) return { error: 'noOrderRows' };
  let last = first;
  for (let r = first + 1, gap = 0; r < formulas.length && gap <= TABLE_GAP; r++) {
    if (priced(r)) { last = r; gap = 0; } else gap += 1;
  }
  const catCol = codeCol > 0 && plain(values[headerRow][codeCol - 1]) === 'kategorie' ? codeCol - 1 : -1;
  return { headerRow, catCol, codeCol, nameCol: codeCol + 1, first, last };
}

async function entryInfo(ctx) {
  const name = getSheetNames().order;
  const ws = ctx.workbook.worksheets.getItemOrNullObject(name);
  await ctx.sync();
  if (ws.isNullObject) throw new WorkbookError('noOrderSheet', name, `The workbook has no tab named "${name}".`);
  const used = ws.getUsedRangeOrNullObject(true);
  used.load('rowIndex,rowCount');
  const active = ctx.workbook.getActiveCell();
  active.load('rowIndex');
  active.worksheet.load('name');
  await ctx.sync();
  const height = used.isNullObject ? 0 : Math.min(SCAN_ROWS, used.rowIndex + used.rowCount);
  let found = { error: 'noHeader' };
  let values = [];
  if (height > 0) {
    const block = ws.getRangeByIndexes(0, 0, height, SCAN_COLS);
    block.load('values,formulas');
    await ctx.sync();
    values = block.values;
    found = findOrderLines(values, block.formulas);
  }
  if (found.error === 'noHeader') {
    throw new WorkbookError('noHeader', name, `The "${name}" tab has no "kód" and "popis" header cells side by side.`);
  }
  if (found.error) {
    throw new WorkbookError('noOrderRows', name, `The "${name}" tab has no order rows (rows with a price formula) under its header.`);
  }
  const rows = [];
  for (let r = found.first; r <= found.last; r++) {
    rows.push({
      row: r,                                  // 0-based sheet row
      category: found.catCol < 0 ? '' : String(values[r][found.catCol] ?? '').trim(),
      empty: isEmpty(values[r][found.codeCol]) && isEmpty(values[r][found.nameCol]),
      name: String(values[r][found.nameCol] ?? ''),
    });
  }
  let activeRow = null;
  if (active.worksheet.name === name) {
    activeRow = rows.find((r) => r.row === active.rowIndex) || null;
  }
  return { ws, sheetName: name, codeCol: found.codeCol, nameCol: found.nameCol, rows, activeRow };
}

// The row a pick goes to: the active cell's row when it is an order line,
// else the first empty order line. {row, category, fromSelection, filled, sheetName} or {row: null}.
export async function getTarget() {
  return Excel.run(async (ctx) => {
    const info = await entryInfo(ctx);
    const r = info.activeRow || info.rows.find((x) => x.empty);
    if (!r) return { row: null, sheetName: info.sheetName, freeRows: 0 };
    return {
      row: r.row,
      category: r.category,
      filled: !r.empty,
      currentName: r.name,
      fromSelection: r === info.activeRow,
      sheetName: info.sheetName,
      freeRows: info.rows.filter((x) => x.empty).length,
    };
  });
}

// Writes products (code, name) into the order lines and returns {written, rows}.
// One product goes to the target row (replacing what the selected row holds).
// Several (the basket) go to consecutive empty lines from the selected row
// down, never over a filled one; fewer are written when the lines run out.
// expected ({row, filled}, from getTarget): what the pane showed. When a single
// pick would land elsewhere, or on a row that has filled up since, nothing is
// written and {written: 0, changed: true} comes back, so the pane can refresh.
export async function writeProducts(products, cellValues, moveToNext = true, expected = null) {
  return Excel.run(async (ctx) => {
    const info = await entryInfo(ctx);
    let slots;
    if (products.length === 1) {
      const first = info.activeRow || info.rows.find((x) => x.empty);
      if (expected && (!first || first.row !== expected.row || (!expected.filled && !first.empty))) {
        return { written: 0, rows: [], changed: true };
      }
      slots = first ? [first] : [];
    } else {
      const from = info.activeRow ? info.activeRow.row : -1;
      slots = info.rows.filter((x) => x.empty && x.row >= from);
    }
    const used = [];
    products.slice(0, slots.length).forEach((p, k) => {
      const { code, name } = cellValues(p);
      info.ws.getRangeByIndexes(slots[k].row, info.codeCol, 1, 2).values = [[code, name]];
      used.push(slots[k].row);
    });
    if (moveToNext && used.length) {
      const last = used[used.length - 1];
      const next = info.rows.find((x) => x.row > last && x.empty);   // never onto a filled row
      // No empty row below: step out of the order lines, so the next pick can't
      // silently replace the product just inserted.
      const row = next ? next.row : info.rows[info.rows.length - 1].row + 1;
      info.ws.getRangeByIndexes(row, info.nameCol, 1, 1).select();
    }
    await ctx.sync();
    return { written: used.length, rows: used };
  });
}

// ---- events and settings ----------------------------------------------------
// cb() when anything on the price-list tab changes. Returns a remover.
export async function onCatalogChanged(cb) {
  const name = getSheetNames().catalog;
  return Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(name);
    await ctx.sync();
    if (ws.isNullObject) return () => {};
    const handler = ws.onChanged.add(async () => cb());
    await ctx.sync();
    return () => Excel.run(handler.context, async (c) => { handler.remove(); await c.sync(); });
  });
}

export function onSelectionChanged(cb) {
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => cb());
}

// "Open with this workbook": Office opens the pane when the file is opened.
export function getAutoOpen() {
  return Office.context.document.settings.get('Office.AutoShowTaskpaneWithDocument') === true;
}

export function setAutoOpen(on) {
  return new Promise((resolve, reject) => {
    const s = Office.context.document.settings;
    if (on) s.set('Office.AutoShowTaskpaneWithDocument', true);
    else s.remove('Office.AutoShowTaskpaneWithDocument');
    s.saveAsync((r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error)));
  });
}
