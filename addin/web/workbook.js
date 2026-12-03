// Everything the task pane reads from or writes to the workbook, via Office.js.
/* global Excel, Office */

export const CATALOG_SHEET = 'produkty';
export const ENTRY_NAME = 'ProductEntry';   // kalkulace!$C$34:$C$83
const FIRST_DATA_ROW = 1;                     // 0-based: row 2
const COL_CATEGORY = 0;                       // A  Kategorie
const COL_CODE = 3;                           // D  Cislo_zbozi2 (E = name follows)
const COL_PRICE = 8;                          // I  Cena_mj      (J = unit follows)
const CHUNK = 5000;                           // rows per request (Excel on the web limits payloads)
const ENTRY_CAT_OFFSET = -2;                  // column A, relative to the C entry column
const ENTRY_CODE_OFFSET = -1;                 // column B

const isEmpty = (v) => v === null || v === undefined || String(v).trim() === '';

// produkty -> [{category, code, name, price, unit}]
export async function loadCatalog(onProgress) {
  return Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(CATALOG_SHEET);
    await ctx.sync();
    if (ws.isNullObject) throw new Error(`The workbook has no sheet named "${CATALOG_SHEET}".`);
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

async function entryInfo(ctx) {
  const named = ctx.workbook.names.getItemOrNullObject(ENTRY_NAME);
  await ctx.sync();
  if (named.isNullObject) throw new Error(`The workbook has no named range ${ENTRY_NAME}.`);
  const range = named.getRange();
  range.load('rowIndex,rowCount,columnIndex');
  range.worksheet.load('name');
  const active = ctx.workbook.getActiveCell();
  active.load('rowIndex');
  active.worksheet.load('name');
  await ctx.sync();
  const ws = range.worksheet;
  const left = range.columnIndex + ENTRY_CAT_OFFSET;
  const block = ws.getRangeByIndexes(range.rowIndex, left, range.rowCount, range.columnIndex - left + 1);
  block.load('values');
  await ctx.sync();
  const rows = block.values.map((v, k) => ({
    row: range.rowIndex + k,                   // 0-based sheet row
    category: String(v[0] ?? '').trim(),
    empty: isEmpty(v[1]) && isEmpty(v[2]),
    name: String(v[2] ?? ''),
  }));
  let activeRow = null;
  if (active.worksheet.name === ws.name) {
    activeRow = rows.find((r) => r.row === active.rowIndex) || null;
  }
  return { ws, sheetName: ws.name, column: range.columnIndex, rows, activeRow };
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
      info.ws.getRangeByIndexes(slots[k].row, info.column + ENTRY_CODE_OFFSET, 1, 2).values = [[code, name]];
      used.push(slots[k].row);
    });
    if (moveToNext && used.length) {
      const last = used[used.length - 1];
      const next = info.rows.find((x) => x.row > last && x.empty);   // never onto a filled row
      // No empty row below: step out of the order lines, so the next pick can't
      // silently replace the product just inserted.
      const row = next ? next.row : info.rows[info.rows.length - 1].row + 1;
      info.ws.getRangeByIndexes(row, info.column, 1, 1).select();
    }
    await ctx.sync();
    return { written: used.length, rows: used };
  });
}

// cb() when anything on produkty changes. Returns a remover.
export async function onCatalogChanged(cb) {
  return Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItemOrNullObject(CATALOG_SHEET);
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
