// A small in-memory stand-in for the parts of Office.js that web/workbook.js
// uses, so the add-in can be tested without Excel: by test/workbook.test.mjs
// under Node and by dev/demo.html in a browser. Reads and writes happen at
// once instead of at ctx.sync(), which is enough for code that syncs before
// it reads.

export class FakeSheet {
  constructor(name) {
    this.name = name;
    this.cells = new Map();          // "r,c" (0-based) -> value
    this.changeHandlers = [];
  }
  get(r, c) { return this.cells.has(`${r},${c}`) ? this.cells.get(`${r},${c}`) : ''; }
  set(r, c, v) {
    // Like typing: a leading apostrophe stores the rest as text.
    let val = v;
    if (typeof v === 'string' && v.startsWith("'")) val = v.slice(1);
    else if (typeof v === 'string' && /^-?\d+([.]\d+)?$/.test(v)) val = Number(v);
    if (val === '' || val === null) this.cells.delete(`${r},${c}`); else this.cells.set(`${r},${c}`, val);
  }
  lastRow() {
    let max = -1;
    for (const k of this.cells.keys()) max = Math.max(max, Number(k.split(',')[0]));
    return max;
  }
}

export class FakeWorkbook {
  constructor() {
    this.sheets = new Map();
    this.names = new Map();          // name -> {sheet, row, col, rows}
    this.active = { sheet: null, row: 0, col: 0 };
    this.settings = new Map();
    this.selectionHandlers = [];
  }
  addSheet(name) { const s = new FakeSheet(name); this.sheets.set(name, s); return s; }
  select(sheet, row, col) {
    this.active = { sheet, row, col };
    for (const h of this.selectionHandlers) h();
  }
  // Edit produkty "by hand" (fires onChanged like Excel does).
  userEdit(sheetName, r, c, v) {
    const s = this.sheets.get(sheetName);
    s.set(r, c, v);
    for (const h of s.changeHandlers) h({});
  }
}

function makeRange(wb, sheet, row, col, rows, cols) {
  return {
    rowIndex: row, columnIndex: col, rowCount: rows, columnCount: cols,
    worksheet: makeSheetProxy(wb, sheet),
    load() { return this; },
    get values() {
      return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => sheet.get(row + i, col + j)));
    },
    set values(v) {
      v.forEach((line, i) => line.forEach((x, j) => sheet.set(row + i, col + j, x)));
    },
    select() { wb.select(sheet.name, row, col); },
  };
}

function makeSheetProxy(wb, sheet) {
  return {
    name: sheet.name,
    isNullObject: false,
    load() { return this; },
    getRangeByIndexes: (r, c, n, m) => makeRange(wb, sheet, r, c, n, m),
    getUsedRangeOrNullObject() {
      const last = sheet.lastRow();
      if (last < 0) return { isNullObject: true, load() { return this; } };
      return { ...makeRange(wb, sheet, 0, 0, last + 1, 16), isNullObject: false };
    },
    onChanged: {
      add(h) { sheet.changeHandlers.push(h); return { remove() { sheet.changeHandlers = sheet.changeHandlers.filter((x) => x !== h); } }; },
    },
  };
}

// Installs globalThis.Excel and globalThis.Office backed by `wb`.
export function installFakeOffice(wb) {
  const context = {
    workbook: {
      worksheets: {
        getItemOrNullObject(name) {
          const s = wb.sheets.get(name);
          return s ? makeSheetProxy(wb, s) : { isNullObject: true, load() { return this; } };
        },
      },
      names: {
        getItemOrNullObject(name) {
          const n = wb.names.get(name);
          if (!n) return { isNullObject: true };
          return { isNullObject: false, getRange: () => makeRange(wb, wb.sheets.get(n.sheet), n.row, n.col, n.rows, 1) };
        },
      },
      getActiveCell() {
        const s = wb.sheets.get(wb.active.sheet) || [...wb.sheets.values()][0];
        return makeRange(wb, s, wb.active.row, wb.active.col, 1, 1);
      },
    },
    sync: async () => {},
  };
  globalThis.Excel = {
    run: async (a, b) => (typeof a === 'function' ? a(context) : b(context)),
  };
  globalThis.Office = {
    EventType: { DocumentSelectionChanged: 'documentSelectionChanged' },
    AsyncResultStatus: { Succeeded: 'succeeded' },
    HostType: { Excel: 'Excel' },
    onReady: (cb) => cb({ host: 'Excel' }),
    context: {
      document: {
        addHandlerAsync(type, h) { wb.selectionHandlers.push(h); },
        settings: {
          get: (k) => (wb.settings.has(k) ? wb.settings.get(k) : null),
          set: (k, v) => wb.settings.set(k, v),
          remove: (k) => wb.settings.delete(k),
          saveAsync: (cb) => cb({ status: 'succeeded' }),
        },
      },
    },
  };
}

// A workbook shaped like the template: kalkulace with order lines C34:C83
// (column A = "Vše") and produkty filled from `products`.
export function templateWorkbook(products) {
  const wb = new FakeWorkbook();
  const k = wb.addSheet('kalkulace');
  wb.addSheet('produkty');
  for (let r = 33; r <= 82; r++) k.set(r, 0, 'Vše');
  wb.names.set('ProductEntry', { sheet: 'kalkulace', row: 33, col: 2, rows: 50 });
  const p = wb.sheets.get('produkty');
  ['Kategorie', '', '', 'Cislo_zbozi2', 'Nazev_sortimentu', '', '', '', 'Cena_mj', 'Mj'].forEach((h, c) => p.set(0, c, h));
  products.forEach((x, i) => {
    p.cells.set(`${i + 1},0`, x.category);
    p.cells.set(`${i + 1},3`, x.code);
    p.cells.set(`${i + 1},4`, x.name);
    p.cells.set(`${i + 1},8`, x.price);
    p.cells.set(`${i + 1},9`, x.unit);
  });
  wb.select('kalkulace', 0, 0);
  return wb;
}
