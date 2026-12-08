// A small in-memory stand-in for the parts of Office.js that web/workbook.js
// uses, so the add-in can be tested without Excel: by test/workbook.test.mjs
// under Node and by dev/demo.html in a browser. Reads and writes happen at
// once instead of at ctx.sync(), which is enough for code that syncs before
// it reads.

export class FakeSheet {
  constructor(name) {
    this.name = name;
    this.cells = new Map();          // "r,c" (0-based) -> value
    this.formulaCells = new Map();   // "r,c" -> "=..." (their value reads as '')
    this.changeHandlers = [];
  }
  setFormula(r, c, f) { this.formulaCells.set(`${r},${c}`, f); }
  formula(r, c) { return this.formulaCells.has(`${r},${c}`) ? this.formulaCells.get(`${r},${c}`) : this.get(r, c); }
  get(r, c) { return this.cells.has(`${r},${c}`) ? this.cells.get(`${r},${c}`) : ''; }
  set(r, c, v) {
    // Like typing: a leading apostrophe stores the rest as text.
    let val = v;
    this.formulaCells.delete(`${r},${c}`);         // typing over a formula replaces it
    if (typeof v === 'string' && v.startsWith("'")) val = v.slice(1);
    else if (typeof v === 'string' && /^-?\d+([.]\d+)?$/.test(v)) val = Number(v);
    if (val === '' || val === null) this.cells.delete(`${r},${c}`); else this.cells.set(`${r},${c}`, val);
  }
  lastRow() {
    let max = -1;
    for (const k of [...this.cells.keys(), ...this.formulaCells.keys()]) max = Math.max(max, Number(k.split(',')[0]));
    return max;
  }
}

export class FakeWorkbook {
  constructor() {
    this.sheets = new Map();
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
    get formulas() {
      return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => sheet.formula(row + i, col + j)));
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

// Fills `sheet` like the kalkulace tab: the header (Kategorie | kód | popis |
// ceníková cena) on 0-based row `header`, a units row, then `count` order
// lines with "Vše" in A and a price formula in D.
export function addOrderTable(sheet, header = 31, count = 50) {
  ['Kategorie', 'kód', 'popis', 'ceníková cena', 'můj rabat'].forEach((h, c) => sheet.set(header, c, h));
  sheet.set(header + 1, 3, 'Kč');
  for (let r = header + 2; r < header + 2 + count; r++) {
    sheet.set(r, 0, 'Vše');
    sheet.setFormula(r, 3, `=IF($AI${r + 1}="","",1)`);
    sheet.setFormula(r, 4, `=IF($AI${r + 1}="","",0.2)`);
  }
}

// A workbook shaped like the template: kalkulace with 50 order lines on rows
// 34-83 and produkty filled from `products`.
export function templateWorkbook(products, { catalog = 'produkty', order = 'kalkulace' } = {}) {
  const wb = new FakeWorkbook();
  addOrderTable(wb.addSheet(order));
  wb.addSheet(catalog);
  const p = wb.sheets.get(catalog);
  ['Kategorie', '', '', 'Cislo_zbozi2', 'Nazev_sortimentu', '', '', '', 'Cena_mj', 'Mj'].forEach((h, c) => p.set(0, c, h));
  products.forEach((x, i) => {
    p.cells.set(`${i + 1},0`, x.category);
    p.cells.set(`${i + 1},3`, x.code);
    p.cells.set(`${i + 1},4`, x.name);
    p.cells.set(`${i + 1},8`, x.price);
    p.cells.set(`${i + 1},9`, x.unit);
  });
  wb.select(order, 0, 0);
  return wb;
}
