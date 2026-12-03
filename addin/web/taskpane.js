// Task pane UI: a search box and a result list. Click a result, or pick it
// with the arrow keys and Enter, and it goes into the order sheet.
/* global Office */
import {
  buildIndex, search, highlight, codeCellValue, nameCellValue, formatPrice,
} from './search.js';
import * as wb from './workbook.js';

const RECENT_KEY = 'demos-search.recent';
const MAX_RECENT = 20;
const MAX_SHOWN = 100;

const $ = (id) => document.getElementById(id);
const els = { q: $('q'), target: $('target'), status: $('status'), results: $('results') };

let index = { items: [], vocab: [] };
let target = null;                 // from wb.getTarget()
let shown = [];                    // items in the list, in order
let active = 0;
let busy = false;
let stale = false;                 // produkty changed and the reload hasn't finished
let catalogGen = 0;                // bumped on every produkty change; only the latest reload counts
let reloadError = '';              // why the last reload failed (it is retried)
let reloadTimer = null;
let targetTimer = null;

const store = {
  get(key, fallback) {
    try { const v = localStorage.getItem(key); return v === null ? fallback : JSON.parse(v); } catch { return fallback; }
  },
  set(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch { /* private mode: not remembered */ }
  },
};
let recent = store.get(RECENT_KEY, []);

function setStatus(text, isError = false) {
  els.status.textContent = text;
  els.status.classList.toggle('error', isError);
}

const fmt = (n) => n.toLocaleString('en-US');

// ---- catalog ----------------------------------------------------------------
async function reloadCatalog() {
  const gen = catalogGen;
  setStatus('Loading price list…');
  try {
    const rows = await wb.loadCatalog((done, total) => setStatus(`Loading price list… ${fmt(done)} / ${fmt(total)}`));
    if (gen !== catalogGen) return;              // produkty changed again meanwhile: the next reload wins
    index = buildIndex(rows);
    stale = false;
    reloadError = '';
    runSearch();
    if (index.items.length === 0) setStatus('The produkty sheet is empty.', true);
  } catch (e) {
    if (gen !== catalogGen) return;
    reloadError = e.message || String(e);
    setStatus(`Couldn't read the price list: ${reloadError} Trying again…`, true);
    clearTimeout(reloadTimer);
    reloadTimer = setTimeout(reloadCatalog, 5000);   // a failed reload is retried, never left stuck
  }
}

function scheduleReload() {
  stale = true;                                    // old results may hold old codes
  catalogGen += 1;
  setStatus('The price list changed. Reloading…');
  clearTimeout(reloadTimer);
  reloadTimer = setTimeout(reloadCatalog, 1500);   // a paste fires many change events
}

// ---- target row -------------------------------------------------------------
async function refreshTarget() {
  try {
    target = await wb.getTarget();
  } catch (e) {
    target = null;
    els.target.innerHTML = '';
    els.target.append(span(e.message || String(e), 'warn'));
    return;
  }
  renderTarget();
}

function scheduleTarget() {
  clearTimeout(targetTimer);
  targetTimer = setTimeout(refreshTarget, 150);
}

function renderTarget() {
  els.target.innerHTML = '';
  if (!target) return;
  if (target.row === null) {
    els.target.append(span('All order rows are filled.', 'warn'));
    return;
  }
  els.target.append('Goes into row ', bold(String(target.row + 1)));
  if (target.filled) els.target.append(span(' (replaces what is there)', 'warn'));
}

// ---- search & list ----------------------------------------------------------
function runSearch() {
  const r = search(index, els.q.value, { recent, limit: MAX_SHOWN });
  shown = r.items.map((h) => h.item);
  renderResults(r);
  if (index.items.length === 0 || busy) return;
  if (!r.tokens.length) {
    setStatus(shown.length ? 'Recently picked' : `${fmt(index.items.length)} products. Type a name or code.`);
  } else if (r.total === 0) {
    setStatus('Nothing found');
  } else {
    setStatus(r.total > shown.length ? `${fmt(r.total)} found, showing the first ${shown.length}` : `${fmt(r.total)} found`);
  }
}

function renderResults(r) {
  const ul = els.results;
  ul.innerHTML = '';
  r.items.forEach((h, k) => {
    const it = h.item;
    const li = document.createElement('li');
    li.id = `opt-${k}`;
    li.setAttribute('role', 'option');
    li.dataset.k = k;

    const name = document.createElement('div');
    name.className = 'name' + (h.fuzzy ? ' fuzzy' : '');
    for (const part of highlight(it.name, r.tokens)) {
      if (part.hit) { const m = document.createElement('mark'); m.textContent = part.text; name.append(m); } else name.append(part.text);
    }
    const price = document.createElement('div');
    price.className = 'price';
    const p = formatPrice(it.price);
    price.textContent = p ? `${p} Kč${it.unit ? ' / ' + it.unit : ''}` : it.unit;

    const code = document.createElement('div');
    code.className = 'meta';
    code.append(Object.assign(document.createElement('code'), { textContent: it.codeText }));

    li.append(name, price, code);
    li.addEventListener('click', () => pick(it));
    li.addEventListener('mousemove', () => { if (active !== k) setActive(k, false); });
    ul.append(li);
  });
  setActive(0, false);
  ul.scrollTop = 0;
}

function setActive(k, scroll = true) {
  const items = els.results.children;
  if (!items.length) { els.q.removeAttribute('aria-activedescendant'); return; }
  active = Math.max(0, Math.min(items.length - 1, k));
  for (const li of items) li.classList.toggle('active', Number(li.dataset.k) === active);
  els.q.setAttribute('aria-activedescendant', `opt-${active}`);
  if (scroll) items[active].scrollIntoView({ block: 'nearest' });
}

// ---- writing ----------------------------------------------------------------
async function pick(it) {
  if (busy) return;
  if (stale) {
    setStatus(reloadError ? `Couldn't read the price list: ${reloadError} Trying again…`
      : 'The price list is reloading. Try again in a moment.', true);
    return;
  }
  if (!target || target.row === null) {            // no target shown yet (or no free row): look again first
    await refreshTarget();
    if (target && target.row !== null) setStatus('Check the row shown above, then pick again.', true);
    else if (target) setStatus('Nowhere to insert: all order rows are filled.', true);
    return;
  }
  busy = true;
  try {
    const expected = { row: target.row, filled: target.filled };
    const res = await wb.writeProducts([it], (p) => ({ code: codeCellValue(p.code), name: nameCellValue(p.name) }), true, expected);
    if (res.changed) {
      busy = false;
      await refreshTarget();
      setStatus('The selected row changed. Check the row shown above and pick again.', true);
      return;
    }
    if (!res.written) { setStatus('Nowhere to insert: all order rows are filled.', true); return; }
    recent = [it.codeText, ...recent.filter((c) => c !== it.codeText)].slice(0, MAX_RECENT);
    store.set(RECENT_KEY, recent);
    els.q.value = '';
    busy = false;
    runSearch();
    await refreshTarget();
    setStatus(`Inserted into row ${res.rows[0] + 1}: ${it.name}`);
  } catch (e) {
    setStatus('Writing failed: ' + (e.message || e), true);
  } finally {
    busy = false;
    els.q.focus();
  }
}

// ---- keyboard ---------------------------------------------------------------
function onKey(e) {
  switch (e.key) {
    case 'ArrowDown': setActive(active + 1); break;
    case 'ArrowUp': setActive(active - 1); break;
    case 'PageDown': setActive(active + 10); break;
    case 'PageUp': setActive(active - 10); break;
    case 'Enter':
      if (!shown[active]) return;
      pick(shown[active]);
      break;
    case 'Escape':
      if (!els.q.value) return;
      els.q.value = '';
      runSearch();
      break;
    default: return;
  }
  e.preventDefault();
}

// ---- start ------------------------------------------------------------------
function span(text, cls) { const s = document.createElement('span'); s.className = cls; s.textContent = text; return s; }
function bold(text) { const b = document.createElement('b'); b.textContent = text; return b; }

async function start() {
  els.q.addEventListener('input', runSearch);
  els.q.addEventListener('keydown', onKey);
  els.q.focus();
  // Watch for changes first, so an edit made while the first read runs isn't missed.
  try {
    await wb.onCatalogChanged(scheduleReload);
    wb.onSelectionChanged(scheduleTarget);
  } catch (e) {
    setStatus('Watching for changes failed: ' + (e.message || e), true);
  }
  await Promise.all([reloadCatalog(), refreshTarget()]);
}

// dev/demo.html puts this pane next to a fake workbook and installs a fake Office.
if (window.demoWorkbook) {
  start();
} else {
  Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) start();
    else setStatus('This add-in only works in Excel.', true);
  });
}
