// Task pane UI: search box, result list, basket.
/* global Office */
import {
  buildIndex, search, highlight, categoryKey, codeCellValue, nameCellValue, formatPrice,
} from './search.js';
import * as excelWorkbook from './workbook.js';

const RECENT_KEY = 'demos-search.recent';
const USE_CATEGORY_KEY = 'demos-search.useCategory';
const MAX_RECENT = 20;
const MAX_SHOWN = 100;

const $ = (id) => document.getElementById(id);
const els = {
  q: $('q'), target: $('target'), useCategory: $('useCategory'), reload: $('reload'),
  status: $('status'), results: $('results'), basket: $('basket'), basketList: $('basketList'),
  basketCount: $('basketCount'), basketClear: $('basketClear'), basketInsert: $('basketInsert'),
  autoOpen: $('autoOpen'),
};

const wb = excelWorkbook;
let index = { items: [], vocab: [] };
let target = null;                 // from wb.getTarget()
let shown = [];                    // items in the list, in order
let active = 0;
let basket = [];
let busy = false;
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

const fmt = (n) => n.toLocaleString('cs-CZ');

// ---- catalog ----------------------------------------------------------------
async function reloadCatalog() {
  els.reload.disabled = true;
  setStatus('Načítám ceník…');
  try {
    const t0 = performance.now();
    const rows = await wb.loadCatalog((done, total) => setStatus(`Načítám ceník… ${fmt(done)} / ${fmt(total)}`));
    index = buildIndex(rows);
    const secs = ((performance.now() - t0) / 1000).toFixed(1);
    runSearch();
    if (index.items.length === 0) setStatus('List produkty je prázdný.', true);
    else if (!els.q.value) setStatus(`${fmt(index.items.length)} produktů načteno (${secs} s)`);
  } catch (e) {
    setStatus(e.message || String(e), true);
  } finally {
    els.reload.disabled = false;
  }
}

function scheduleReload() {
  clearTimeout(reloadTimer);
  reloadTimer = setTimeout(reloadCatalog, 1500);   // a paste fires many change events
}

// ---- target row -------------------------------------------------------------
// Re-runs the search only when the row's category filter changed, so a
// message such as "Vloženo do řádku 35" stays visible.
async function refreshTarget(forceSearch = false) {
  const before = activeCategory();
  try {
    target = await wb.getTarget();
  } catch (e) {
    target = null;
    els.target.innerHTML = '';
    els.target.append(span(e.message || String(e), 'warn'));
    return;
  }
  renderTarget();
  if (!basket.length) els.basket.hidden = true; else renderBasket();
  if (forceSearch || activeCategory() !== before) runSearch();
}

function scheduleTarget() {
  clearTimeout(targetTimer);
  targetTimer = setTimeout(refreshTarget, 150);
}

function activeCategory() {
  if (!target || target.row === null || !els.useCategory.checked) return '';
  return categoryKey(target.category) ? target.category : '';
}

function renderTarget() {
  els.target.innerHTML = '';
  if (!target) return;
  if (target.row === null) {
    els.target.append(span(`Na listu ${target.sheetName} není volný řádek.`, 'warn'));
    return;
  }
  const row = target.row + 1;
  els.target.append(
    target.fromSelection ? 'Vložit do vybraného řádku ' : 'Vložit do prvního volného řádku ',
    bold(String(row)),
  );
  if (target.filled) els.target.append(span(' (přepíše produkt)', 'warn'));
  if (categoryKey(target.category)) {
    els.target.append(' · kategorie ', bold(target.category));
    if (!els.useCategory.checked) els.target.append(' (vypnuto)');
  }
}

// ---- search & list ----------------------------------------------------------
function runSearch() {
  const query = els.q.value;
  const category = activeCategory();
  const r = search(index, query, { category, recent, limit: MAX_SHOWN });
  shown = r.items.map((h) => h.item);
  active = 0;
  renderResults(r, query);
  if (index.items.length === 0 || busy) return;
  if (!r.tokens.length) {
    const scope = category ? `kategorie ${category}: ${fmt(r.inCategory)} produktů` : `${fmt(index.items.length)} produktů`;
    setStatus(shown.length ? `Naposledy vybrané · ${scope}` : `Pište název nebo kód, slova v libovolném pořadí · ${scope}`);
  } else if (r.total === 0) {
    setStatus(category && r.inCategory === 0
      ? `Kategorie „${category}“ nemá v ceníku žádné produkty.`
      : 'Nic nenalezeno' + (category ? ` v kategorii „${category}“` : ''));
  } else {
    let s = `${fmt(r.total)} nalezeno`;
    if (r.total > shown.length) s += `, zobrazeno prvních ${shown.length} – pište dál pro zpřesnění`;
    if (r.fuzzyUsed) s += ' · včetně podobných slov';
    if (category) s += ` · kategorie ${category}`;
    setStatus(s);
  }
}

function renderResults(r, query) {
  const ul = els.results;
  ul.innerHTML = '';
  const frag = document.createDocumentFragment();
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

    const meta = document.createElement('div');
    meta.className = 'meta';
    const code = document.createElement('code');
    code.textContent = it.codeText;
    meta.append(code);
    if (it.category) meta.append(' · ' + it.category);

    const add = document.createElement('button');
    add.type = 'button';
    add.className = 'add';
    add.textContent = '+ košík';
    add.title = 'Přidat do košíku (Shift+Enter)';
    add.addEventListener('click', (e) => { e.stopPropagation(); addToBasket(it); });

    li.append(name, price, meta, add);
    li.addEventListener('click', () => pick(it));
    li.addEventListener('mousemove', () => { if (active !== k) setActive(k, false); });
    frag.append(li);
  });
  ul.append(frag);
  setActive(0, false);
  if (!query && !r.items.length) ul.scrollTop = 0;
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
const cellValues = (it) => ({ code: codeCellValue(it.code), name: nameCellValue(it.name) });

function remember(items) {
  for (const it of items) {
    recent = [it.codeText, ...recent.filter((c) => c !== it.codeText)];
  }
  recent = recent.slice(0, MAX_RECENT);
  store.set(RECENT_KEY, recent);
}

async function pick(it) {
  if (busy) return;
  busy = true;
  try {
    const res = await wb.writeProducts([it], cellValues);
    if (!res.written) { setStatus('Není kam vložit: všechny řádky objednávky jsou plné.', true); return; }
    remember([it]);
    els.q.value = '';
    busy = false;
    await refreshTarget(true);
    setStatus(`Vloženo do řádku ${res.rows[0] + 1}: ${it.name}`);
  } catch (e) {
    setStatus('Zápis se nezdařil: ' + (e.message || e), true);
  } finally {
    busy = false;
    els.q.focus();
  }
}

function addToBasket(it) {
  basket.push(it);
  renderBasket();
  els.q.select();
  els.q.focus();
}

function renderBasket() {
  els.basket.hidden = basket.length === 0;
  els.basketCount.textContent = `(${basket.length})`;
  els.basketList.innerHTML = '';
  basket.forEach((it, k) => {
    const li = document.createElement('li');
    const code = document.createElement('code');
    code.textContent = it.codeText;
    const rm = document.createElement('button');
    rm.type = 'button';
    rm.textContent = '×';
    rm.title = 'Odebrat';
    rm.addEventListener('click', () => { basket.splice(k, 1); renderBasket(); });
    li.append(rm, `${it.name} `, code);
    els.basketList.append(li);
  });
  const free = target ? target.freeRows : 0;
  els.basketInsert.textContent = `Vložit ${basket.length} do volných řádků` + (target ? ` (volných: ${free})` : '');
}

async function insertBasket() {
  if (busy || !basket.length) return;
  busy = true;
  try {
    const res = await wb.writeProducts(basket, cellValues);
    remember(basket.slice(0, res.written));
    const rest = basket.slice(res.written);
    const rows = res.rows.map((r) => r + 1);
    basket = rest;
    els.q.value = '';
    busy = false;
    await refreshTarget(true);
    renderBasket();
    if (rest.length) setStatus(`Vloženo ${res.written}, na ${rest.length} nezbyl volný řádek – zůstávají v košíku.`, true);
    else setStatus(`Vloženo ${res.written} produktů do řádků ${rows[0]}–${rows[rows.length - 1]}.`);
  } catch (e) {
    setStatus('Zápis se nezdařil: ' + (e.message || e), true);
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
      if (e.shiftKey) addToBasket(shown[active]); else pick(shown[active]);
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
  els.useCategory.checked = store.get(USE_CATEGORY_KEY, true);
  els.q.addEventListener('input', runSearch);
  els.q.addEventListener('keydown', onKey);
  els.reload.addEventListener('click', reloadCatalog);
  els.useCategory.addEventListener('change', () => {
    store.set(USE_CATEGORY_KEY, els.useCategory.checked);
    renderTarget();
    runSearch();
    els.q.focus();
  });
  els.basketClear.addEventListener('click', () => { basket = []; renderBasket(); });
  els.basketInsert.addEventListener('click', insertBasket);

  try {
    els.autoOpen.checked = wb.getAutoOpen();
    els.autoOpen.addEventListener('change', () => wb.setAutoOpen(els.autoOpen.checked).catch((e) => setStatus(String(e.message || e), true)));
  } catch {
    els.autoOpen.parentElement.hidden = true;
  }

  els.q.focus();
  await Promise.all([reloadCatalog(), refreshTarget()]);
  try {
    await wb.onCatalogChanged(scheduleReload);
    wb.onSelectionChanged(scheduleTarget);
  } catch (e) {
    setStatus('Sledování změn nefunguje: ' + (e.message || e), true);
  }
}

// dev/demo.html puts this pane next to a fake workbook and installs a fake Office.
if (window.demoWorkbook) {
  start();
} else {
  Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) start();
    else setStatus('Tento doplněk funguje jen v Excelu.', true);
  });
}
