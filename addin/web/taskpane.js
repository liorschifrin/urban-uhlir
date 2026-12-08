// Task pane UI: a search box and a result list. Click a result, or pick it
// with the arrow keys and Enter, and it goes into the order sheet.
/* global Office */
import {
  buildIndex, search, highlight, codeCellValue, nameCellValue, formatPrice,
} from './search.js';
import * as wb from './workbook.js';
import { LANGUAGES, getLang, setLang, t, errorText, formatCount as fmt } from './i18n.js';

const RECENT_KEY = 'demos-search.recent';
const MAX_RECENT = 20;
const MAX_SHOWN = 100;

const $ = (id) => document.getElementById(id);
const els = {
  q: $('q'), target: $('target'), status: $('status'), results: $('results'), hint: $('hint'),
  gear: $('gear'), settings: $('settings'), lang: $('lang'), catalogSheet: $('catalogSheet'),
  orderSheet: $('orderSheet'), save: $('saveSettings'), note: $('settingsNote'),
};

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
let targetError = null;            // why the target row couldn't be found
let stopWatching = () => {};       // removes the price-list change handler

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

// ---- catalog ----------------------------------------------------------------
async function reloadCatalog() {
  const gen = catalogGen;
  setStatus(t('loadingList'));
  try {
    const rows = await wb.loadCatalog((done, total) => setStatus(t('loadingProgress', { done: fmt(done), total: fmt(total) })));
    if (gen !== catalogGen) return;              // produkty changed again meanwhile: the next reload wins
    index = buildIndex(rows);
    stale = false;
    reloadError = '';
    runSearch();
    if (index.items.length === 0) setStatus(t('emptyList', { sheet: wb.getSheetNames().catalog }), true);
  } catch (e) {
    if (gen !== catalogGen) return;
    reloadError = errorText(e);
    stale = true;
    index = buildIndex([]);
    runSearch();
    setStatus(t('readFailed', { error: reloadError }), true);
    clearTimeout(reloadTimer);
    reloadTimer = setTimeout(reloadCatalog, 5000);   // a failed reload is retried, never left stuck
  }
}

function scheduleReload() {
  stale = true;                                    // old results may hold old codes
  catalogGen += 1;
  setStatus(t('listChanged'));
  clearTimeout(reloadTimer);
  reloadTimer = setTimeout(reloadCatalog, 1500);   // a paste fires many change events
}

// ---- target row -------------------------------------------------------------
async function refreshTarget() {
  try {
    target = await wb.getTarget();
    targetError = null;
  } catch (e) {
    target = null;
    targetError = e;
  }
  renderTarget();
}

function scheduleTarget() {
  clearTimeout(targetTimer);
  targetTimer = setTimeout(refreshTarget, 150);
}

function renderTarget() {
  els.target.innerHTML = '';
  if (targetError) { els.target.append(span(errorText(targetError), 'warn')); return; }
  if (!target) return;
  if (target.row === null) {
    els.target.append(span(t('allFilled'), 'warn'));
    return;
  }
  els.target.append(t('goesInto'), bold(String(target.row + 1)));
  if (target.filled) els.target.append(span(t('replaces'), 'warn'));
}

// ---- search & list ----------------------------------------------------------
function runSearch() {
  const r = search(index, els.q.value, { recent, limit: MAX_SHOWN });
  shown = r.items.map((h) => h.item);
  renderResults(r);
  if (index.items.length === 0 || busy) return;
  if (!r.tokens.length) {
    setStatus(shown.length ? t('recent') : t('typeHint', { n: fmt(index.items.length) }));
  } else if (r.total === 0) {
    setStatus(t('nothing'));
  } else {
    setStatus(r.total > shown.length ? t('foundMore', { n: fmt(r.total), shown: shown.length }) : t('found', { n: fmt(r.total) }));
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
    setStatus(reloadError ? t('readFailed', { error: reloadError }) : t('reloading'), true);
    return;
  }
  if (!target || target.row === null) {            // no target shown yet (or no free row): look again first
    await refreshTarget();
    if (target && target.row !== null) setStatus(t('checkRow'), true);
    else if (target) setStatus(t('nowhere'), true);
    return;
  }
  busy = true;
  try {
    const expected = { row: target.row, filled: target.filled, sheetName: target.sheetName };
    const res = await wb.writeProducts([it], (p) => ({ code: codeCellValue(p.code), name: nameCellValue(p.name) }), true, expected);
    if (res.changed) {
      busy = false;
      await refreshTarget();
      setStatus(t('rowChanged'), true);
      return;
    }
    if (!res.written) { setStatus(t('nowhere'), true); return; }
    recent = [it.codeText, ...recent.filter((c) => c !== it.codeText)].slice(0, MAX_RECENT);
    store.set(RECENT_KEY, recent);
    els.q.value = '';
    busy = false;
    runSearch();
    await refreshTarget();
    setStatus(t('inserted', { row: res.rows[0] + 1, name: it.name }));
  } catch (e) {
    setStatus(t('writeFailed', { error: errorText(e) }), true);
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

// ---- language and settings ---------------------------------------------------
function applyLanguage() {
  document.documentElement.lang = getLang();
  document.title = `Urban Uhlíř – ${t('title')}`;
  els.q.placeholder = t('searchPlaceholder');
  els.q.setAttribute('aria-label', t('searchLabel'));
  els.results.setAttribute('aria-label', t('resultsLabel'));
  els.hint.textContent = t('hint');
  els.gear.title = t('settings');
  els.gear.setAttribute('aria-label', t('settings'));
  $('lblLang').textContent = t('language');
  $('lblCatalog').textContent = t('catalogSheet');
  $('lblOrder').textContent = t('orderSheet');
  els.save.textContent = t('save');
  els.note.textContent = '';
}

function toggleSettings() {
  const open = els.settings.hidden;
  if (open) {
    const names = wb.getSheetNames();
    els.catalogSheet.value = names.catalog;
    els.orderSheet.value = names.order;
    els.note.textContent = '';
  }
  els.settings.hidden = !open;
  els.gear.setAttribute('aria-expanded', String(open));
  (open ? els.catalogSheet : els.q).focus();
}

function changeLanguage() {
  setLang(els.lang.value);
  applyLanguage();
  renderTarget();
  if (reloadError) setStatus(t('readFailed', { error: reloadError }), true);
  else runSearch();
}

// The tab names changed: watch and read the tabs now named.
async function saveSettings() {
  // Nothing may be inserted until the tabs now named have been read.
  target = null;
  targetError = null;
  stale = true;
  catalogGen += 1;                 // a price list still being read belongs to the old tabs: ignore it
  clearTimeout(reloadTimer);
  renderTarget();
  try {
    await wb.setSheetNames({ catalog: els.catalogSheet.value, order: els.orderSheet.value });
  } catch (e) {
    els.note.textContent = t('saveFailed', { error: errorText(e) });
    await Promise.all([reloadCatalog(), refreshTarget()]);
    return;
  }
  const names = wb.getSheetNames();
  els.catalogSheet.value = names.catalog;
  els.orderSheet.value = names.order;
  els.note.textContent = t('saved');
  await watchCatalog();
  await Promise.all([reloadCatalog(), refreshTarget()]);
}

async function watchCatalog() {
  try {
    await stopWatching();
  } catch { /* the old tab is gone */ }
  stopWatching = () => {};
  try {
    stopWatching = await wb.onCatalogChanged(scheduleReload);
  } catch (e) {
    setStatus(t('watchFailed', { error: errorText(e) }), true);
  }
}

async function start() {
  for (const [value, label] of Object.entries(LANGUAGES)) els.lang.append(new Option(label, value));
  els.lang.value = getLang();
  applyLanguage();
  els.q.addEventListener('input', runSearch);
  els.q.addEventListener('keydown', onKey);
  els.gear.addEventListener('click', toggleSettings);
  els.lang.addEventListener('change', changeLanguage);
  els.save.addEventListener('click', saveSettings);
  els.q.focus();
  // Watch for changes first, so an edit made while the first read runs isn't missed.
  await watchCatalog();
  wb.onSelectionChanged(scheduleTarget);
  await Promise.all([reloadCatalog(), refreshTarget()]);
}

// dev/demo.html puts this pane next to a fake workbook and installs a fake Office.
if (window.demoWorkbook) {
  start();
} else {
  Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) start();
    else { applyLanguage(); setStatus(t('onlyExcel'), true); }
  });
}
