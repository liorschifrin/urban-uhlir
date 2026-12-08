// The pane's texts in Czech and English. Czech is the default; the choice is
// remembered on this computer.
export const LANGUAGES = { cs: 'Čeština', en: 'English' };
const LANG_KEY = 'uu.lang';

const TEXT = {
  title: ['Hledání produktů', 'Product Search'],
  searchPlaceholder: ['Hledat název nebo kód…', 'Search name or code…'],
  searchLabel: ['Hledat produkty', 'Search products'],
  resultsLabel: ['Nalezené produkty', 'Products found'],
  hint: ['Klikněte na produkt, nebo ↑ ↓ a Enter · Esc smaže hledání',
    'Click a product, or use ↑ ↓ and Enter · Esc clears'],
  loading: ['Načítám…', 'Loading…'],
  loadingList: ['Načítám ceník…', 'Loading price list…'],
  loadingProgress: ['Načítám ceník… {done} / {total}', 'Loading price list… {done} / {total}'],
  emptyList: ['List „{sheet}“ je prázdný.', 'The “{sheet}” tab is empty.'],
  readFailed: ['Ceník se nepodařilo načíst: {error} Zkouším to znovu…',
    'Couldn\'t read the price list: {error} Trying again…'],
  listChanged: ['Ceník se změnil. Načítám ho znovu…', 'The price list changed. Reloading…'],
  reloading: ['Ceník se právě načítá. Zkuste to za chvíli.', 'The price list is reloading. Try again in a moment.'],
  watchFailed: ['Sledování změn se nezdařilo: {error}', 'Watching for changes failed: {error}'],
  allFilled: ['Všechny řádky pro produkty jsou vyplněné.', 'All order rows are filled.'],
  goesInto: ['Vloží se do řádku ', 'Goes into row '],
  replaces: [' (nahradí, co tam je)', ' (replaces what is there)'],
  recent: ['Naposledy vybrané', 'Recently picked'],
  typeHint: ['Produktů v ceníku: {n}. Napište název nebo kód.', '{n} products. Type a name or code.'],
  nothing: ['Nic nenalezeno', 'Nothing found'],
  found: ['Nalezeno: {n}', '{n} found'],
  foundMore: ['Nalezeno: {n}, zobrazeno prvních {shown}', '{n} found, showing the first {shown}'],
  checkRow: ['Zkontrolujte řádek uvedený nahoře a vyberte znovu.', 'Check the row shown above, then pick again.'],
  rowChanged: ['Vybraný řádek se změnil. Zkontrolujte řádek uvedený nahoře a vyberte znovu.',
    'The selected row changed. Check the row shown above and pick again.'],
  nowhere: ['Není kam vložit: všechny řádky pro produkty jsou vyplněné.',
    'Nowhere to insert: all order rows are filled.'],
  inserted: ['Vloženo do řádku {row}: {name}', 'Inserted into row {row}: {name}'],
  writeFailed: ['Zápis se nezdařil: {error}', 'Writing failed: {error}'],
  onlyExcel: ['Tento doplněk funguje jen v Excelu.', 'This add-in only works in Excel.'],
  settings: ['Nastavení', 'Settings'],
  language: ['Jazyk', 'Language'],
  catalogSheet: ['List s ceníkem', 'Price list tab'],
  orderSheet: ['List s kalkulací', 'Order tab'],
  save: ['Uložit', 'Save'],
  saved: ['Uloženo.', 'Saved.'],
  saveFailed: ['Uložení se nezdařilo: {error}', 'Saving failed: {error}'],
  // WorkbookError codes
  noCatalogSheet: ['V sešitu není list „{sheet}“. Název listu změníte v Nastavení (⚙).',
    'The workbook has no tab named “{sheet}”. Change the tab name in Settings (⚙).'],
  noOrderSheet: ['V sešitu není list „{sheet}“. Název listu změníte v Nastavení (⚙).',
    'The workbook has no tab named “{sheet}”. Change the tab name in Settings (⚙).'],
  noHeader: ['Na listu „{sheet}“ chybí záhlaví „kód“ a „popis“ vedle sebe.',
    'The “{sheet}” tab has no “kód” and “popis” header cells side by side.'],
  noOrderRows: ['Na listu „{sheet}“ nejsou pod záhlavím řádky pro produkty (řádky se vzorcem ceny).',
    'The “{sheet}” tab has no order rows (rows with a price formula) under its header.'],
};

let lang = 'cs';
try {
  const saved = localStorage.getItem(LANG_KEY);
  if (saved in LANGUAGES) lang = saved;
} catch { /* storage blocked: Czech */ }

export const getLang = () => lang;

export function setLang(value) {
  if (!(value in LANGUAGES)) return;
  lang = value;
  try { localStorage.setItem(LANG_KEY, value); } catch { /* not remembered */ }
}

export function t(key, values = {}) {
  const pair = TEXT[key];
  if (!pair) return key;
  return pair[lang === 'cs' ? 0 : 1].replace(/\{(\w+)\}/g, (m, name) => (name in values ? String(values[name]) : m));
}

// An error as text for the user: a WorkbookError in their language, anything else as it is.
export function errorText(e) {
  if (e && e.code && TEXT[e.code]) return t(e.code, { sheet: e.sheet });
  return (e && e.message) || String(e);
}

export const formatCount = (n) => n.toLocaleString(lang === 'cs' ? 'cs-CZ' : 'en-US');
