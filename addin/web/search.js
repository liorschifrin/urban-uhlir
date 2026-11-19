// Product search for the task pane. Pure functions, no Office.js, so the
// tests in ../test can run them under Node.

export const ALL_CATEGORIES = 'Vše';

// Lower-case, strip accents, and write numbers the same way in the catalog
// and in the query: "2800 × 2070" -> "2800x2070", "9.5" -> "9,5", "32 mm" -> "32mm".
export function normalize(s) {
  return String(s ?? '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/ß/g, 'ss').replace(/ł/g, 'l').replace(/ø/g, 'o').replace(/đ/g, 'd')
    .replace(/[×✕]/g, 'x')
    .replace(/(\d)\s*[x*]\s*(?=\d)/g, '$1x')
    .replace(/(\d)\.(?=\d)/g, '$1,')
    .replace(/(\d)\s+(mm|cm|m|kg|g|ks|l)(?![a-z0-9])/g, '$1$2')
    .replace(/\s+/g, ' ')
    .trim();
}

// Query -> keywords. Punctuation at the edges of a word is dropped ("závěs," -> "zaves"),
// inside it is kept ("6,3x14").
export function tokenize(query) {
  return normalize(query)
    .split(' ')
    .map((t) => t.replace(/^[^a-z0-9]+|[^a-z0-9°%]+$/g, ''))
    .filter(Boolean);
}

// "" or "Vše" = no category filter; otherwise the normalized name.
export function categoryKey(category) {
  const k = normalize(category);
  return k === normalize(ALL_CATEGORIES) ? '' : k;
}

// rows: [{category, code, name, price, unit}] as read from the produkty sheet.
export function buildIndex(rows) {
  const items = [];
  const vocab = new Set();
  rows.forEach((r) => {
    const name = String(r.name ?? '').trim();
    const codeText = r.code == null ? '' : String(r.code).trim();
    if (!name && !codeText) return;
    const nameKey = normalize(name);
    const codeKey = normalize(codeText);
    for (const w of nameKey.split(/[^a-z]+/)) if (w.length >= 3) vocab.add(w);
    items.push({
      i: items.length,
      name,
      code: r.code,
      codeText,
      price: r.price,
      unit: String(r.unit ?? '').trim(),
      category: String(r.category ?? '').trim(),
      catKey: normalize(r.category),
      nameKey,
      codeKey,
      key: nameKey + ' ' + codeKey,
    });
  });
  return { items, vocab: [...vocab] };
}

// Edit distance (adjacent swaps count as one) between `a` and the closest
// prefix of `b`, or Infinity when it is above `max`. "zavse" vs "zavesny" = 1.
export function prefixDistance(a, b, max) {
  const m = a.length;
  const n = Math.min(b.length, m + max);
  if (n < m - max) return Infinity;
  let prev2 = null;
  let prev = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    const cur = [i];
    let rowMin = i;
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      let d = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost);
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) d = Math.min(d, prev2[j - 2] + 1);
      cur[j] = d;
      if (d < rowMin) rowMin = d;
    }
    if (rowMin > max) return Infinity;
    prev2 = prev;
    prev = cur;
  }
  let best = Infinity;
  for (let j = Math.max(0, m - max); j <= n; j++) best = Math.min(best, prev[j]);
  return best <= max ? best : Infinity;
}

// Catalog words close to a mistyped keyword (only words of 4+ letters).
export function fuzzyAlternatives(token, vocab, limit = 30) {
  if (token.length < 4 || !/^[a-z]+$/.test(token)) return [];
  const max = token.length >= 7 ? 2 : 1;
  const found = [];
  for (const w of vocab) {
    if (w.length < token.length - max || w.startsWith(token)) continue;
    const d = prefixDistance(token, w, max);
    if (d !== Infinity) found.push([d, w]);
  }
  found.sort((x, y) => x[0] - y[0] || x[1].length - y[1].length);
  return found.slice(0, limit).map((x) => x[1].slice(0, token.length + max));
}

function isWordStart(s, p) {
  return p === 0 || !/[a-z0-9]/.test(s[p - 1]);
}

// Score one product for the keywords; null when a keyword is missing.
// alts[t] = fuzzy alternatives for keyword t, or null for an exact-only search.
function scoreItem(item, tokens, alts) {
  let score = 0;
  let fuzzy = false;
  for (let t = 0; t < tokens.length; t++) {
    const tok = tokens[t];
    if (item.codeKey === tok) { score += 1000; continue; }
    if (item.codeKey.startsWith(tok)) { score += 300; continue; }
    const p = item.key.indexOf(tok);
    if (p >= 0) {
      score += isWordStart(item.key, p) ? 20 : 5;
      continue;
    }
    const a = alts && alts[t];
    if (a && a.some((w) => item.nameKey.includes(w))) { score += 2; fuzzy = true; continue; }
    return null;
  }
  // Tiers keep the order predictable: exact code, code prefix, name starts with
  // the first keyword, other matches, typo matches.
  const first = tokens[0];
  let tier = 1;
  if (item.codeKey === first) tier = 4;
  else if (item.codeKey.startsWith(first)) tier = 3;
  else if (item.nameKey.startsWith(first)) tier = 2;
  if (fuzzy) tier = 0;
  return { tier, score, fuzzy };
}

// Returns {total, items: [{item, fuzzy}], fuzzyUsed, inCategory}.
// opts: category (from column A), recent (array of codes, newest first),
//       limit (rows returned), fuzzyBelow (try typo matches when fewer exact hits).
export function search(index, query, opts = {}) {
  const { category = '', recent = [], limit = 100, fuzzyBelow = 5 } = opts;
  const tokens = tokenize(query);
  const catKey = categoryKey(category);
  const pool = catKey ? index.items.filter((it) => it.catKey === catKey) : index.items;
  const recentRank = new Map(recent.map((c, n) => [String(c), n]));

  if (tokens.length === 0) {
    const items = recent
      .map((c) => pool.find((it) => it.codeText === String(c)))
      .filter(Boolean)
      .slice(0, limit)
      .map((item) => ({ item, fuzzy: false }));
    return { total: items.length, items, fuzzyUsed: false, inCategory: pool.length, tokens };
  }

  const run = (alts) => {
    const hits = [];
    for (const item of pool) {
      const s = scoreItem(item, tokens, alts);
      if (s) {
        const r = recentRank.get(item.codeText);
        if (r !== undefined) s.score += 50 - r;
        hits.push({ item, ...s });
      }
    }
    return hits;
  };

  let hits = run(null);
  let fuzzyUsed = false;
  if (hits.length < fuzzyBelow) {
    const alts = tokens.map((t) => fuzzyAlternatives(t, index.vocab));
    if (alts.some((a) => a.length)) {
      hits = run(alts);
      fuzzyUsed = hits.some((h) => h.fuzzy);
    }
  }
  hits.sort((a, b) => b.tier - a.tier || b.score - a.score || a.item.i - b.item.i);
  return {
    total: hits.length,
    items: hits.slice(0, limit).map((h) => ({ item: h.item, fuzzy: h.fuzzy })),
    fuzzyUsed,
    inCategory: pool.length,
    tokens,
  };
}

// Split `text` into [{text, hit}] parts so keywords can be highlighted.
// Accents are folded one character at a time, so positions match the original.
export function highlight(text, tokens) {
  const folded = [...text].map((c) => c.normalize('NFD')[0].toLowerCase()).join('');
  const marks = new Array(folded.length).fill(false);
  for (const t of tokens) {
    if (!t) continue;
    let p = folded.indexOf(t);
    while (p >= 0) {
      for (let k = p; k < p + t.length; k++) marks[k] = true;
      p = folded.indexOf(t, p + t.length);
    }
  }
  const chars = [...text];
  const parts = [];
  chars.forEach((c, k) => {
    const last = parts[parts.length - 1];
    if (last && last.hit === marks[k]) last.text += c;
    else parts.push({ text: c, hit: marks[k] });
  });
  return parts;
}

// Value to write into column B. A code stored as text that looks like a
// number ("09461") gets an apostrophe so Excel keeps it text and MATCH finds it.
export function codeCellValue(code) {
  if (typeof code === 'number') return code;
  const s = String(code ?? '').trim();
  return /^[+-]?\d+([.,]\d+)?$/.test(s) || /^[=+\-@]/.test(s) ? "'" + s : s;
}

// Value to write into column C: never let a name start a formula.
export function nameCellValue(name) {
  const s = String(name ?? '');
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

export function formatPrice(price) {
  if (typeof price === 'number') {
    return price.toLocaleString('cs-CZ', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  return String(price ?? '').trim();
}
