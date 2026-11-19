// Writes a copy of manifest.xml that loads the pane from another address,
// e.g. GitHub Pages:
//   npm run manifest -- https://liorschifrin.github.io/urban-uhlir/
// -> manifest-hosted.xml (give this file to users to sideload)
import { readFileSync, writeFileSync } from 'node:fs';

const base = process.argv[2];
if (!base || !/^https:\/\//.test(base)) {
  console.error('Usage: npm run manifest -- https://<host>/<path>/   (https is required)');
  process.exit(1);
}
const root = base.replace(/\/+$/, '');
const origin = new URL(root).origin;
const src = readFileSync(new URL('../manifest.xml', import.meta.url), 'utf8');
const out = src
  .replace(/<AppDomain>https:\/\/localhost:3000<\/AppDomain>/, `<AppDomain>${origin}</AppDomain>`)
  .replaceAll('https://localhost:3000', root);
const dest = new URL('../manifest-hosted.xml', import.meta.url);
writeFileSync(dest, out);
console.log(`Wrote ${dest.pathname} for ${root}/taskpane.html`);
