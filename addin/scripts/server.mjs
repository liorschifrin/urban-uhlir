// Serves addin/web at https://localhost:3000 for testing.
// Uses the certificate from `npm run certs` (office-addin-dev-certs), which
// Excel trusts once it is installed. `--http` serves plain http instead
// (for a browser preview of dev/demo.html; Excel itself needs https).
import { createServer as createHttps } from 'node:https';
import { createServer as createHttp } from 'node:http';
import { readFile, stat } from 'node:fs/promises';
import { existsSync, readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { extname, join, normalize, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = fileURLToPath(new URL('..', import.meta.url));
const PORT = Number(process.env.PORT || 3000);
const useHttp = process.argv.includes('--http');
const TYPES = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8',
  '.png': 'image/png', '.json': 'application/json', '.xml': 'application/xml', '.csv': 'text/csv; charset=utf-8',
};

// web/ is the add-in; dev/ (demo page) and ../excel/sample_products.csv are for local previews only.
function resolvePath(urlPath) {
  let decoded;
  try { decoded = decodeURIComponent(urlPath.split('?')[0]); } catch { return null; }   // bad % escape
  const p = normalize(decoded).replace(/^([/\\])+/, '');
  if (p.split(/[/\\]/).includes('..')) return null;
  if (p.startsWith('dev' + sep)) return join(ROOT, p);
  if (p === 'sample_products.csv') return join(ROOT, '..', 'excel', p);
  return join(ROOT, 'web', p || 'taskpane.html');
}

async function handle(req, res) {
  const file = resolvePath(req.url);
  if (!file) { res.writeHead(403).end(); return; }
  try {
    if ((await stat(file)).isDirectory()) throw new Error('dir');
    res.writeHead(200, { 'Content-Type': TYPES[extname(file)] || 'application/octet-stream', 'Cache-Control': 'no-store' });
    res.end(await readFile(file));
  } catch {
    res.writeHead(404, { 'Content-Type': 'text/plain' }).end('Not found');
  }
}

let server;
if (useHttp) {
  server = createHttp(handle);
} else {
  const dir = join(homedir(), '.office-addin-dev-certs');
  const cert = join(dir, 'localhost.crt');
  const key = join(dir, 'localhost.key');
  if (!existsSync(cert) || !existsSync(key)) {
    console.error('No development certificate yet. Run once:  npm run certs');
    process.exit(1);
  }
  server = createHttps({ cert: readFileSync(cert), key: readFileSync(key), ca: readFileSync(join(dir, 'ca.crt')) }, handle);
}
server.listen(PORT, () => {
  const base = `${useHttp ? 'http' : 'https'}://localhost:${PORT}`;
  console.log(`Serving the add-in at ${base}/taskpane.html (demo outside Excel: ${base}/dev/demo.html)`);
  console.log('Leave this running while Excel uses the add-in. Ctrl+C stops it.');
});
