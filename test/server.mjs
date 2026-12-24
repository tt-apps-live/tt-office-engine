// Motor dosyalarını ve test sayfasını yalıtılmış (COOP/COEP) ve CSP'li olarak sunan küçük sunucu.
// Kullanım: node server.mjs <motor-dizini> <port> [strict|lab]
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const [engineDir, port = '8123', cspMode = 'strict'] = process.argv.slice(2);
const pageDir = path.join(path.dirname(fileURLToPath(import.meta.url)), 'page');
// strict: TT Studio'nun ürün kuralı (eval yok). lab: araştırma laboratuvarındaki gevşek kural, yalnız karşılaştırma için.
const CSP = {
  strict: "default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self'; img-src 'self' blob: data:; font-src 'self'; connect-src 'self' blob:; worker-src 'self' blob:; base-uri 'none'; frame-ancestors 'none'; form-action 'none'; object-src 'none'",
  lab: "default-src 'none'; script-src 'self' 'wasm-unsafe-eval' 'unsafe-eval' blob:; style-src 'self'; img-src 'self' blob: data:; font-src 'self'; connect-src 'self' blob:; worker-src 'self' blob:; base-uri 'none'; frame-ancestors 'none'; form-action 'none'; object-src 'none'",
}[cspMode];
if (!CSP) throw new Error('csp: strict veya lab');
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.wasm': 'application/wasm', '.data': 'application/octet-stream', '.json': 'application/json', '.metadata': 'application/json' };

http.createServer((req, res) => {
  const url = new URL(req.url, 'http://x');
  const name = path.basename(decodeURIComponent(url.pathname)) || 'index.html';
  let file = path.join(pageDir, name);
  if (!fs.existsSync(file)) file = path.join(engineDir, name);
  if (!fs.existsSync(file) || !fs.statSync(file).isFile()) { res.writeHead(404).end(); return; }
  res.writeHead(200, {
    'Content-Type': TYPES[path.extname(file)] || 'application/octet-stream',
    'Content-Length': fs.statSync(file).size,
    'Content-Security-Policy': CSP,
    'Cross-Origin-Opener-Policy': 'same-origin',
    'Cross-Origin-Embedder-Policy': 'require-corp',
    'Cross-Origin-Resource-Policy': 'same-origin',
    'Cache-Control': name === 'index.html' ? 'no-cache' : 'public, max-age=31536000, immutable',
  });
  fs.createReadStream(file).pipe(res);
}).listen(Number(port), '127.0.0.1', () => console.log(`http://127.0.0.1:${port}/ (${cspMode})`));
