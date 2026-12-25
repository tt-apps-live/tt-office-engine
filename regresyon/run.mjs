// Office doğruluk regresyon testi (Writer, Calc, Impress).
// Motoru başsız Chrome'da katı CSP ile açar, regresyon/durumlar.json'daki her belgeyi çevirir ve kayip.py ile
// Microsoft Word'ün ürettiği PDF'in özetine (regresyon/office/*.json) karşı metin, tablo, grafik, görsel ve sayfa
// kaybını denetler. Sayfa sayısı ayrıca bu motorun kayıtlı değeriyle karşılaştırılır; değişirse test düşer.
// Kullanım: node regresyon/run.mjs <motor-dizini> <çıktı-dizini> [writer|calc|impress]
// Her motor yalnız kendi modülünün durumlarını çevirir (varsayılan writer). Office özeti ("office") olmayan durumlar
// yalnız kaynak dosyaya karşı denetlenir; Office PDF'i gelince regresyon/office altına özeti eklenir.
// TT_REG_QUERY ortam değişkeni sayfa adresine eklenir (ör. "&maxmb=320": kayıp denetiminin bellek yetmezliğini yakaladığını sınamak için).
// Chrome yolu CHROME ortam değişkeninden alınır; yoksa @sparticuz/chromium denenir.
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import http from 'node:http';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.dirname(HERE);
const require = createRequire(path.join(ROOT, 'test', 'package.json'));
const puppeteer = require('puppeteer-core');
const [engineDir, outDir, modul = 'writer'] = process.argv.slice(2);
const FILTER = { writer: 'writer_pdf_Export', calc: 'calc_pdf_Export', impress: 'impress_pdf_Export' }[modul];
if (!FILTER) { console.error('modül writer, calc ya da impress olmalı'); process.exit(2); }
if (!engineDir || !outDir) { console.error('kullanım: node regresyon/run.mjs <motor-dizini> <çıktı-dizini>'); process.exit(2); }
fs.mkdirSync(path.join(outDir, 'pdf'), { recursive: true });
const cases = JSON.parse(fs.readFileSync(path.join(HERE, 'durumlar.json'), 'utf8')).filter((c) => (c.modul || 'writer') === modul);

// test/server.mjs ile aynı başlıklar; sayfa dosyaları önce regresyon/page ve regresyon/yazi'dan, sonra test/page'den aranır.
const CSP = "default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self'; img-src 'self' blob: data:; font-src 'self'; connect-src 'self' blob:; worker-src 'self' blob:; base-uri 'none'; frame-ancestors 'none'; form-action 'none'; object-src 'none'";
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.wasm': 'application/wasm', '.json': 'application/json', '.metadata': 'application/json', '.conf': 'application/xml', '.ttf': 'font/ttf' };
const DIRS = [path.join(HERE, 'page'), path.join(HERE, 'yazi'), path.join(ROOT, 'test', 'page'), engineDir];
const server = http.createServer((req, res) => {
  const name = path.basename(decodeURIComponent(new URL(req.url, 'http://x').pathname)) || 'index.html';
  const file = DIRS.map((d) => path.join(d, name)).find((f) => fs.existsSync(f) && fs.statSync(f).isFile());
  if (!file) { res.writeHead(404).end(); return; }
  res.writeHead(200, { 'Content-Type': TYPES[path.extname(file)] || 'application/octet-stream', 'Content-Length': fs.statSync(file).size,
    'Content-Security-Policy': CSP, 'Cross-Origin-Opener-Policy': 'same-origin', 'Cross-Origin-Embedder-Policy': 'require-corp',
    'Cross-Origin-Resource-Policy': 'same-origin', 'Cache-Control': 'no-cache' });
  fs.createReadStream(file).pipe(res);
});
await new Promise((r) => server.listen(0, '127.0.0.1', r));
const origin = `http://127.0.0.1:${server.address().port}`;

let chrome = process.env.CHROME;
if (!chrome) chrome = await (await import(require.resolve('@sparticuz/chromium'))).default.executablePath();
const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'tt-reg-'));
const browser = await puppeteer.launch({ executablePath: chrome, headless: true, userDataDir: profile, protocolTimeout: 900000,
  args: ['--no-sandbox', '--disable-dev-shm-usage'] });
const foreign = []; const cspViolations = [];

async function openEngine(fonts) {
  const page = await browser.newPage();
  await page.setRequestInterception(true);
  page.on('request', (r) => { if (!r.url().startsWith(origin) && !r.url().startsWith('blob:') && !r.url().startsWith('data:')) { foreign.push(r.url()); r.abort(); } else r.continue(); });
  page.on('console', (m) => { if (/Content Security Policy|yazı tipi eklenemedi/.test(m.text())) cspViolations.push(m.text().slice(0, 200)); });
  await page.goto(`${origin}/index.html?driver=1${fonts ? '&fonts=1' : ''}${process.env.TT_REG_QUERY || ''}`);
  await page.evaluate(() => tt.ready);
  return page;
}

const results = []; let failed = 0;
const pages = {};
for (const c of cases) {
  const key = c.yazi ? 'yazi' : 'yok';
  pages[key] ||= await openEngine(c.yazi);
  const src = path.join(HERE, 'belgeler', c.belge);
  const b64 = fs.readFileSync(src).toString('base64');
  const t0 = Date.now();
  const r = await pages[key].evaluate(async (b64, ext, filter) => {
    const bin = Uint8Array.from(atob(b64), (ch) => ch.charCodeAt(0));
    try { const x = await tt.convert(bin, ext, filter, 'pdf'); let s = ''; for (let i = 0; i < x.bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, x.bytes.subarray(i, i + 0x8000)); return { pdf: btoa(s) }; }
    catch (e) { return { err: String(e) }; }
  }, b64, path.extname(c.belge).slice(1), c.suzgec || FILTER);
  const row = { ad: c.ad, ms: Date.now() - t0, sorunlar: [] };
  if (r.err) { row.sorunlar.push('çevrilemedi: ' + r.err); }
  else {
    const pdf = path.join(outDir, 'pdf', c.ad + '.pdf');
    fs.writeFileSync(pdf, Buffer.from(r.pdf, 'base64'));
    const ref = c.office ? ['--ref', path.join(HERE, 'office', c.office)] : [];
    const k = spawnSync('python3', [path.join(HERE, 'kayip.py'), src, pdf, ...ref, '--json'], { encoding: 'utf8' });
    let rep; try { rep = JSON.parse(k.stdout); } catch { rep = { sorunlar: ['kayıp denetimi çalışmadı: ' + (k.stderr || '').slice(0, 200)] }; }
    row.rapor = rep; row.sorunlar.push(...(rep.sorunlar || []));
    if (rep.sayfa && c.beklenen_sayfa != null && rep.sayfa.pdf !== c.beklenen_sayfa)
      row.sorunlar.push(`sayfa sayısı değişti: kayıtlı ${c.beklenen_sayfa}, şimdi ${rep.sayfa.pdf} (Office ${rep.sayfa.office ?? '-'})`);
  }
  if (row.sorunlar.length) failed++;
  results.push(row);
  const m = row.rapor?.metin; const s = row.rapor?.sayfa;
  console.log(`${row.sorunlar.length ? 'DÜŞTÜ' : 'GEÇTİ'}  ${c.ad}: sayfa ${s?.pdf ?? '-'}/${s?.office ?? '-'} (kayıtlı ${c.beklenen_sayfa}), metin %${m ? (100 * m.bulunan_oran).toFixed(1) : '-'}, görsel ${row.rapor?.gorsel?.pdf_farkli ?? '-'}/${row.rapor?.gorsel?.kaynak ?? '-'}, ${row.ms} ms`
    + (row.sorunlar.length ? '\n    ! ' + row.sorunlar.join('\n    ! ') : ''));
}
if (foreign.length) { failed++; console.log('DÜŞTÜ  dış istek: ' + foreign.slice(0, 5).join(', ')); }
if (cspViolations.length) { failed++; console.log('DÜŞTÜ  CSP veya yazı tipi: ' + cspViolations.slice(0, 5).join(' | ')); }
fs.writeFileSync(path.join(outDir, 'sonuc.json'), JSON.stringify({ results, foreign, cspViolations }, null, 1));
console.log(`\n${results.length - results.filter((r) => r.sorunlar.length).length}/${results.length} durum geçti; dış istek ${foreign.length}, CSP ihlali ${cspViolations.length}`);
await browser.close(); server.close(); fs.rmSync(profile, { recursive: true, force: true });
process.exit(failed ? 1 : 0);
