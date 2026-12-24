// Motoru başsız Chrome'da açar; soğuk ve önbellekli başlangıcı, tekli ve toplu dönüşümü, ayrılan WASM belleğini ve
// gerçek RAM'i (sekme sürecinin RSS ve PSS değeri) ayrı ayrı ölçer.
// Kullanım: node run.mjs <motor-dizini> <çıktı-dizini> [strict|lab]
// Chrome yolu CHROME ortam değişkeninden alınır; yoksa @sparticuz/chromium denenir.
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import puppeteer from 'puppeteer-core';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const [engineDir, outDir, cspMode = 'strict'] = process.argv.slice(2);
if (!engineDir || !outDir) { console.error('kullanım: node run.mjs <motor-dizini> <çıktı-dizini> [strict|lab]'); process.exit(2); }
fs.mkdirSync(path.join(outDir, 'pdf'), { recursive: true });
const PORT = 8123 + Math.floor(Math.random() * 500);
const CONVERT_TIMEOUT = 180_000;

let chrome = process.env.CHROME;
if (!chrome) chrome = await (await import('@sparticuz/chromium')).default.executablePath();

const server = spawn(process.execPath, [path.join(HERE, 'server.mjs'), engineDir, String(PORT), cspMode], { stdio: ['ignore', 'pipe', 'inherit'] });
await new Promise((r) => server.stdout.once('data', r));
const origin = `http://127.0.0.1:${PORT}`;

const result = { csp: cspMode, chrome: null, engine: {}, start: {}, single: [], batch: null, security: [], peak: {}, errors: [], csp_violations: [], foreign_requests: [] };
for (const f of ['soffice.wasm', 'soffice.data', 'soffice.js']) {
  const p = path.join(engineDir, f);
  if (fs.existsSync(p)) result.engine[f] = fs.statSync(p).size;
}

// Gerçek RAM: sekmenin (renderer) sürecindeki RSS ve PSS. LibreOffice iş parçacıkları aynı süreçteki Worker'lardır.
function procMem(pid) {
  try {
    const st = fs.readFileSync(`/proc/${pid}/status`, 'utf8');
    const rss = Number(/VmRSS:\s+(\d+)/.exec(st)[1]) * 1024;
    let pss = null;
    try { pss = Number(/Pss:\s+(\d+)/.exec(fs.readFileSync(`/proc/${pid}/smaps_rollup`, 'utf8'))[1]) * 1024; } catch {}
    return { rss, pss };
  } catch { return null; }
}
// Sekmenin süreci: tarayıcıdaki renderer süreçlerinden en çok belleği kullanan (motoru taşıyan) süreç.
async function rendererPid() {
  const s = await browser.target().createCDPSession();
  const info = await s.send('SystemInfo.getProcessInfo');
  await s.detach();
  const r = info.processInfo.filter((p) => p.type === 'renderer').map((p) => p.id);
  let best = r[r.length - 1], bestRss = -1;
  for (const pid of r) { const m = procMem(pid); if (m && m.rss > bestRss) { best = pid; bestRss = m.rss; } }
  return best;
}

const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'tt-profile-'));
const browser = await puppeteer.launch({
  executablePath: chrome,
  headless: true,
  userDataDir: profile,
  args: ['--no-sandbox', '--enable-precise-memory-info', '--disable-dev-shm-usage', '--no-first-run'],
  protocolTimeout: 600_000,
});
result.chrome = await browser.version();

async function openPage(label) {
  const page = await browser.newPage();
  page.on('console', (m) => { const t = m.text(); if (t.startsWith('[lo:err]') || m.type() === 'error') result.errors.push(`${label}: ${t}`.slice(0, 500)); });
  page.on('pageerror', (e) => result.errors.push(`${label} sayfa: ${String(e.message).slice(0, 500)}`));
  page.on('request', (r) => { if (!r.url().startsWith(origin) && !r.url().startsWith('blob:') && !r.url().startsWith('data:')) result.foreign_requests.push(r.url()); });
  const t = Date.now();
  await page.goto(`${origin}/index.html${process.env.TT_EXTERNAL_DRIVER === '1' ? '?driver=1' : ''}`, { waitUntil: 'load', timeout: 300_000 });
  const ctx = { page, pid: await rendererPid(), peak: { rss: 0, pss: 0 } };
  ctx.timer = setInterval(() => { const m = procMem(ctx.pid); if (m) { ctx.peak.rss = Math.max(ctx.peak.rss, m.rss); ctx.peak.pss = Math.max(ctx.peak.pss, m.pss || 0); } }, 100);
  const { timer } = ctx;
  try {
    const readyMs = await Promise.race([
      page.evaluate(() => tt.ready),
      new Promise((_, rej) => setTimeout(() => rej(new Error('motor 300 sn içinde hazır olmadı')), 300_000)),
    ]);
    ctx.pid = await rendererPid();
    const pid = ctx.pid;
    const mem = await page.evaluate(() => tt.memory());
    const now = procMem(pid);
    result.csp_violations.push(...(await page.evaluate(() => tt.log)));
    return Object.assign(ctx, { start: { ready_ms: Math.round(readyMs), wall_ms: Date.now() - t, wasm_bytes: mem.wasmBytes, js_heap: mem.jsHeap, rss: now?.rss, pss: now?.pss } });
  } catch (e) {
    clearInterval(timer);
    result.csp_violations.push(...(await page.evaluate(() => (window.tt ? tt.log : [])).catch(() => [])));
    throw e;
  }
}

function pdfPages(buf) { return (Buffer.from(buf).toString('latin1').match(/\/Type\s*\/Page(?![s\w])/g) || []).length; }

async function convertFile(ctx, file, label) {
  const ext = path.extname(file).slice(1);
  const bytes = fs.readFileSync(file);
  const t = Date.now();
  const res = await Promise.race([
    ctx.page.evaluate(async (b64, ext, filter) => {
      const bin = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
      try {
        const r = await tt.convert(bin, ext, filter, 'pdf');
        let s = ''; const out = r.bytes; for (let i = 0; i < out.length; i += 0x8000) s += String.fromCharCode.apply(null, out.subarray(i, i + 0x8000));
        return { ok: true, ms: r.ms, b64: btoa(s), mem: tt.memory() };
      } catch (e) { return { ok: false, error: String(e.message || e), mem: tt.memory() }; }
    }, bytes.toString('base64'), ext, FILTER),
    new Promise((r) => setTimeout(() => r({ ok: false, error: 'zaman aşımı', timeout: true }), CONVERT_TIMEOUT)),
  ]);
  const m = procMem(ctx.pid);
  const row = { file: path.basename(file), ok: res.ok, ms: Math.round(res.ms ?? (Date.now() - t)), error: res.error, wasm_bytes: res.mem?.wasmBytes, rss: m?.rss, pss: m?.pss };
  if (res.ok) {
    const pdf = Buffer.from(res.b64, 'base64');
    row.pdf_bytes = pdf.length; row.pages = pdfPages(pdf);
    fs.writeFileSync(path.join(outDir, 'pdf', `${label}-${path.basename(file)}.pdf`), pdf);
  }
  return row;
}

// TT_MODULE: writer (varsayılan), calc ya da impress. Her modül kendi örnekleriyle ve PDF süzgeciyle ölçülür.
const MODULE = process.env.TT_MODULE || 'writer';
const FILTER = { writer: 'writer_pdf_Export', calc: 'calc_pdf_Export', impress: 'impress_pdf_Export' }[MODULE];
if (!FILTER) throw new Error('bilinmeyen modül: ' + MODULE);
const samples = fs.readdirSync(path.join(HERE, 'samples', MODULE)).sort().map((f) => path.join(HERE, 'samples', MODULE, f));
const security = MODULE !== 'writer' ? [] : fs.readdirSync(path.join(HERE, 'samples', 'security')).sort().map((f) => path.join(HERE, 'samples', 'security', f));
let ctx = null;
try {
  // 1) Soğuk başlangıç: boş profil, önbellek yok.
  ctx = await openPage('soğuk');
  result.start.cold = ctx.start;
  // 2) Tekli dönüşüm: her dosya bir kez.
  for (const f of samples) result.single.push(await convertFile(ctx, f, 'tekli'));
  result.peak.cold_session = { ...ctx.peak };
  clearInterval(ctx.timer); await ctx.page.close();

  if (process.env.TT_QUICK === '1') throw Object.assign(new Error('hızlı mod: yalnız soğuk başlangıç ve tekli dönüşüm'), { quick: true });
  // 3) Önbellekten başlangıç: aynı profilde yeni sekme.
  ctx = await openPage('önbellek');
  result.start.warm = ctx.start;
  // 4) Toplu dönüşüm: bütün dosyalar üç tur, aynı motorla art arda.
  const t = Date.now();
  const rows = [];
  // TT_RECYCLE_MB verilirse: WASM belleği bu sınırı geçince motor kapatılıp yeniden açılır (sekmenin belleğini sınırlamak için).
  const recycleAt = Number(process.env.TT_RECYCLE_MB || 0) * 1048576;
  const restarts = [];
  for (let round = 1; round <= 3; round++) for (const f of samples) {
    const row = await convertFile(ctx, f, `toplu${round}`);
    rows.push(row);
    if (recycleAt && row.wasm_bytes > recycleAt) {
      result.peak.warm_session = { rss: Math.max(result.peak.warm_session?.rss || 0, ctx.peak.rss), pss: Math.max(result.peak.warm_session?.pss || 0, ctx.peak.pss) };
      clearInterval(ctx.timer); await ctx.page.close();
      ctx = await openPage('yeniden');
      restarts.push(ctx.start.ready_ms);
    }
  }
  result.restarts = restarts;
  result.batch = {
    files: rows.length, ok: rows.filter((r) => r.ok).length, total_ms: Date.now() - t,
    wasm_bytes_end: rows.at(-1)?.wasm_bytes, rss_end: rows.at(-1)?.rss, pss_end: rows.at(-1)?.pss,
    rss_after_round: [1, 2, 3].map((k) => rows[k * samples.length - 1]?.rss),
  };
  // 5) Güvenlik dosyaları: makro çalışmamalı, dış istek olmamalı.
  for (const f of security) result.security.push(await convertFile(ctx, f, 'guvenlik'));
  result.peak.warm_session = { rss: Math.max(result.peak.warm_session?.rss || 0, ctx.peak.rss), pss: Math.max(result.peak.warm_session?.pss || 0, ctx.peak.pss) };
  clearInterval(ctx.timer);
} catch (e) {
  if (!e.quick) result.errors.push('genel: ' + String(e.message || e).slice(0, 1000));
} finally {
  await browser.close().catch(() => {});
  server.kill();
  fs.rmSync(profile, { recursive: true, force: true });
}
fs.writeFileSync(path.join(outDir, 'sonuc.json'), JSON.stringify(result, null, 2));

const mb = (b) => (b == null ? '-' : (b / 1048576).toFixed(0) + ' MB');
const lines = [];
lines.push(`Modül: ${MODULE}; CSP: ${cspMode}; ${result.chrome}`);
for (const k of ['cold', 'warm']) { const s = result.start[k]; if (s) lines.push(`Başlangıç ${k === 'cold' ? 'soğuk' : 'önbellekli'}: ${s.ready_ms} ms; WASM belleği ${mb(s.wasm_bytes)}; RSS ${mb(s.rss)}; PSS ${mb(s.pss)}`); }
const ok = result.single.filter((r) => r.ok);
if (result.single.length) lines.push(`Tekli: ${ok.length}/${result.single.length} başarılı; toplam ${ok.reduce((a, r) => a + r.ms, 0)} ms; en uzun ${Math.max(0, ...ok.map((r) => r.ms))} ms`);
if (result.restarts?.length) lines.push(`Yeniden başlatma: ${result.restarts.length} kez (${process.env.TT_RECYCLE_MB} MB sınırı); açılış ${result.restarts.join(', ')} ms`);
if (result.batch) lines.push(`Toplu: ${result.batch.ok}/${result.batch.files} başarılı; ${result.batch.total_ms} ms; sonda WASM ${mb(result.batch.wasm_bytes_end)}, RSS ${mb(result.batch.rss_end)}; turlardan sonra RSS ${result.batch.rss_after_round.map(mb).join(' / ')}`);
for (const [k, v] of Object.entries(result.peak)) lines.push(`En yüksek (${k === 'cold_session' ? 'soğuk oturum' : 'önbellekli oturum'}): RSS ${mb(v.rss)}, PSS ${mb(v.pss)}`);
if (result.security.length) lines.push('Güvenlik: ' + result.security.map((r) => `${r.file}=${r.ok ? 'açıldı' : 'reddedildi'}`).join(', '));
lines.push(`Dış istek: ${result.foreign_requests.length}; CSP ihlali: ${result.csp_violations.length}; hata: ${result.errors.length}`);
fs.writeFileSync(path.join(outDir, 'ozet.txt'), lines.join('\n') + '\n');
console.log(lines.join('\n'));
if (result.errors.length) console.log(result.errors.slice(0, 15).join('\n'));
process.exit(result.single.length && ok.length ? 0 : 1);
