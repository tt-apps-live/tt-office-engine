// Ana iş parçacığı: motoru başlatır, dosyayı motorun dosya sistemine yazar, LibreOffice iş parçacığına
// dönüştürme isteği gönderir ve sonucu okur. Test betiği window.tt üzerinden kullanır.
'use strict';
// Dönüştürücü yeni motorlarda soffice.js'e gömülü. Eski motorlar için ?driver=1 ile ayrı betik yüklenir.
// ?maxmb=N: WASM belleğinin üst sınırını sayfa belirler (cihaza göre). Motor bu belleği kullanır; sınır aşılınca
// dönüşüm hata verir ve motor yeniden başlatılabilir, sekme çökmez.
var ttParams = new URLSearchParams(location.search);
var Module = {
  uno_scripts: new URLSearchParams(location.search).get('driver') === '1' ? ['./driver.js'] : [],
  print: (t) => console.log('[lo] ' + t),
  printErr: (t) => console.log('[lo:err] ' + t),
  onAbort: (what) => { if (window.tt) { tt.aborted = String(what); tt.pending.forEach((p) => p.reject(new Error('motor durdu: ' + what))); tt.pending.clear(); } },
};
if (ttParams.get('maxmb')) {
  const maxPages = Math.floor(Number(ttParams.get('maxmb')) * 1048576 / 65536);
  const initPages = Math.min(maxPages, Math.floor(Number(ttParams.get('initmb') || 256) * 1048576 / 65536));
  Module.wasmMemory = new WebAssembly.Memory({ initial: initPages, maximum: maxPages, shared: true });
}
window.tt = {
  t0: performance.now(),
  log: [],
  ready: null,
  port: null,
  next: 1,
  pending: new Map(),
};
tt.ready = new Promise((resolve, reject) => {
  window.addEventListener('error', (e) => reject(new Error('sayfa hatası: ' + e.message)));
  window.addEventListener('securitypolicyviolation', (e) => tt.log.push('CSP: ' + e.violatedDirective + ' ' + e.blockedURI));
  const wait = () => {
    if (!Module.uno_main) { setTimeout(wait, 20); return; }
    Module.uno_main.then((port) => {
      tt.port = port;
      port.onmessage = (e) => {
        const p = tt.pending.get(e.data.id);
        if (!p) { tt.log.push('mesaj: ' + JSON.stringify(e.data)); return; }
        tt.pending.delete(e.data.id);
        e.data.ok ? p.resolve(e.data) : p.reject(new Error(e.data.error));
      };
      tt.send({ cmd: 'ping' }).then(() => resolve(performance.now() - tt.t0), reject);
    }, reject);
  };
  wait();
});
tt.send = (msg) => new Promise((resolve, reject) => {
  const id = tt.next++;
  tt.pending.set(id, { resolve, reject });
  tt.port.postMessage(Object.assign({ id }, msg));
});
// bytes: Uint8Array. Sonuç: { bytes, ms }
tt.convert = async (bytes, ext, filter, outExt) => {
  const n = tt.next;
  const inp = `/tmp/in${n}.${ext}`, out = `/tmp/out${n}.${outExt}`;
  FS.writeFile(inp, bytes);
  const t = performance.now();
  try {
    await tt.send({ cmd: 'convert', inp, out, filter });
    const res = FS.readFile(out);
    return { bytes: res, ms: performance.now() - t };
  } finally {
    try { FS.unlink(inp); } catch {}
    try { FS.unlink(out); } catch {}
  }
};
tt.memory = () => ({
  wasmBytes: (typeof wasmMemory !== 'undefined' && wasmMemory) ? wasmMemory.buffer.byteLength : (typeof HEAP8 !== 'undefined' ? HEAP8.buffer.byteLength : null),
  jsHeap: performance.memory ? performance.memory.usedJSHeapSize : null,
});
