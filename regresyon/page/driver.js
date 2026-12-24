// LibreOffice'in ana iş parçacığında çalışır (Module.uno_scripts ile yüklenir).
// Ana sayfadan gelen istekleri UNO ile yerine getirir. Makro çalıştırılmaz, uzak bağlantı güncellenmez.
// soffice.js'e --pre-js olarak gömülebilir: o durumda uno.js (post-js) henüz yüklenmemiştir, bu yüzden
// betik tamamen yüklendikten sonra başlar. İki kez yüklenirse (gömülü + uno_scripts) yalnız ilki çalışır.
(function start() {
  'use strict';
  if (typeof Module === 'undefined' || !Module.uno_init) { setTimeout(start, 0); return; }
  if (Module.tt_driver) return;
  Module.tt_driver = true;
Module.uno_init.then(function () {
  const css = Module.uno.com.sun.star;
  const port = Module.uno_mainPort;
  const ctx = Module.getUnoComponentContext();
  const desktop = css.frame.Desktop.create(ctx);
  const loader = css.frame.XComponentLoader.query(desktop);

  function props(list) {
    const seq = new Module.uno_Sequence_com$sun$star$beans$PropertyValue(list.length, Module.uno_Sequence.FromSize);
    const anys = [];
    list.forEach(function (p, i) {
      const any = new Module.uno_Any(p[1], p[2]);
      anys.push(any);
      seq.set(i, { Name: p[0], Handle: 0, Value: any, State: css.beans.PropertyState.DIRECT_VALUE });
    });
    return { seq: seq, free: function () { seq.delete(); anys.forEach(function (a) { a.delete(); }); } };
  }
  const T = Module.uno_Type;

  function convert(inp, out, filter) {
    const load = props([
      ['Hidden', T.Boolean(), true],
      ['ReadOnly', T.Boolean(), true],
      // 4 = NEVER_EXECUTE: makrolar çalıştırılmaz.
      ['MacroExecutionMode', T.Short(), 4],
      // 2 = NEVER_UPDATE: bağlantılar ve dış kaynaklar güncellenmez.
      ['UpdateDocMode', T.Short(), 2],
    ]);
    let doc = null;
    try {
      doc = loader.loadComponentFromURL('file://' + inp, '_blank', 0, load.seq);
    } finally { load.free(); }
    if (!doc) throw new Error('belge açılamadı');
    // "süzgeç|toc": dışa aktarmadan önce içindekiler ve diğer dizinler güncellenir (Word'de F9 gibi).
    let updateToc = false;
    if (filter.endsWith('|toc')) { updateToc = true; filter = filter.slice(0, -4); }
    if (updateToc) {
      const sup = css.text.XDocumentIndexesSupplier.query(doc);
      if (sup) {
        const idxs = sup.getDocumentIndexes();
        for (let i = 0; i < idxs.getCount(); i++) {
          const any = idxs.getByIndex(i);
          const di = css.text.XDocumentIndex.query(any.get());
          if (di) di.update();
          any.delete();
        }
      }
    }
    const cut = filter.indexOf(':');
    const list = [['FilterName', T.String(), cut < 0 ? filter : filter.slice(0, cut)]];
    if (cut >= 0) list.push(['FilterOptions', T.String(), filter.slice(cut + 1)]);
    const store = props(list);
    try {
      css.frame.XStorable.query(doc).storeToURL('file://' + out, store.seq);
    } finally {
      store.free();
      const closeable = css.util.XCloseable.query(doc);
      if (closeable) closeable.close(true); else css.lang.XComponent.query(doc).dispose();
    }
  }

  port.onmessage = function (e) {
    const m = e.data;
    try {
      if (m.cmd === 'convert') convert(m.inp, m.out, m.filter);
      port.postMessage({ id: m.id, ok: true });
    } catch (err) {
      let msg = String(err && err.message || err);
      try { const any = Module.catchUnoException(err); msg = 'UNO: ' + JSON.stringify(any.get && any.get()); any.delete(); } catch (x) {}
      port.postMessage({ id: m.id, ok: false, error: msg });
    }
  };
});
})();
