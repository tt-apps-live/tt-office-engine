#!/usr/bin/env python3
"""Kaynak Office dosyası ile PDF çıktısını karşılaştırıp metin, tablo, grafik ve görsel kaybını arar.

Kullanım: loss_check.py <kaynak.docx|xlsx|pptx> <cikti.pdf> [--ref office.pdf|office.json] [--json]
          loss_check.py --ozet <office.pdf> <office.json>
--ref verilirse eşikler Office çıktısına göre konur: Office’in de göstermediği (ör. dar sütunda kırpılan) metin kayıp sayılmaz.
Çıkış kodu: 0 = kayıp yok, 1 = kayıp şüphesi, 2 = okunamadı.
Kontroller:
  metin   : kaynaktaki görünür sözcüklerin PDF metninde bulunma oranı (>= %98 beklenir)
  tablo   : her tablonun hücre metinlerinin en az %90'ı PDF'te olmalı
  grafik  : her grafiğin başlığı ve kategori/değer etiketlerinin en az %60'ı PDF'te olmalı
  görsel  : kaynaktaki farklı görsel sayısı kadar görsel PDF'te çizilmiş olmalı
"""
import sys, re, zipfile, json, subprocess, unicodedata, collections
from xml.etree import ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
S = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
WORD = re.compile(r'[^\W_]+', re.U)


def norm(s):
    s = unicodedata.normalize('NFKC', s).replace('\u00ad', '')
    return s.casefold()


def words(s):
    return [w for w in WORD.findall(norm(s)) if len(w) > 1 or w.isdigit()]


def rels(z, part):
    d, f = part.rsplit('/', 1)
    rp = f'{d}/_rels/{f}.rels'
    if rp not in z.namelist():
        return {}
    out = {}
    for r in ET.fromstring(z.read(rp)):
        t = r.get('Target')
        if r.get('TargetMode') == 'External':
            continue
        parts = (d + '/' + t).split('/') if not t.startswith('/') else t[1:].split('/')
        st = []
        for p in parts:
            if p == '..':
                st.pop()
            elif p and p != '.':
                st.append(p)
        out[r.get('Id')] = '/'.join(st)
    return out


def chart_info(z, part):
    x = ET.fromstring(z.read(part))
    title = ' '.join(t.text or '' for t in x.iter(A + 't'))
    labels = [v.text or '' for v in x.iter(C + 'v')]
    return {'part': part, 'title': title.strip(), 'labels': [l for l in labels if l.strip()]}


def table_texts_docx(x):
    out = []
    for tbl in x.iter(W + 'tbl'):
        cells = []
        for tc in tbl.iter(W + 'tc'):
            t = ''.join(e.text or '' for e in tc.iter(W + 't'))
            if t.strip():
                cells.append(t)
        out.append(cells)
    return out


def hidden_run(r):
    rpr = r.find(W + 'rPr')
    return rpr is not None and (rpr.find(W + 'vanish') is not None or rpr.find(W + 'specVanish') is not None)


def docx_text(x):
    """Görünür metin: gizli metin ve alan kodları (instrText) hariç; TOC sonuç metni dahil."""
    out = []
    for p in x.iter(W + 'p'):
        buf = []
        for r in p.iter(W + 'r'):
            if hidden_run(r):
                continue
            for e in r:
                if e.tag == W + 't':
                    buf.append(e.text or '')
                elif e.tag in (W + 'tab', W + 'br'):
                    buf.append(' ')
        out.append(''.join(buf))
    return '\n'.join(out)


def source_docx(z):
    doc = 'word/document.xml'
    x = ET.fromstring(z.read(doc))
    text = [docx_text(x)]
    for n in z.namelist():
        if re.match(r'word/(header|footer)\d*\.xml$', n) or n in ('word/footnotes.xml', 'word/endnotes.xml'):
            text.append(docx_text(ET.fromstring(z.read(n))))
    tables = table_texts_docx(x)
    rr = {}
    for part in [doc] + [n for n in z.namelist() if re.match(r'word/(header|footer)\d*\.xml$', n)]:
        rr.update({(part, k): v for k, v in rels(z, part).items()})
    images, charts = set(), []
    for part in [doc] + [n for n in z.namelist() if re.match(r'word/(header|footer)\d*\.xml$', n)]:
        px = x if part == doc else ET.fromstring(z.read(part))
        rp = rels(z, part)
        for b in px.iter(A + 'blip'):
            t = rp.get(b.get(R + 'embed'))
            if t:
                images.add(t)
        for c in px.iter(C + 'chart'):
            t = rp.get(c.get(R + 'id'))
            if t:
                charts.append(chart_info(z, t))
    return '\n'.join(text), tables, charts, images


def source_xlsx(z):
    ss = []
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(S + 'si'):
            ss.append(''.join(t.text or '' for t in si.iter(S + 't')))
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    wrels = rels(z, 'xl/workbook.xml')
    text, tables, charts, images = [], [], [], set()
    for sh in wb.iter(S + 'sheet'):
        if sh.get('state') in ('hidden', 'veryHidden'):
            continue
        part = wrels[sh.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
        x = ET.fromstring(z.read(part))
        cells = []
        for c in x.iter(S + 'c'):
            v = c.find(S + 'v')
            if c.get('t') == 's' and v is not None:
                cells.append(ss[int(v.text)])
            elif c.get('t') == 'inlineStr':
                cells.append(''.join(t.text or '' for t in c.iter(S + 't')))
            elif c.get('t') == 'str' or (v is not None and c.find(S + 'f') is None and c.get('t') is None):
                pass  # sayılar biçime göre farklı yazılır; metin kontrolüne katılmaz
        text.append('\n'.join(cells))
        tables.append(cells)
        srels = rels(z, part)
        for d in x.iter(S + 'drawing'):
            dp = srels.get(d.get(R + 'id'))
            if not dp:
                continue
            dx = ET.fromstring(z.read(dp))
            drels = rels(z, dp)
            for b in dx.iter(A + 'blip'):
                t = drels.get(b.get(R + 'embed'))
                if t:
                    images.add(t)
            for c in dx.iter(C + 'chart'):
                t = drels.get(c.get(R + 'id'))
                if t:
                    charts.append(chart_info(z, t))
    return '\n'.join(text), tables, charts, images


def source_pptx(z):
    pres = ET.fromstring(z.read('ppt/presentation.xml'))
    prels = rels(z, 'ppt/presentation.xml')
    text, tables, charts, images = [], [], [], set()
    for s in pres.iter(P + 'sldId'):
        part = prels[s.get(R + 'id')]
        x = ET.fromstring(z.read(part))
        if x.get('show') == '0':
            continue
        srels = rels(z, part)
        text.append('\n'.join(''.join(t.text or '' for t in p.iter(A + 't')) for p in x.iter(A + 'p')))
        for tbl in x.iter(A + 'tbl'):
            tables.append([''.join(t.text or '' for t in tc.iter(A + 't')) for tc in tbl.iter(A + 'tc') if ''.join(t.text or '' for t in tc.iter(A + 't')).strip()])
        for b in x.iter(A + 'blip'):
            t = srels.get(b.get(R + 'embed'))
            if t:
                images.add(t)
        for c in x.iter(C + 'chart'):
            t = srels.get(c.get(R + 'id'))
            if t:
                charts.append(chart_info(z, t))
    return '\n'.join(text), tables, charts, images


def pdf_text(pdf):
    # poppler'ın pdftotext komutu alt süreç olarak çalıştırılır (kütüphane bağlanmaz).
    return subprocess.run(['pdftotext', '-enc', 'UTF-8', pdf, '-'], capture_output=True, text=True).stdout


def pdf_images(pdf):
    out = subprocess.run(['pdfimages', '-list', pdf], capture_output=True, text=True).stdout.splitlines()[2:]
    objs = set()
    for line in out:
        f = line.split()
        if len(f) > 12 and f[2] in ('image', 'smask') and f[2] == 'image':
            objs.add(f[10])  # nesne numarası: aynı görsel birden çok yerde çizilse bile bir kez sayılır
    return len(objs), len(out)


def coverage(src_words, pdf_set):
    if not src_words:
        return 1.0, []
    miss = [w for w in src_words if w not in pdf_set]
    return 1 - len(miss) / len(src_words), miss


def pdf_pages(pdf):
    out = subprocess.run(['pdfinfo', pdf], capture_output=True, text=True).stdout
    m = re.search(r'^Pages:\s+(\d+)', out, re.M)
    return int(m.group(1)) if m else 0


def reference(path):
    """Office çıktısının özeti: PDF'ten çıkarılır ya da daha önce kaydedilmiş JSON'dan okunur."""
    if path.endswith('.json'):
        return json.load(open(path, encoding='utf-8'))
    return {'sayfa': pdf_pages(path), 'gorsel_farkli': pdf_images(path)[0], 'sozcukler': words(pdf_text(path))}


def check(src, pdf, ref=None):
    ref = reference(ref) if ref else None
    z = zipfile.ZipFile(src)
    ext = src.rsplit('.', 1)[-1].lower()
    text, tables, charts, images = {'docx': source_docx, 'xlsx': source_xlsx, 'pptx': source_pptx}[ext](z)
    ptext = pdf_text(pdf)
    pw = set(words(ptext))
    # bitişik yazılmış (kaydırma veya tireleme) sözcükleri yakalamak için sözcük çiftlerini de ekle
    pl = words(ptext)
    pw |= {a + b for a, b in zip(pl, pl[1:])}
    res = {'kaynak': src.rsplit('/', 1)[-1], 'pdf': pdf.rsplit('/', 1)[-1], 'sorunlar': []}
    sw = words(text)
    # çoklu küme: tekrar eden sözcükler de sayılır, böylece bir sayfanın tamamen düşmesi yakalanır
    sc, pc = collections.Counter(sw), collections.Counter(pl)
    for a, b in zip(pl, pl[1:]):
        if a + b in sc and pc[a + b] < sc[a + b]:
            pc[a + b] += 1
    miss = [w for w, n in sc.items() for _ in range(max(0, n - pc[w]))]
    cov = 1 - len(miss) / len(sw) if sw else 1.0
    res['metin'] = {'sozcuk': len(sw), 'bulunan_oran': round(cov, 4), 'eksik_ornek': sorted(collections.Counter(miss), key=lambda k: -collections.Counter(miss)[k])[:12]}
    base = None
    if ref:
        rl = ref['sozcukler']; rc = collections.Counter(rl)
        for a, b in zip(rl, rl[1:]):
            if a + b in sc and rc[a + b] < sc[a + b]:
                rc[a + b] += 1
        rmiss = collections.Counter(w for w, n in sc.items() for _ in range(max(0, n - rc[w])))
        base = 1 - sum(rmiss.values()) / len(sw) if sw else 1.0
        extra = collections.Counter(miss) - rmiss  # Office çıktısında olup bizde olmayanlar
        res['metin']['office_oran'] = round(base, 4)
        res['metin']['officete_var_bizde_yok'] = sorted(extra, key=lambda k: -extra[k])[:12]
        if sum(extra.values()) > max(2, 0.01 * len(sw)):
            res['sorunlar'].append(f'metin: Office çıktısında olan {sum(extra.values())} sözcük PDF’te yok')
    elif cov < 0.98:
        res['sorunlar'].append(f'metin: sözcüklerin %{100 * (1 - cov):.1f} kadarı PDF metninde yok')
    tb = []
    for i, cells in enumerate(tables, 1):
        cw = [w for c in cells for w in words(c)]
        if not cw:
            continue
        c, m = coverage(cw, pw)
        tb.append({'no': i, 'hucre': len(cells), 'oran': round(c, 3)})
        if c < (0.9 if base is None else min(0.9, coverage(cw, set(ref['sozcukler']))[0] - 0.02)):
            res['sorunlar'].append(f'tablo {i}: hücre metninin %{100 * (1 - c):.0f} kadarı yok')
    res['tablo'] = tb
    ch = []
    for i, c in enumerate(charts, 1):
        lw = [w for l in c['labels'] if not re.fullmatch(r'-?[\d.,]+(E[-+]?\d+)?', l) for w in words(l)]
        tw = words(c['title'])
        tc, _ = coverage(tw, pw)
        lc, _ = coverage(lw, pw)
        ok = (not tw or tc >= 0.99) and (not lw or lc >= 0.6)
        if ref and not ok:  # Office de aynı etiketleri göstermiyorsa kayıp sayma
            rs = set(ref['sozcukler'])
            ok = coverage(tw, pw)[0] >= coverage(tw, rs)[0] - 0.01 and coverage(lw, pw)[0] >= coverage(lw, rs)[0] - 0.1
        ch.append({'no': i, 'baslik': c['title'][:50], 'baslik_oran': round(tc, 2), 'etiket_oran': round(lc, 2)})
        if not ok:
            res['sorunlar'].append(f'grafik {i} ({c["title"][:30] or "başlıksız"}): başlık %{100 * tc:.0f}, etiketler %{100 * lc:.0f}')
    res['grafik'] = ch
    n, placed = pdf_images(pdf)
    res['gorsel'] = {'kaynak': len(images), 'pdf_farkli': n, 'pdf_cizim': placed}
    need = len(images)
    if ref:
        rn = ref['gorsel_farkli']; res['gorsel']['office_farkli'] = rn; need = min(need, rn)
    if n < need:
        res['sorunlar'].append(f'görsel: kaynakta {len(images)}, PDF’te {n}')
    res['sayfa'] = {'pdf': pdf_pages(pdf)}
    if ref:
        res['sayfa']['office'] = ref['sayfa']
    return res


if __name__ == '__main__':
    if sys.argv[1] == '--ozet':  # Office PDF'inden kalıcı referans JSON'u üret
        json.dump(reference(sys.argv[2]), open(sys.argv[3], 'w', encoding='utf-8'), ensure_ascii=False)
        sys.exit(0)
    try:
        ref = sys.argv[sys.argv.index('--ref') + 1] if '--ref' in sys.argv else None
        r = check(sys.argv[1], sys.argv[2], ref)
    except Exception as e:
        print(json.dumps({'hata': str(e)}, ensure_ascii=False)); sys.exit(2)
    if '--json' in sys.argv:
        print(json.dumps(r, ensure_ascii=False, indent=1))
    else:
        print(f"{r['kaynak']}: sayfa {r['sayfa']['pdf']}" + (f"/{r['sayfa']['office']}" if 'office' in r['sayfa'] else '') + f", metin %{100 * r['metin']['bulunan_oran']:.1f} ({r['metin']['sozcuk']} sözcük), tablo {len(r['tablo'])}, grafik {len(r['grafik'])}, görsel {r['gorsel']['kaynak']}→{r['gorsel']['pdf_farkli']}"
              + ('' if not r['sorunlar'] else '\n  ! ' + '\n  ! '.join(r['sorunlar'])))
    sys.exit(1 if r['sorunlar'] else 0)
