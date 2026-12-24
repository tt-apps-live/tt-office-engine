#!/usr/bin/env python3
"""Motorun veri paketinden (soffice.data) seçilen dosyaları çıkarır ve paketi yeniden yazar.

Kullanım: trim-data.py <motor-dizini> <çıktı-dizini> <kural-dosyası> [--packs <paket-dizini>]

Kural dosyasında her satır bir kalıptır (fnmatch, paket içindeki tam yola göre):
  -<kalıp>          dosyayı paketten çıkar
  @<ad> <kalıp>     dosyayı paketten çıkar ve <ad> adlı isteğe bağlı pakete koy
Paket listesi soffice.data.js.metadata dosyasından okunur. soffice.js dizinleri kendisi
oluşturduğu için dosyası kalmayan dizinler boş kalır.
"""
import fnmatch, json, os, shutil, sys

def main():
    args = sys.argv[1:]
    packs_dir = None
    if '--packs' in args:
        i = args.index('--packs'); packs_dir = args[i + 1]; del args[i:i + 2]
    src, out, rules_path = args
    meta = json.load(open(os.path.join(src, 'soffice.data.js.metadata')))
    data = open(os.path.join(src, 'soffice.data'), 'rb').read()
    remove, packs = [], []
    for line in open(rules_path, encoding='utf-8'):
        line = line.split('#', 1)[0].strip()
        if not line: continue
        if line.startswith('-'): remove.append(line[1:].strip())
        elif line.startswith('@'):
            name, pat = line[1:].split(None, 1); packs.append((name, pat.strip()))
        else: raise SystemExit('anlaşılmayan kural: ' + line)
    os.makedirs(out, exist_ok=True)
    kept, removed, packed = [], [], {}
    blob = bytearray()
    for f in meta['files']:
        name = f['filename']; body = data[f['start']:f['end']]
        pack = next((n for n, p in packs if fnmatch.fnmatchcase(name, p)), None)
        if pack:
            packed.setdefault(pack, []).append((name, body)); continue
        if any(fnmatch.fnmatchcase(name, p) for p in remove):
            removed.append((name, len(body))); continue
        g = dict(f); g['start'] = len(blob); blob += body; g['end'] = len(blob); kept.append(g)
    open(os.path.join(out, 'soffice.data'), 'wb').write(blob)
    json.dump({'files': kept, 'remote_package_size': len(blob)}, open(os.path.join(out, 'soffice.data.js.metadata'), 'w'), separators=(',', ':'))
    for f in os.listdir(src):
        if f not in ('soffice.data', 'soffice.data.js.metadata', 'SHA256SUMS'):
            shutil.copy2(os.path.join(src, f), os.path.join(out, f))
    report = [f'kalan: {len(kept)} dosya, {len(blob)} bayt (önce {len(data)} bayt)',
              f'çıkarılan: {len(removed)} dosya, {sum(n for _, n in removed)} bayt']
    if packs_dir:
        os.makedirs(packs_dir, exist_ok=True)
        for pack, files in sorted(packed.items()):
            pblob = bytearray(); index = []
            for name, body in files:
                index.append({'filename': name, 'start': len(pblob), 'end': len(pblob) + len(body)}); pblob += body
            open(os.path.join(packs_dir, pack + '.data'), 'wb').write(pblob)
            json.dump({'files': index, 'size': len(pblob)}, open(os.path.join(packs_dir, pack + '.json'), 'w'), separators=(',', ':'))
            report.append(f'paket {pack}: {len(files)} dosya, {len(pblob)} bayt')
    open(os.path.join(out, 'kirpma-raporu.txt'), 'w', encoding='utf-8').write('\n'.join(report + ['', 'çıkarılan dosyalar:'] + [f'{n}\t{s}' for n, s in removed]) + '\n')
    print('\n'.join(report))

if __name__ == '__main__':
    main()
