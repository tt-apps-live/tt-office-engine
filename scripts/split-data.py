#!/usr/bin/env python3
"""Modül veri paketlerini ortak paket + modüle özel paket olarak böler.

Kullanım: split-data.py <çıktı-klasörü> <modül>=<klasör> [<modül>=<klasör> ...]
Her klasörde soffice.data ve soffice.data.js.metadata bulunur (kırpılmış ya da tam).

Çıktı:
  ortak.data                 bütün modüllerde aynı içerikli dosyalar (yol ve SHA-256 aynı)
  <modül>.data               yalnız o modülün dosyaları
  <modül>.data.js.metadata   Emscripten yükleyicisinin beklediği biçim; ofsetler ortak.data + <modül>.data
                             art arda eklenmiş tek bir arabelleğe göredir (önce ortak, sonra modül).
  bolme-raporu.txt           boyutlar ve dosya sayıları
Sayfa, iki dosyayı indirip doğruladıktan sonra birleştirir ve Module.getPreloadedPackage ile verir;
ortak.data içerik adresli olduğu için tarayıcıda bir kez saklanır ve bütün modüller kullanır.
"""
import hashlib, json, os, sys

out = sys.argv[1]; mods = dict(a.split('=', 1) for a in sys.argv[2:])
os.makedirs(out, exist_ok=True)
pkgs = {}
for name, d in mods.items():
    meta = json.load(open(os.path.join(d, 'soffice.data.js.metadata')))
    data = open(os.path.join(d, 'soffice.data'), 'rb').read()
    assert len(data) == meta['remote_package_size'], name
    files = {}
    for f in meta['files']:
        b = data[f['start']:f['end']]
        files[f['filename']] = (hashlib.sha256(b).hexdigest(), b)
    pkgs[name] = files

names = sorted(set.intersection(*(set(p) for p in pkgs.values())))
common = [n for n in names if len({pkgs[m][n][0] for m in pkgs}) == 1]
first = next(iter(pkgs.values()))
blob, cmeta, off = bytearray(), [], 0
for n in common:
    b = first[n][1]; blob += b; cmeta.append({'filename': n, 'start': off, 'end': off + len(b)}); off += len(b)
open(os.path.join(out, 'ortak.data'), 'wb').write(blob)
report = [f'ortak.data: {len(common)} dosya, {len(blob)} bayt, sha256 {hashlib.sha256(blob).hexdigest()}']
cset = set(common)
for m, files in pkgs.items():
    mblob, mmeta, moff = bytearray(), [], len(blob)
    for n in sorted(files):
        if n in cset: continue
        b = files[n][1]; mblob += b; mmeta.append({'filename': n, 'start': moff, 'end': moff + len(b)}); moff += len(b)
    open(os.path.join(out, f'{m}.data'), 'wb').write(mblob)
    meta = {'files': cmeta + mmeta, 'remote_package_size': len(blob) + len(mblob)}
    json.dump(meta, open(os.path.join(out, f'{m}.data.js.metadata'), 'w'), separators=(',', ':'))
    report.append(f'{m}.data: {len(mmeta)} dosya, {len(mblob)} bayt; toplam {len(blob) + len(mblob)} bayt, {len(cmeta) + len(mmeta)} dosya')
open(os.path.join(out, 'bolme-raporu.txt'), 'w').write('\n'.join(report) + '\n')
print('\n'.join(report))
