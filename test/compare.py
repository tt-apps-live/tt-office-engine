#!/usr/bin/env python3
"""İki ölçüm çıktısındaki PDF'leri sayfa sayfa karşılaştırır.

Kullanım: compare.py <referans-pdf-dizini> <aday-pdf-dizini> [dpi]
Her sayfa gri tonlamaya çevrilir; piksel farkı 32'den büyük olan noktaların oranı raporlanır.
Sayfa sayısı farklıysa ya da bir sayfanın fark oranı %0,5'i geçerse belge 'FARKLI' sayılır.
"""
import os, subprocess, sys, tempfile
from PIL import Image, ImageChops

def pages(pdf, dpi, tmp, tag):
    pre = os.path.join(tmp, tag)
    subprocess.run(['pdftoppm', '-gray', '-r', str(dpi), '-png', pdf, pre], check=True, capture_output=True)
    return sorted(os.path.join(tmp, f) for f in os.listdir(tmp) if f.startswith(tag + '-'))

def main():
    ref, cand = sys.argv[1], sys.argv[2]
    dpi = int(sys.argv[3]) if len(sys.argv) > 3 else 50
    bad = 0
    for name in sorted(os.listdir(ref)):
        a, b = os.path.join(ref, name), os.path.join(cand, name)
        if not os.path.exists(b):
            print(f'EKSİK\t{name}'); bad += 1; continue
        with tempfile.TemporaryDirectory() as tmp:
            pa, pb = pages(a, dpi, tmp, 'a'), pages(b, dpi, tmp, 'b')
            worst = 0.0
            for x, y in zip(pa, pb):
                ia, ib = Image.open(x).convert('L'), Image.open(y).convert('L')
                if ia.size != ib.size: worst = 1.0; continue
                d = ImageChops.difference(ia, ib).point(lambda v: 255 if v > 32 else 0)
                worst = max(worst, sum(d.histogram()[255:]) / (ia.size[0] * ia.size[1]))
            ok = len(pa) == len(pb) and worst <= 0.005
            bad += 0 if ok else 1
            print(f"{'AYNI' if ok else 'FARKLI'}\t{name}\tsayfa {len(pa)}/{len(pb)}\ten kötü sayfa farkı %{worst * 100:.2f}")
    print(f'farklı ya da eksik: {bad}')
    sys.exit(1 if bad else 0)

if __name__ == '__main__':
    main()
