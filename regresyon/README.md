# Word doğruluk regresyon testi

Beş zorluk seviyesindeki Word belgesini motorla PDF'e çevirir ve sonucu Microsoft Word'ün aynı belgelerden ürettiği
PDF'lerin özetine karşı denetler. Amaç birebir görünüm değil, **kaybı ve beklenmeyen değişikliği yakalamaktır**.
Microsoft Office ile yüzde yüz aynı çıktı garanti edilmez.

```
cd test && npm install --omit=optional && cd ..
CHROME=$(command -v google-chrome) node regresyon/run.mjs <motor-dizini> rapor
```

Gereken araçlar: Node, Chrome ve poppler (`pdftotext`, `pdfimages`, `pdfinfo`; alt süreç olarak çalışır).
GitHub'da `.github/workflows/regresyon.yml` yayımlanmış motoru indirir, SHA-256 ile doğrular ve testi çalıştırır.
Derleme yapmaz; yalnız bu klasör değişince ya da elle çalışır.

## Neyi denetler

`kayip.py`, kaynak dosyayı (docx, xlsx, pptx) açıp şunları PDF ile karşılaştırır:

| Denetim | Kural |
|---|---|
| Metin | Kaynaktaki görünür sözcükler tekrarlarıyla birlikte sayılır. Word PDF'inde olup bizim PDF'te olmayan sözcük sayısı %1'i geçerse test düşer. Bir sayfanın düşmesi böylece yakalanır. |
| Tablo | Her tablonun hücre metni Word'ün gösterdiği oranda PDF'te olmalı. |
| Grafik | Grafik başlığı ve kategori etiketleri Word'ün gösterdiği oranda PDF'te olmalı. |
| Görsel | PDF'teki farklı görsel sayısı en az Word'deki kadar olmalı. Bellek yetmeyince görsellerin sessizce düşmesi bununla yakalanır. |
| Sayfa | Sayfa sayısı bu motor için kaydedilen değerden (`durumlar.json`) farklıysa test düşer. Word'ün sayfa sayısı raporda yanında yazar. |
| Güvenlik | Dış ağ isteği ve CSP ihlali olmamalı. Sayfa katı CSP ile (eval yok) açılır. |

Word'ün de göstermediği metin (ör. dar bir Excel sütununda kırpılan yazı) kayıp sayılmaz, çünkü eşik Office
çıktısına göre konur. Bir metnin görselin altında kalması gibi örtüşmeler metin olarak PDF'te bulunduğu için bu
denetimle yakalanmaz; bunlar yan yana görüntü karşılaştırmasıyla incelenir.

Denetimin işe yaradığı sınandı: seviye 5, 320 MB bellek tavanıyla çevrildiğinde motor 8 görselden 2'sini sessizce
düşürdü ve test "görsel: kaynakta 8, PDF'te 6" diyerek düştü (`TT_REG_QUERY='&maxmb=320'`). Seviye 5'ten bir
sayfa silinmiş PDF de "Office çıktısında olan 507 sözcük PDF'te yok" diyerek düştü.

## Dosyalar

- `belgeler/`: beş test belgesi ve onları üreten `uret.py` (python-docx ve Pillow ile; içerik kurgusaldır).
- `office/`: Microsoft Word'ün bu belgelerden ürettiği PDF'lerin özeti (`kayip.py --ozet word.pdf ozet.json`):
  sayfa sayısı, farklı görsel sayısı ve sıralı sözcük listesi. Word PDF'lerinin kendisi depoya konmadı.
- `durumlar.json`: çevrilecek durumlar. `yazi`: ek yazı tipleri yüklensin mi; `suzgec` sonundaki `|toc`:
  içindekiler dışa aktarmadan önce güncellensin mi; `beklenen_sayfa`: bu motorun kayıtlı sayfa sayısı.
- `page/`: test sayfasının iki dosyası `test/page`'den farklıdır: `harness.js` (`?fonts=1` ile ek yazı tiplerini
  yükler) ve `driver.js` (`|toc`). Diğer dosyalar `test/page`'den sunulur.
- `yazi/`: ek yazı tipleri ve lisansları.

## Ek yazı tipleri

Word belgelerinde sık geçen ve LibreOffice'te metrik açıdan uyumlu karşılığı olmayan üç yazı tipi için açık lisanslı
eşleri. Genişlikler Word'ün PDF'e gömdüğü yazı tipleriyle karşılaştırıldı; üçü de aynı çıktı.

| Belgedeki | Yerine | Lisans | Kaynak |
|---|---|---|---|
| Georgia | Gelasio | OFL 1.1 | github.com/SorkinType/Gelasio (fonts/ttf) |
| Segoe UI | Selawik | OFL 1.1 | npm @fontsource/selawik 5.2.1 (WOFF içinden çıkarılmış TTF; yazı tipi verisi değiştirilmedi) |
| Comic Sans MS | Comic Relief | OFL 1.1 | github.com/google/fonts (ofl/comicrelief) |

Verdana ve Garamond için metrik uyumlu açık lisanslı eş bulunamadı: DejaVu Sans Verdana'dan yaklaşık %1,4 geniş,
EB Garamond Garamond'dan yaklaşık %1,5 dar (tek harfte %7,5'e kadar). Bu iki yazı tipi kullanan belgelerde satır
ve sayfa kırılımları Word'den farklı olabilir.

## Bilinen sınırlamalar (bu sürümde)

- **Tabloyla örtüşen yüzen görsel (seviye 4):** Word, kare kaydırmalı yüzen bir görselle çakışan tablo satırını
  görselin altına iter; LibreOffice tabloyu yerinde bırakır ve görsel satırın üstüne biner. Sonuçta Word 5,
  motor 4 sayfa verir. Aynı davranış LibreOffice 24.2'de de görülüyor. Düzeltmesi Writer'ın düzen çekirdeğinde
  kapsamlı bir değişiklik gerektiriyor; küçük ve güvenli bir yama bulunamadı.
- **Dipnot metnindeki numara:** Word'ün kendi oluşturduğu belgelerde dipnot numarası "footnote reference" stiliyle
  üst simge yazılır ve motor bunu doğru gösterir. Numara stil yerine doğrudan biçimle üst simge yapılmışsa
  (bazı araçların ürettiği belgeler, bizim seviye belgelerimiz dahil) LibreOffice bu biçimi dipnot alanında yok
  sayar ve numara normal boyutta görünür; metnin içindeki numara yine üst simgedir.
- **İçindekiler:** Belgedeki içindekiler varsayılan olarak kaydedildiği gibi korunur. Word kullanıcısı PDF almadan
  önce alanları güncellemezse sayfa numaraları eskiyebilir; `|toc` ile güncelleme isteğe bağlıdır.
- **₺ işareti:** Carlito'da (Calibri eşi) ₺ yok; bu karakter Noto Serif ile yazılır.
