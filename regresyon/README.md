# Office doğruluk regresyon testi

Beşer zorluk seviyesindeki Word, Excel ve PowerPoint belgesini ilgili motorla (Writer, Calc, Impress) PDF'e çevirir
ve kayıp için denetler. Word belgeleri Microsoft Word'ün aynı belgelerden ürettiği PDF'lerin özetine karşı denetlenir.
Excel ve PowerPoint için Office PDF'leri henüz yok; bunlar şimdilik yalnız kaynak dosyaya karşı denetlenir ve Office
özeti `office/` altına eklenince aynı karşılaştırmaya geçer. Amaç birebir görünüm değil, **kaybı ve beklenmeyen değişikliği yakalamaktır**.
Microsoft Office ile yüzde yüz aynı çıktı garanti edilmez.

```
cd test && npm install --omit=optional && cd ..
CHROME=$(command -v google-chrome) node regresyon/run.mjs <writer-motoru> rapor/writer writer
CHROME=$(command -v google-chrome) node regresyon/run.mjs <calc-motoru> rapor/calc calc
CHROME=$(command -v google-chrome) node regresyon/run.mjs <impress-motoru> rapor/impress impress
```

Gereken araçlar: Node, Chrome ve poppler (`pdftotext`, `pdfimages`, `pdfinfo`; alt süreç olarak çalışır).
GitHub'da `.github/workflows/regresyon.yml` yayımlanmış üç motoru indirir, SHA-256 ile doğrular ve testi çalıştırır.
Derleme yapmaz; yalnız bu klasör değişince ya da elle çalışır.

## Neyi denetler

`kayip.py`, kaynak dosyayı (docx, xlsx, pptx) açıp şunları PDF ile karşılaştırır:

| Denetim | Kural |
|---|---|
| Metin | Kaynaktaki görünür sözcükler tekrarlarıyla birlikte sayılır. Office PDF'inde olup bizim PDF'te olmayan sözcük sayısı %1'i geçerse test düşer; Office özeti yoksa kaynaktaki sözcüklerin %2'den fazlası eksikse. Bir sayfanın düşmesi böylece yakalanır. PDF metni hem düzen hem akış sırasıyla okunur (döndürülmüş metin kutuları ikincisinde çıkar). |
| Sayı (Excel) | Genel biçimli sabit sayılar bütün olarak (477.61) tekrarlarıyla aranır. %1'den fazlası eksikse test düşer. Büyük sayısal sayfalarda kaybı bu yakalar. |
| Tablo | Her tablonun hücre metni Word'ün gösterdiği oranda PDF'te olmalı. |
| Grafik | Grafik başlığı ve kategori etiketleri Word'ün gösterdiği oranda PDF'te olmalı. |
| Görsel | PDF'teki farklı görsel sayısı en az Word'deki kadar olmalı. Bellek yetmeyince görsellerin sessizce düşmesi bununla yakalanır. |
| Sayfa | Sayfa sayısı bu motor için kaydedilen değerden (`durumlar.json`) farklıysa test düşer. Word'ün sayfa sayısı raporda yanında yazar. |
| Güvenlik | Dış ağ isteği ve CSP ihlali olmamalı. Sayfa katı CSP ile (eval yok) açılır. |

Word'ün de göstermediği metin kayıp sayılmaz, çünkü eşik Office çıktısına göre konur. Excel'de sağdaki dolu hücre
yüzünden kesilen yazı ("Dosya klas") ya da ona bitişik çıkan yazı ("GüneydoğuÜrün") Excel'de de böyle göründüğü
için kayıp sayılmaz: eksik sözcük, PDF'teki bir parçanın başıysa (en az 4 harf) eşleşmiş kabul edilir. Bir metnin görselin altında kalması gibi örtüşmeler metin olarak PDF'te bulunduğu için bu
denetimle yakalanmaz; bunlar yan yana görüntü karşılaştırmasıyla incelenir.

Denetimin işe yaradığı sınandı: seviye 5, 320 MB bellek tavanıyla çevrildiğinde motor 8 görselden 2'sini sessizce
düşürdü ve test "görsel: kaynakta 8, PDF'te 6" diyerek düştü (`TT_REG_QUERY='&maxmb=320'`). Seviye 5'ten bir
sayfa silinmiş PDF de "Office çıktısında olan 507 sözcük PDF'te yok" diyerek düştü. Excel 5'in 80 sayfasından 2'si
silinince "35752 sabit sayının 480 tanesi PDF'te yok", Excel 4'ten bir sayfa silinince "%12,9 kadarı yok",
PowerPoint 3'ten görsel slaytı silinince "görsel: kaynakta 3, PDF'te 0" diyerek düştü.

## Dosyalar

- `belgeler/`: Word, Excel ve PowerPoint test belgeleri ve onları üreten `uret.py` ile `uret_excel_powerpoint.py`
  (python-docx, openpyxl, python-pptx ve Pillow ile; içerik kurgusaldır; Excel/PowerPoint betiği görseller için
  önce `uret.py`'nin ürettiği `/tmp/wl-img` klasörünü kullanır).
- `office/`: Microsoft Word'ün bu belgelerden ürettiği PDF'lerin özeti (`kayip.py --ozet word.pdf ozet.json`):
  sayfa sayısı, farklı görsel sayısı ve sıralı sözcük listesi. Word PDF'lerinin kendisi depoya konmadı.
- `durumlar.json`: çevrilecek durumlar. `modul`: writer (varsayılan), calc ya da impress; `office`: Office özeti
  (yoksa null); `yazi`: ek yazı tipleri yüklensin mi; `suzgec` sonundaki `|toc`:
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
