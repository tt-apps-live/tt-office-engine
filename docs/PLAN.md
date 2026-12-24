# Motor planı

Bu belge TT Studio için hazırlanan motorun hedeflerini, derleme gereksinimlerini ve kabul testlerini toplar.
Buradaki sayılar ya kaynağı belirtilmiş belgelerden ya da bu depoda yapılan ölçümlerden gelir. Ölçülmemiş bir değer "ölçülmedi" diye yazılır.

## Öncelik (24 Aralık 2026)

Çalışma belleği ve mobil cihaz kararlılığı, indirme boyutundan önce gelir. Her değişiklikten sonra belge doğruluğu yeniden test edilir ve CSP gevşetilmez.

## Hedefler

1. Her araç yalnız gereken modülü yükler: Word için `writer`, Excel için `calc`, PowerPoint için `impress`.
2. Arayüz yok (`--disable-gui`), makro ve betik çalıştırma derlemede kapalı (`--disable-scripting`), yardım, sözlük ve çeviri paketleri yok.
3. Motor dosyaları mevcut model sunucusundan, 25 MiB altı parçalar halinde sunulur. Yeni ücretli hizmet veya alt alan adı yok.
4. Belgeler cihazdan çıkmaz. Harici bağlantılar ve gömülü uzak kaynaklar yüklenmez.
5. Ölçülecekler: indirilen boyut (ham, gzip, brotli), ilk açılış süresi, önbellekten açılış süresi, başlangıç belleği, dönüştürme sırasındaki en yüksek bellek.

## Sürümler

- LibreOffice: `build/libreoffice.tag` (şu an 26.8.4.1).
- Emscripten: `build/emsdk.version` (4.0.10). LibreOffice 26.8 en az 3.1.46 istiyor (`configure.ac`, `EMSCRIPTEN_MIN_*`); 4.0.10 LibreOffice'in WASM belgesinde kullanılan sürüm.

## Derleme gereksinimleri (belgelerden, henüz ölçülmedi)

- LibreOffice WASM belgesi (`static/README.wasm.md`): son bağlama (link) adımının çok bellek isteyebileceğini, Qt'li tam derlemede 64 GB'a kadar çıkabileceğini yazıyor. Başsız tek modül derlemesi için bir sayı vermiyor.
- GitHub'ın standart Linux makinesi: açık depoda 4 çekirdek, 16 GB bellek, 14 GB SSD, ücretsiz ve sınırsız; gizli depoda 2 çekirdek, 8 GB, dakika ücretli. Bir iş en çok 6 saat sürer, depo başına önbellek 10 GB.
- Bu yüzden iş akışı önce gereksiz araçları silip disk açıyor, 16 GB takas ekliyor ve derlemeyi ccache ile parçalı yapıyor. İlk koşu bu sınırların yetip yetmediğini gösterecek.

## Ölçümler

Writer, LibreOffice 26.8.4.1, Emscripten 4.0.10, GitHub'ın standart makinesi (4 çekirdek, 15 GB bellek, 15 GB takas). 24 Aralık 2026.

| | İlk derleme (önbelleksiz) | Önbellekli derleme |
|---|---|---|
| Toplam iş süresi | 1 sa 54 dk | 25 dk |
| `make` aşaması | ölçülemedi | 718 sn |
| En yüksek tek süreç belleği | ölçülemedi | 5.676 MB |
| Boş disk (başta / sonda) | ölçülemedi | 88 / 82 GB |
| `workdir` + `instdir` | ölçülemedi | 3,7 GB + 658 MB |

| Dosya | Ham | gzip -9 | brotli -q 11 |
|---|---|---|---|
| soffice.wasm | 122,7 MB | 40,2 MB | 27,5 MB |
| soffice.data | 82,0 MB | 27,3 MB | 15,7 MB |
| soffice.js | 0,7 MB | 0,13 MB | 0,11 MB |
| Toplam | 205,4 MB | 67,6 MB | 43,3 MB |

Karşılaştırma için araştırmadaki hazır motor (Writer, Calc ve Impress birlikte, LibreOffice 24.8) brotli ile yaklaşık 49,2 MB'tı.
Tarayıcıdaki açılış süresi ve çalışma belleği henüz ölçülmedi. LibreOffice'in Emscripten ayarı başlangıç belleğini sabit 1 GB veriyor (`-s TOTAL_MEMORY=1GB`), küçültmenin ilk adayı bu.

## Bellek seçenekleri (24 Aralık 2026, PR #3)

Writer, eval'siz derleme, TT Studio'nun katı CSP'si, GitHub makinesinde başsız Chrome 158. 16 örnek belge; toplu dönüşüm 3 tur (48 belge). Süreler dosyalar aynı makineden sunulduğu için indirme içermez. Her seçenek ayrı makinede ölçüldü; makineler arasında birkaç yüz ms fark olağandır.

| Seçenek | Soğuk başlangıç | Önbellekli | Başlangıçta WASM / RSS | Toplu 48 belge | Sonda WASM / RSS | En yüksek RSS |
|---|---|---|---|---|---|---|
| 1 GB sabit (LibreOffice ayarı) | 2,8 sn | 2,6 sn | 1024 / 634 MB | 28,3 sn | 1024 / 1420 MB | 1594 MB |
| 512 MB + büyüme | 3,6 sn | 2,8 sn | 512 / 555 MB | 27,1 sn | 736 / 1412 MB | 1593 MB |
| 256 MB + büyüme | 3,1 sn | 2,9 sn | 256 / 637 MB | 27,5 sn | 741 / 1445 MB | 1590 MB |
| 128 MB + büyüme | 3,4 sn | 3,0 sn | 128 / 557 MB | 28,7 sn | 703 / 1355 MB | 1595 MB |

Bulgular:

- Eval'li (LibreOffice'in kendi) derleme katı CSP'de açılmıyor; eval'siz derleme (`-sDYNAMIC_EXECUTION=0`) bütün belgeleri çevirdi. Ürün motoru eval'siz olmalı.
- Başlangıç WASM belleğini küçültmek gerçek RAM'i değiştirmiyor: ayrılan ama kullanılmayan bellek RAM'e yansımıyor. Büyüme (pthread ile) toplu dönüşümü yavaşlatmadı. Küçük başlangıç belleği yine de düşük bellekli cihazlarda büyük ayırma hatası riskini azaltır.
- Toplu dönüşümde WASM belleği ~700-740 MB'a büyüyor ve geri verilmiyor; sekme RAM'i her turda 40-90 MB artıyor.
- Yerel ayrıştırma (256 MB seçeneği): boş sekme ~80 MB; motor açılınca ~600 MB; veri paketi 82 MB (53,5 MB yazı tipi, 19 MB arayüz dosyaları ve simgeler); JS yığınları ana iş parçacığı ~20 MB, LibreOffice iş parçacıkları ~35 MB. V8'in yalnız temel derleyicisiyle (Liftoff) bir dönüşümden sonra RSS 588 MB, normal ayarla 744-859 MB: RAM'in büyük kısmı derlenmiş makine kodu. Kod küçüldükçe RAM de küçülür.
- Güvenlik örnekleri: dışarıya hiç istek yapılmadı; XML varlık denemesi reddedildi; makrolu belge makro çalıştırılmadan açıldı; uzantısı yanlış dosya metin olarak açıldı (TT Studio bu dosyayı motora vermeden önce türünü denetliyor).

## Veri paketi kırpma (yerel ön deneme, 256 MB seçeneği)

`scripts/trim-data.py` ile `build/data-rules.txt` uygulandı: arayüz dosyaları, simgeler, galeri ve örnek belgeler çıkarıldı; dokuz dil dışındaki yazılar ve az kullanılan aileler (Linux Libertine/Biolinum, İbranice, Ermenice, Gürcüce, Lao, Lisu, ek Arapça ve DejaVu çeşitleri) isteğe bağlı paketlere ayrıldı.

- Veri paketi 82,0 MB → 43,1 MB; ayrılan paketler toplam 30,3 MB (Libertine tek başına 20,2 MB), tamamen çıkarılan 8,6 MB.
- Yerel Chrome'da açılış RSS 601 → 512 MB, oturumdaki en yüksek RSS 1536 → 1469 MB.
- 16 örnek belgenin PDF çıktıları sayfa sayfa aynı (50 dpi, piksel farkı %0,00). Örneklerde İbranice ya da Libertine kullanan belge yok; bu yazılar için örnek eklenmeli.

## Nerede derlenir

- **GitHub'ın kendi makinesi (önerilen ilk yol):** depo açık olunca ücretsiz. TT Studio'nun bilgisayarını hiç kullanmaz, mevcut testleri aksatmaz.
- **TT-Studio-PC (yedek yol):** bilgisayarın iş öncesi kancası yalnız `tt-metadata-studio` deposunu ve iki iş akışını kabul ediyor. Bu depo için kullanmak hem kancanın hem Runner kaydının değişmesini gerektirir. Derleme saatler sürerse o sürede TT Studio testleri bekler.

## Kabul testleri

1. Excel: önceki motorda takılan dosyalar 60 saniye içinde PDF'e dönmeli ya da anlaşılır bir hatayla durmalı.
2. PowerPoint: SmartArt içeren slaytlar boş çıkmamalı.
3. Word: sayfa sayısı ve sayfa kırılımları Microsoft Office çıktısıyla aynı olmalı.
4. Tüm sayfalar Microsoft Office'in referans PDF'leriyle sayfa sayfa karşılaştırılır (sayfa sayısı, görsel fark oranı). Referans PDF'ler henüz yok.
5. Yazı tipleri: motorla gelen açık yazı tipleri ve Office yazı tiplerinin metrik eşleri (Carlito → Calibri, Caladea → Cambria, Liberation → Arial/Times/Courier) belgelenir; eşi olmayan yazı tipleri raporda listelenir.
6. Güvenlik: makro içeren, dış bağlantılı, OLE gömülü ve ZIP bombası dosyalar test edilir.
7. Mobil: gerçek iPhone Safari ölçümü olmadan mobil uyumlu sayılmaz.

## Ölçüm yöntemi

`test/run.mjs` motoru başsız Chrome'da, TT Studio'nun katı CSP'siyle (eval yok) ve yalıtılmış sayfa başlıklarıyla açar ve şunları ayrı ayrı ölçer:

- soğuk başlangıç (boş profil) ve önbellekten başlangıç (aynı profilde yeni sekme);
- tekli dönüşüm (her örnek bir kez) ve toplu dönüşüm (bütün örnekler üç tur, aynı motorla);
- ayrılan WASM belleği (`WebAssembly.Memory` boyutu) ve gerçek RAM (sekme sürecinin RSS ve PSS değeri), ayrıca oturumdaki en yüksek değerler;
- güvenlik örnekleri (makro, uzak görsel, XML varlık denemesi, yanlış uzantı) ve sayfanın dışarıya istek yapıp yapmadığı.

Bellek seçenekleri `build/variants.txt` içinde: LibreOffice'in kendi ayarı (sabit 1 GB), aynı ayar eval'siz, ve 512, 256, 128 MB başlangıç belleğiyle 4 GB'a kadar büyüyen eval'siz seçenekler. Her biri ayrı makinede derlenip ölçülür.

## Araştırılacaklar

- Bellek yetersizliğinde sekmenin çökmesini önleyen mekanizmalar (üst sınır, dosya boyutu sınırı, motoru yeniden başlatma).
- Tek iş parçacıklı, düşük bellekli mobil motor seçeneği.
- Gereksiz yazı tipleri ve ayar dosyaları; dokuz dil için yazı tiplerinin isteğe bağlı paketler hâlinde indirilmesi.
- Calc ve Impress eklendiğinde boyut ve bellek değişimi; ortak çekirdek ve ayrı indirilebilir Writer, Calc, Impress bileşenleri.

## Sıradaki adımlar

1. Depo açık yapılınca `writer` derlemesini elle başlat, raporu oku.
2. Süre, disk ve bellek sınırları yetiyorsa `calc` ve `impress`.
3. Boyut küçültme: kullanılmayan filtreleri ve kütüphaneleri çıkar, her değişikliği ölçerek dene.
4. Kabul testleri ve referans PDF karşılaştırması.
