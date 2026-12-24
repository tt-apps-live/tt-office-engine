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
