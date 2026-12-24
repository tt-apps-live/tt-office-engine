# Ortak veri paketi

Writer, Calc ve Impress motorları ayrı derlenir; kodları (soffice.wasm) birleştirilemez. Emscripten'de
dinamik bağlama iş parçacıklarıyla birlikte deneysel, yan modüller de eval istiyor; bu katı CSP ile çelişir.
Ama veri paketlerinin (yazı tipleri, ayarlar, kayıt dosyaları) çoğu bayt bayt aynı. Bu yüzden veri iki
pakete bölünür:

| Dosya | İçerik | Ne zaman indirilir |
| --- | --- | --- |
| `ortak-<sha>.data` | bütün modüllerde aynı içerikli dosyalar | ilk motor açılışında bir kez; sonra tarayıcıda saklanır |
| `<modül>.data` | yalnız o modüle ait dosyalar | o modül ilk kez açılınca |
| `<modül>.data.js.metadata` | Emscripten yükleyicisinin dosya listesi | modülle birlikte |

`scripts/split-data.py`, derlenmiş (kırpılmış) modül paketlerinden bu üç çıktıyı üretir. Metadata'daki
ofsetler ortak paket ile modül paketinin art arda eklenmiş hâline göredir: sayfa iki paketi indirir, her
parçayı SHA-256 ile doğrular, birleştirir ve `Module.getPreloadedPackage` ile yükleyiciye verir. Motorun
kendisinde değişiklik gerekmez.

## Ölçüm (24 Aralık 2026, kırpılmış paketler)

| Paket | Dosya | Ham | gzip |
| --- | --- | --- | --- |
| ortak | 703 | 38,4 MB | 13,1 MB |
| writer | 561 | 4,7 MB | 0,28 MB |
| calc | 245 | 2,8 MB | 0,17 MB |

Writer, ortak + writer paketlerinin birleşimiyle çalıştırıldı: 16 örnek belgenin PDF'leri tek paketle
alınanlarla piksel piksel aynı çıktı. Calc paketi O3 derlemesinden alındı; Oz derlemeleri bitince ölçüm
Impress ile birlikte yenilenecek. Ortak paketin içeriği her derlemede değişebilir; adı içerik özetini
taşıdığı için eski sürüm tarayıcıda yanlışlıkla kullanılmaz.

## Aynı anda tek motor

Her motor kendi çerçevesinde çalışır ve 250–650 MB WASM belleği ayırır; bellek geri verilmez. Bu yüzden
sayfa yeni bir modül açmadan önce çalışan motorun çerçevesini kaldırır. Kuyruktaki belgeler ve biten
çıktılar sayfada tutulduğu için kaybolmaz.
