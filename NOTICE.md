# Lisanslar

- Bu deponun kendi betikleri ve belgeleri: MPL-2.0 (`LICENSE`).
- Derlenen motor LibreOffice kaynağından üretilir. LibreOffice kodu MPL-2.0 lisanslıdır; bazı eski dosyalar ayrıca LGPLv3+ altında da sunulur. Derleme sırasında indirilen üçüncü taraf kütüphanelerin (ör. freetype, harfbuzz, icu, libxml2, zlib) lisansları LibreOffice kaynağındaki `readlicense_oo/license/` ve `external/*/` altında durur.
- Motor dosyaları dağıtılırken bu lisans metinleri motorla birlikte yayımlanır ve kullanılan LibreOffice sürümünün kaynağına bağlantı verilir.
- Motoru kullanan uygulama motoru ayrı dosyalar olarak yükler. MPL-2.0 dosya düzeyinde bir lisanstır: motor dosyalarında yapılan değişiklikler açık kalır, motoru yükleyen uygulamanın kendi kodu bu lisansa bağlanmaz.
