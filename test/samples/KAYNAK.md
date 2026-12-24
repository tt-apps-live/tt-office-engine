# Test dosyalarının kaynağı

- `writer/tt-*.docx` ve `security/*`: bu proje için üretildi (MPL-2.0).
- `writer/` içindeki diğer `.docx` ve `.doc` dosyaları: Apache POI test verileri (`test-data/document/`), Apache License 2.0.
- `calc/tt-*.xlsx` ve `impress/tt-*.pptx`: bu proje için üretildi (MPL-2.0).
- `calc/` ve `impress/` içindeki diğer dosyalar: Apache POI test verileri (`test-data/spreadsheet/`, `test-data/slideshow/`), Apache License 2.0.

`security/` dosyaları: makro içeren belge, uzak görsel bağlantılı belge, XML varlık genişletme denemesi ve uzantısı yanlış dosya. Motorun bunları güvenle reddetmesi ya da makroyu çalıştırmadan ve uzak kaynağı yüklemeden açması beklenir.
