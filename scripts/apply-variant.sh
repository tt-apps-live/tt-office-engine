#!/usr/bin/env bash
# Bir motor seçeneğinin bellek ve güvenlik bağlama (link) ayarlarını LibreOffice kaynağına uygular.
# Kullanım: scripts/apply-variant.sh <libreoffice-kaynağı> <başlangıç-MB veya stock> <noeval: 0|1>
#   stock: LibreOffice'in kendi ayarı (sabit 1 GB, büyüme yok).
#   <MB>:  başlangıç belleği MB; gerektiğinde 4 GB'a kadar büyür (ALLOW_MEMORY_GROWTH).
#   noeval=1: Embind'in eval ile kod üretmesini kapatır (-sDYNAMIC_EXECUTION=0), katı CSP için.
set -euo pipefail
SRC=${1:?kaynak}; MEM=${2:?bellek}; NOEVAL=${3:-0}
MK="$SRC/solenv/gbuild/platform/EMSCRIPTEN_INTEL_GCC.mk"
grep -q -- '-s TOTAL_MEMORY=1GB' "$MK" || { echo "beklenen bellek ayarı bulunamadı: $MK" >&2; exit 1; }
if [[ "$MEM" != stock ]]; then
  [[ "$MEM" =~ ^[0-9]+$ ]] || { echo "geçersiz bellek: $MEM" >&2; exit 2; }
  sed -i "s|-s TOTAL_MEMORY=1GB|-s INITIAL_MEMORY=${MEM}MB -s ALLOW_MEMORY_GROWTH=1 -s MAXIMUM_MEMORY=4GB|" "$MK"
fi
if [[ "$NOEVAL" == 1 ]]; then
  echo 'gb_EMSCRIPTEN_LDFLAGS += -sDYNAMIC_EXECUTION=0' >> "$MK"
fi
grep -n 'MEMORY\|DYNAMIC_EXECUTION' "$MK"
