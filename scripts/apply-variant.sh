#!/usr/bin/env bash
# Bir motor seçeneğinin derleme ve bağlama (link) ayarlarını LibreOffice kaynağına uygular.
# Kullanım: scripts/apply-variant.sh <libreoffice-kaynağı> <başlangıç-MB|stock> <noeval 0|1> [eniyileme O3|Os|Oz] [tavan-MB] [iş-parçacığı 1|0]
#   stock:      LibreOffice'in kendi bellek ayarı (sabit 1 GB, büyüme yok).
#   <MB>:       başlangıç belleği; gerektiğinde tavana kadar büyür (ALLOW_MEMORY_GROWTH).
#   noeval=1:   Embind'in eval ile kod üretmesi kapalı (-sDYNAMIC_EXECUTION=0); katı CSP için gerekli.
#   eniyileme:  derleyici eniyileme düzeyi; Os/Oz daha küçük kod üretir (derleme önbelleği ayrı tutulur).
#   tavan-MB:   WASM belleğinin üst sınırı (varsayılan 4096).
#   iş-parçacığı=0: deneysel tek iş parçacıklı motor (paylaşımlı bellek ve Worker yok). build.sh'a
#               --disable-emscripten-proxy-to-pthread eklenmesi gerekir (TT_EXTRA_CONFIG).
set -euo pipefail
SRC=${1:?kaynak}; MEM=${2:?bellek}; NOEVAL=${3:-0}; OPT=${4:-O3}; MAX=${5:-4096}; THREADS=${6:-1}
MK="$SRC/solenv/gbuild/platform/EMSCRIPTEN_INTEL_GCC.mk"
grep -q -- '-s TOTAL_MEMORY=1GB' "$MK" || { echo "beklenen bellek ayarı bulunamadı: $MK" >&2; exit 1; }
grep -q -- '^gb_COMPILEROPTFLAGS := -O3$' "$MK" || { echo "beklenen eniyileme ayarı bulunamadı: $MK" >&2; exit 1; }
if [[ "$MEM" != stock ]]; then
  [[ "$MEM" =~ ^[0-9]+$ && "$MAX" =~ ^[0-9]+$ ]] || { echo "geçersiz bellek: $MEM / $MAX" >&2; exit 2; }
  sed -i "s|-s TOTAL_MEMORY=1GB|-s INITIAL_MEMORY=${MEM}MB -s ALLOW_MEMORY_GROWTH=1 -s MAXIMUM_MEMORY=${MAX}MB|" "$MK"
fi
[[ "$NOEVAL" == 1 ]] && echo 'gb_EMSCRIPTEN_LDFLAGS += -sDYNAMIC_EXECUTION=0' >> "$MK"
case "$OPT" in
  O3) ;;
  Os|Oz) sed -i "s|^gb_COMPILEROPTFLAGS := -O3$|gb_COMPILEROPTFLAGS := -$OPT|" "$MK"; echo "gb_EMSCRIPTEN_LDFLAGS += -$OPT" >> "$MK" ;;
  *) echo "geçersiz eniyileme: $OPT" >&2; exit 2 ;;
esac
if [[ "$THREADS" == 0 ]]; then
  grep -q -- '-pthread -s USE_PTHREADS=1 ' "$MK" || { echo "beklenen iş parçacığı ayarı bulunamadı" >&2; exit 1; }
  sed -i 's|-pthread -s USE_PTHREADS=1 ||; /-sPTHREAD_POOL_SIZE=/d' "$MK"
  # unxgcc.mk bağlamaya -pthread ekliyor; bu da paylaşımlı bellek ister ve iş parçacığı olmadan derlenen
  # dış kütüphanelerle (ör. libpng) bağlamayı bozar. Yalnız WebAssembly hedefinde kaldırılır.
  echo 'gb_CXX_LINKFLAGS :=' >> "$MK"
fi
grep -n 'pthread\|PTHREAD\|MEMORY\|DYNAMIC_EXECUTION\|COMPILEROPTFLAGS :=\|^gb_EMSCRIPTEN_LDFLAGS += -O' "$MK"
