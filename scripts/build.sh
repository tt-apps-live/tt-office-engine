#!/usr/bin/env bash
# Tek modüllü (writer, calc veya impress) başsız LibreOffice WASM derlemesi ve ölçümü.
# Kullanım: scripts/build.sh <modül> <libreoffice-kaynak-dizini> <rapor-dizini>
# Her aşamanın süresi, en yüksek bellek kullanımı (RSS) ve disk durumu rapora yazılır.
set -euo pipefail
MODULE=${1:?modül: writer, calc veya impress}
SRC=$(realpath "${2:?LibreOffice kaynak dizini}")
REPORT=$(realpath -m "${3:?rapor dizini}")
HERE=$(cd "$(dirname "$0")/.." && pwd)
case "$MODULE" in writer|calc|impress) ;; *) echo "bilinmeyen modül: $MODULE" >&2; exit 2;; esac
mkdir -p "$REPORT"
LOG="$REPORT/olcum.tsv"
[[ -f "$LOG" ]] || printf 'asama\tsure_sn\ten_yuksek_rss_mb\tcikis_kodu\tbos_disk_gb\n' > "$LOG"

disk_free() { df -BG --output=avail "$SRC" | tail -1 | tr -dc 0-9; }
stage() { # stage <ad> <komut...>
  local name=$1; shift
  local t0=$SECONDS rc=0
  /usr/bin/time -v -o "$REPORT/$name.time" "$@" > "$REPORT/$name.log" 2>&1 || rc=$?
  local rss; rss=$(awk -F': ' '/Maximum resident set size/{printf "%d", $2/1024}' "$REPORT/$name.time" 2>/dev/null || echo 0)
  printf '%s\t%d\t%s\t%d\t%s\n' "$name" $((SECONDS - t0)) "${rss:-0}" "$rc" "$(disk_free)" >> "$LOG"
  tail -n 40 "$REPORT/$name.log"
  return $rc
}

cp "$HERE/build/autogen.input.$MODULE" "$SRC/autogen.input"
# Seçeneğe özgü ek yapılandırma satırları (ör. --disable-emscripten-proxy-to-pthread).
if [[ -n "${TT_EXTRA_CONFIG:-}" ]]; then printf '%s\n' $TT_EXTRA_CONFIG >> "$SRC/autogen.input"; fi
# Dönüştürücü (test/page/driver.js) soffice.js'e gömülür; çalışma anında ayrı betik yüklenmez.
export EMSCRIPTEN_EXTRA_SOFFICE_PRE_JS="$HERE/test/page/driver.js"
cd "$SRC"
{
  echo "modul=$MODULE"
  echo "libreoffice=$(git describe --tags 2>/dev/null || cat "$HERE/build/libreoffice.tag")"
  echo "emscripten=$(emcc --version | head -1)"
  echo "cekirdek=$(nproc)"
  echo "bellek_gb=$(free -g | awk '/Mem:/{print $2}')"
  echo "takas_gb=$(free -g | awk '/Swap:/{print $2}')"
  echo "bos_disk_gb_baslangic=$(disk_free)"
} > "$REPORT/ortam.txt"

[[ -f config_host.mk ]] || stage configure ./autogen.sh
stage fetch make fetch
stage build make -j"$(nproc)"

OUT="$REPORT/cikti"
mkdir -p "$OUT"
# soffice.wasm, soffice.js, soffice.data ve dosya paketinin içerik listesi (soffice.data.js.metadata).
for f in instdir/program/soffice.wasm instdir/program/soffice.js instdir/program/soffice.data instdir/program/soffice.data.js.metadata instdir/program/soffice.worker.js; do
  [[ -e "$f" ]] && cp -L "$f" "$OUT"/
done
ls -la instdir/program/soffice* > "$REPORT/soffice-dosyalari.txt" 2>&1 || true
{
  printf 'dosya\tham_bayt\tgzip_bayt\tbrotli_bayt\n'
  for f in "$OUT"/*; do
    printf '%s\t%d\t%d\t%d\n' "$(basename "$f")" "$(stat -c %s "$f")" "$(gzip -9c "$f" | wc -c)" "$(brotli -c -q 11 "$f" | wc -c)"
  done
} > "$REPORT/boyutlar.tsv"
du -sh workdir instdir 2>/dev/null > "$REPORT/agac-boyutu.txt" || true
ccache -s > "$REPORT/ccache.txt" 2>&1 || true
cat "$LOG" "$REPORT/boyutlar.tsv"
