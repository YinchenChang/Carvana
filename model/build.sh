#!/usr/bin/env bash
# Carvana 個股模型一鍵建置（2026-12-18 起：輸入讀 model/data/inputs/in.csv、事實讀 model/data/facts/*.csv，
# 公式由 tools/textdb/engine.py 計算；不需要 LibreOffice）。
# 用法：bash model/build.sh <輸出.xlsx>          例：bash model/build.sh model/dist/20261218_Carvana個股模型_v0.4.0.xlsx
#       SENS=1 bash model/build.sh <輸出.xlsx>   先重跑敏感度（改了輸入或公式時）
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
export PATH="$ROOT/tools/textdb/bin:$PATH"          # soffice 替身：由程式計算
OUT="$1"; TMP="$(mktemp -d)"
if [ "${SENS:-0}" = "1" ]; then python3 "$ROOT/model/scripts/sens.py" --jobs "${JOBS:-4}"; fi
CVNA_ROWMAP="$TMP/rowmap.json" python3 "$ROOT/model/build_carvana.py" "$TMP/raw.xlsx"
soffice --headless --calc --convert-to xlsx --outdir "$TMP/out" "$TMP/raw.xlsx"
cp "$TMP/out/raw.xlsx" "$OUT"
cp "$TMP/rowmap.json" "$ROOT/model/data/rowmap_current.json"
python3 "$ROOT/tools/textdb/engine.py" "$OUT"
echo "built $OUT"
