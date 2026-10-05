#!/usr/bin/env bash
# 画面の通し試験(開発用・Excel 不要)。Excel の代わりに golden を使うアプリを起動して、
# Playwright で全部の画面・ボタン・ダイアログを操作する。
#   tests/e2e/run.sh [結果フォルダ]
# 要るもの: node と playwright(NODE_PATH で見つかること)、Chromium(CHROMIUM で場所を指定可)
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
OUT="${1:-$(mktemp -d)}"; mkdir -p "$OUT"
WORK="$(mktemp -d)"; LOCAL="$(mktemp -d)"
export FORMAT_CONVERTER_LOCAL_DIR="$LOCAL" FORMAT_CONVERTER_CONFIG_PATH="$LOCAL/user_config.json"
export FORMAT_CONVERTER_LOG_DIR="$LOCAL/logs" FORMAT_CONVERTER_WORK_DIR="$LOCAL/work"
export NO_PROXY=127.0.0.1,localhost no_proxy=127.0.0.1,localhost FAKE_EXCEL_DELAY="${FAKE_EXCEL_DELAY:-0.6}"
# 試験の材料: 旧書式4冊(英字名・日本語名)・読めないブック・Excel 以外・原紙のコピー・説明書
for c in 7-1-2 7-3-1-1 11-3-1 14-5; do cp "$ROOT/analysis/fixtures/old/$c.xls" "$WORK/"; done
cp "$ROOT/analysis/fixtures/old/7-1-2.xls" "$WORK/7-1-2_押し加工品段替え作業.xls"
cp "$ROOT/analysis/fixtures/old/7-1-2.xls" "$WORK/unknown.xls"
cp "$ROOT/analysis/fixtures/old/7-1-2.xls" "$WORK/noscript.xls"
cp "$ROOT/analysis/fixtures/old/7-1-2.xls" "$WORK/slow.xls"
echo "memo" > "$WORK/memo.txt"
cp "$ROOT/templates_xlsx/原紙_作業標準.xlsx" "$WORK/原紙_コピー.xlsx"
echo "<html><body>説明書</body></html>" > "$WORK/説明書.html"
LOG="$OUT/server.log"
python3 "$ROOT/tests/e2e/fake_excel_server.py" > "$LOG" 2>&1 &
SERVER_PID=$!
for i in $(seq 1 40); do grep -q "準備状態: ready=True" "$LOG" 2>/dev/null && break; sleep 0.5; done
URL="$(grep -o 'http://127.0.0.1:[0-9]*/?t=[A-Za-z0-9_-]*' "$LOG" | head -1)"
echo "app: $URL  work: $WORK  out: $OUT"
set +e
node "$ROOT/tests/e2e/e2e.mjs" "$URL" "$WORK" "$OUT"
code=$?
set -e
# 終了ボタンの試験で止まっているはず。残っていれば止める
kill "$SERVER_PID" 2>/dev/null || true
exit $code
