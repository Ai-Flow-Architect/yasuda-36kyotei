#!/usr/bin/env bash
# 画面確認用（竹）：確認用の材料フォルダを指定して Streamlit を起動する。e-Gov へは何も送らない。
# 使い方: bash tools/run_take_demo.sh <材料フォルダ>   → ブラウザで http://localhost:8611
set -eu
cd "$(dirname "$0")/.."
DEMO="${1:?材料フォルダを指定してください（tools/make_take_demo.py の出力）}"
[ -f "$DEMO/事業所一覧.xlsx" ] || python3 tools/make_take_demo.py "$DEMO"
export KYOTEI_STATUS_PATH="$DEMO/kyotei_status.json"
export KYOTEI_OFFICE_TOOL="$DEMO/事務所ツール.html"
exec python3 -m streamlit run app.py --server.port 8611 --browser.gatherUsageStats false
