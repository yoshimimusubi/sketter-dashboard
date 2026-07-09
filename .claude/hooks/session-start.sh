#!/usr/bin/env bash
# SessionStart hook — Claude Code (web/remote) セッション開始時に依存関係を用意する。
# 目的: Web版セッションで毎回手動 pip install する手間をなくし、すぐに
#       `streamlit run app.py` やテスト実行ができる状態にする。
set -euo pipefail

cd "$(dirname "$0")/../.." || exit 0

if [ -f requirements.txt ]; then
  echo "[session-start] installing Python dependencies..."
  python -m pip install --quiet --disable-pip-version-check -r requirements.txt || {
    echo "[session-start] pip install に失敗しました（ネットワーク制限の可能性）。手動で 'pip install -r requirements.txt' を実行してください。"
    exit 0
  }
  echo "[session-start] done."
fi
