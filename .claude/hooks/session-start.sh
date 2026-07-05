#!/bin/bash
set -euo pipefail

# Claude Code on the web でのみ実行する（ローカルでは何もしない）
if [ "${CLAUDE_CODE_REMOTE:-}" != "true" ]; then
  exit 0
fi

cd "$CLAUDE_PROJECT_DIR"

# テスト実行に必要な依存（本体 + pytest）をインストール
pip install -r requirements-dev.txt
