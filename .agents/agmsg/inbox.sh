#!/usr/bin/env bash
# agmsg inbox — 自分宛メッセージの確認（表示後は archive/ へ移動して既読化）
# 使い方: inbox.sh <自分のエージェントID> [--peek]
#   --peek を付けると既読化せず表示のみ行う
set -euo pipefail

if [ $# -lt 1 ]; then
  echo "usage: $0 <agent-id> [--peek]" >&2
  exit 1
fi

ME="$1"
PEEK="${2:-}"

REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
INBOX="$REPO_ROOT/.agents/inbox/$ME"
ARCHIVE="$INBOX/archive"
mkdir -p "$INBOX" "$ARCHIVE"

shopt -s nullglob
FILES=("$INBOX"/*.txt)

if [ ${#FILES[@]} -eq 0 ]; then
  echo "No new messages."
  exit 0
fi

for f in "${FILES[@]}"; do
  echo "===== $(basename "$f") ====="
  cat "$f"
  echo
  if [ "$PEEK" != "--peek" ]; then
    mv "$f" "$ARCHIVE/"
  fi
done
