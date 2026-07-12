#!/usr/bin/env bash
# agmsg send — エージェント間メッセージ送信
# 使い方: send.sh <宛先エージェントID> <差出人エージェントID> "本文"
set -euo pipefail

if [ $# -lt 3 ]; then
  echo "usage: $0 <to> <from> <message>" >&2
  exit 1
fi

TO="$1"
FROM="$2"
shift 2
MSG="$*"

REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
INBOX="$REPO_ROOT/.agents/inbox/$TO"
mkdir -p "$INBOX"

TS="$(date +%Y%m%dT%H%M%S)"
FILE="$INBOX/${TS}_from-${FROM}.txt"

{
  echo "from: $FROM"
  echo "to: $TO"
  echo "date: $(date -Iseconds)"
  echo "---"
  echo "$MSG"
} > "$FILE"

echo "sent: $FILE"
