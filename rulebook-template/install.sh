#!/usr/bin/env bash
# マルチエージェント共存ルールブック 導入スクリプト
#
# 使い方:
#   ./install.sh /path/to/project           # 新規導入
#   ./install.sh /path/to/project --force   # 既存の AGENTS.md 等を上書き
#
# 導入後にやること:
#   1. <project>/AGENTS.md の「§9 プロジェクト固有情報」の TODO を埋める
#   2. 必要なら §1 の参加エージェント表を編集する
set -euo pipefail

if [ $# -lt 1 ]; then
  echo "usage: $0 <target-project-dir> [--force]" >&2
  exit 1
fi

TARGET="$1"
FORCE="${2:-}"
SRC="$(cd "$(dirname "$0")" && pwd)"

if [ ! -d "$TARGET" ]; then
  echo "error: directory not found: $TARGET" >&2
  exit 1
fi

copy_file() {
  local src="$1" dst="$2"
  if [ -e "$dst" ] && [ "$FORCE" != "--force" ]; then
    echo "skip (exists): $dst    ※上書きするには --force"
    return
  fi
  mkdir -p "$(dirname "$dst")"
  cp "$src" "$dst"
  echo "installed: $dst"
}

# 規約本体
copy_file "$SRC/AGENTS.md" "$TARGET/AGENTS.md"
copy_file "$SRC/CLAUDE.md" "$TARGET/CLAUDE.md"

# agmsg スクリプト
copy_file "$SRC/agents/agmsg/send.sh"  "$TARGET/.agents/agmsg/send.sh"
copy_file "$SRC/agents/agmsg/inbox.sh" "$TARGET/.agents/agmsg/inbox.sh"
chmod +x "$TARGET/.agents/agmsg/send.sh" "$TARGET/.agents/agmsg/inbox.sh"

# 受信箱（エージェントIDごと。AGENTS.md §1 を変えたらここも合わせる）
for agent in claude codex; do
  mkdir -p "$TARGET/.agents/inbox/$agent"
  touch "$TARGET/.agents/inbox/$agent/.gitkeep"
done

# .gitignore に運用ファイルの除外を追記（重複追記はしない）
GITIGNORE="$TARGET/.gitignore"
add_ignore() {
  local line="$1"
  if [ ! -f "$GITIGNORE" ] || ! grep -qxF "$line" "$GITIGNORE"; then
    echo "$line" >> "$GITIGNORE"
    echo "gitignore: $line"
  fi
}
add_ignore ".agents/inbox/*/*.txt"
add_ignore ".agents/inbox/*/archive/"

echo
echo "導入完了。次にやること:"
echo "  1. $TARGET/AGENTS.md の §9「プロジェクト固有情報」の TODO を埋める"
echo "  2. 参加エージェントが claude/codex 以外にもいる場合は §1 の表と .agents/inbox/ を追加する"
