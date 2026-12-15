#!/bin/sh
# 把 word-standard-format 技能安装到各 AI 编程智能体的技能目录（macOS / Linux）。
#
#   ./install.sh                 安装到 ~/.agents/skills（Codex、Cursor、Gemini CLI、OpenCode、GitHub Copilot 等共用）
#   ./install.sh --claude        安装到 ~/.claude/skills（Claude Code；已通过插件市场安装的不要再装）
#   ./install.sh --all           同时安装到以上两处
#   ./install.sh --project 目录  安装到“目录/.agents/skills”，只对该项目生效
#   ./install.sh --dir 技能目录  安装到其他工具的技能目录
#   ./install.sh --link          用软链接代替复制，git pull 后自动更新（适合维护者）
#   ./install.sh --uninstall     从上述位置删除本技能（与位置参数组合使用，默认 ~/.agents/skills）
#
# 目标位置已有同名目录但不是本技能时，停止并提示，不覆盖。
set -eu

NAME="word-standard-format"
ROOT=$(cd "$(dirname "$0")" && pwd)
SRC="$ROOT/skills/$NAME"
MODE=copy
ACTION=install
TARGETS=""

usage() { sed -n '2,13p' "$0" | sed 's/^# \{0,1\}//'; exit "${1:-0}"; }
add() { TARGETS="$TARGETS
$1"; }

while [ $# -gt 0 ]; do
  case "$1" in
    --agents) add "$HOME/.agents/skills" ;;
    --claude) add "$HOME/.claude/skills" ;;
    --all) add "$HOME/.agents/skills"; add "$HOME/.claude/skills" ;;
    --project) [ $# -ge 2 ] || usage 1; add "$(cd "$2" && pwd)/.agents/skills"; shift ;;
    --dir) [ $# -ge 2 ] || usage 1; add "$2"; shift ;;
    --link) MODE=link ;;
    --uninstall) ACTION=uninstall ;;
    -h|--help) usage 0 ;;
    *) echo "未知参数：$1" >&2; usage 1 ;;
  esac
  shift
done
[ -n "$TARGETS" ] || add "$HOME/.agents/skills"
[ -f "$SRC/SKILL.md" ] || { echo "找不到 $SRC/SKILL.md，请在仓库根目录运行本脚本" >&2; exit 1; }

# 目标是否为本技能：SKILL.md 中 name 为本技能，或是指向已不存在位置的旧软链接
is_ours() {
  if [ -L "$1" ] && [ ! -e "$1" ]; then return 0; fi
  [ -f "$1/SKILL.md" ] && grep -q "^name: $NAME\$" "$1/SKILL.md"
}

status=0
set -f
OLDIFS=$IFS
IFS='
'
for dir in $TARGETS; do
  IFS=$OLDIFS
  [ -n "$dir" ] || continue
  dest="$dir/$NAME"
  if [ "$ACTION" = uninstall ]; then
    if [ ! -e "$dest" ] && [ ! -L "$dest" ]; then
      echo "未安装：$dest"
    elif is_ours "$dest"; then
      rm -rf "$dest" && echo "已删除：$dest"
    else
      echo "跳过：$dest 不是本技能，未删除" >&2; status=1
    fi
    continue
  fi
  if [ -e "$dest" ] || [ -L "$dest" ]; then
    if ! is_ours "$dest"; then
      echo "停止：$dest 已存在且不是本技能，请先手动处理" >&2; exit 1
    fi
  fi
  mkdir -p "$dir"
  if [ "$MODE" = link ]; then
    rm -rf "$dest"
    ln -s "$SRC" "$dest"
    echo "已链接：$dest -> $SRC"
  else
    tmp="$dir/.$NAME.tmp.$$"
    rm -rf "$tmp"
    mkdir -p "$tmp"
    (cd "$SRC" && tar cf - --exclude __pycache__ --exclude .DS_Store .) | (cd "$tmp" && tar xf -)
    rm -rf "$dest"
    mv "$tmp" "$dest"
    echo "已安装：$dest"
  fi
done
IFS=$OLDIFS
set +f

if [ "$ACTION" = install ] && [ "$status" -eq 0 ]; then
  echo "重启所用的智能体工具后生效。首次运行会自动安装 python-docx、lxml（需要 Python 3.9 及以上并联网）。"
fi
exit "$status"
