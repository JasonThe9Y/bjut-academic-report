#!/usr/bin/env bash
# 一键安装 bjut-academic-report（北京工业大学学业情况统计技能）
# 用法:
#   curl -fsSL https://raw.githubusercontent.com/JasonThe9Y/bjut-academic-report/main/install.sh | bash
#   bash install.sh --dir ~/.claude/skills
set -euo pipefail

REPO_OWNER="JasonThe9Y"
REPO_NAME="bjut-academic-report"
BRANCH="main"
SKILL_NAME="bjut-academic-report"
ARCHIVE_URL="https://codeload.github.com/${REPO_OWNER}/${REPO_NAME}/tar.gz/refs/heads/${BRANCH}"

usage() {
  cat <<'EOF'
用法: install.sh [--dir <技能根目录>]

不带参数时自动检测已安装的 agent，并把技能装入其 skills 目录：
  ~/.trae-cn/skills   Trae CN
  ~/.trae/skills      Trae
  ~/.claude/skills    Claude Code
  ~/.cursor/skills    Cursor
  ~/.codex/skills     Codex
  ~/.config/opencode/skills  OpenCode

示例:
  bash install.sh --dir ~/.claude/skills
EOF
}

TARGET_ROOT="${SKILLS_DIR:-}"
while [ $# -gt 0 ]; do
  case "$1" in
    --dir)
      TARGET_ROOT="${2:?--dir 缺少路径}"
      shift 2
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      TARGET_ROOT="$1"
      shift
      ;;
  esac
done

need_cmd() {
  command -v "$1" >/dev/null 2>&1 || {
    echo "错误: 需要 $1，请先安装。" >&2
    exit 1
  }
}

need_cmd tar
need_cmd mktemp

TMP_DIR="$(mktemp -d)"
trap 'rm -rf "$TMP_DIR"' EXIT

echo "→ 下载 ${REPO_OWNER}/${REPO_NAME}@${BRANCH} ..."
if command -v curl >/dev/null 2>&1; then
  curl -fsSL "$ARCHIVE_URL" -o "$TMP_DIR/pkg.tar.gz"
elif command -v wget >/dev/null 2>&1; then
  wget -qO "$TMP_DIR/pkg.tar.gz" "$ARCHIVE_URL"
else
  echo "错误: 需要 curl 或 wget。" >&2
  exit 1
fi

tar -xzf "$TMP_DIR/pkg.tar.gz" -C "$TMP_DIR"
SRC="$TMP_DIR/${REPO_NAME}-${BRANCH}"
if [ ! -f "$SRC/SKILL.md" ]; then
  echo "错误: 安装包不完整，找不到 SKILL.md。" >&2
  exit 1
fi

detect_roots() {
  [ -d "$HOME/.trae-cn" ] && echo "$HOME/.trae-cn/skills"
  [ -d "$HOME/.trae" ] && echo "$HOME/.trae/skills"
  [ -d "$HOME/.claude" ] && echo "$HOME/.claude/skills"
  [ -d "$HOME/.cursor" ] && echo "$HOME/.cursor/skills"
  [ -d "$HOME/.codex" ] && echo "$HOME/.codex/skills"
  [ -d "$HOME/.config/opencode" ] && echo "$HOME/.config/opencode/skills"
  return 0
}

install_to() {
  local root="$1"
  local dest="$root/$SKILL_NAME"
  mkdir -p "$root"
  if [ -d "$dest" ]; then
    rm -rf "$dest"
    action="更新"
  else
    action="安装"
  fi
  mkdir -p "$dest"
  cp "$SRC/SKILL.md" "$dest/SKILL.md"
  cp -R "$SRC/references" "$dest/references"
  cp -R "$SRC/scripts" "$dest/scripts"
  echo "✓ 已${action}: $dest"
}

if [ -n "$TARGET_ROOT" ]; then
  install_to "$TARGET_ROOT"
else
  ROOTS="$(detect_roots)"
  if [ -z "$ROOTS" ]; then
    echo "未检测到已安装的 agent，默认安装到 ~/.trae-cn/skills"
    install_to "$HOME/.trae-cn/skills"
  else
    while IFS= read -r root; do
      [ -n "$root" ] && install_to "$root"
    done <<< "$ROOTS"
  fi
fi

echo
echo "完成。新开一个会话即可使用，例如：「统计一下我的学业情况」。"
echo "首次运行会用浏览器请你本人完成统一身份认证登录。"
