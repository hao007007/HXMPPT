#!/usr/bin/env bash
# Install HXMPPT as a skill for common agent harnesses.
#
# Creates symlinks from the standard skill directories to this folder, so
# there is exactly ONE copy to maintain and updates propagate immediately.
# Existing non-symlink installs are backed up once (suffix .bak-<timestamp>).
#
# Usage:
#   ./install.sh                 # install into all detected locations
#   ./install.sh ~/.claude/skills  # install into one explicit location
#
set -euo pipefail

SKILL_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILL_NAME="$(basename "$SKILL_ROOT")"

DEFAULT_TARGETS=(
  "$HOME/.claude/skills/$SKILL_NAME"
  "$HOME/.workbuddy/skills/$SKILL_NAME"
)

targets=("${@:-${DEFAULT_TARGETS[@]}}")

for target in "${targets[@]}"; do
  parent="$(dirname "$target")"
  mkdir -p "$parent"
  if [ -e "$target" ] || [ -L "$target" ]; then
    if [ "$(readlink "$target" 2>/dev/null || true)" = "$SKILL_ROOT" ]; then
      echo "ok: already installed (symlink) -> $target"
      continue
    fi
    backup="$target.bak-$(date +%Y%m%d-%H%M%S)"
    echo "note: moving existing install to $backup"
    mv "$target" "$backup"
  fi
  ln -s "$SKILL_ROOT" "$target"
  echo "installed -> $target"
done

echo
echo "Python dependencies are auto-installed on first export run"
echo "(opt out with HXMPPT_NO_INSTALL=1). To pre-install them:"
echo "  python3 -m pip install -r '$SKILL_ROOT/requirements.txt'"
