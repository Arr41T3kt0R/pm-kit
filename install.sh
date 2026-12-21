#!/usr/bin/env bash
# Installs the pm-kit skill set. The skills follow the Agent Skills standard (agentskills.io) and use no
# harness-specific tools, so one copy serves every harness:
#   ~/.agents/skills   the shared folder: Codex, OpenCode, Gemini CLI, DeepSeek Harness and other harnesses
#                      that read the standard
#   ~/.claude/skills   links to the same folders, for Claude Code
# Commands and agents below are optional extras for Claude Code and OpenCode; the skills work without them.
# A harness that reads none of these folders: add adapters/AGENTS.snippet.md to its AGENTS.md or system prompt.
#   ./install.sh          copies the skills to ~/.agents/skills and connects them to the tools
#   ./install.sh --link   links to the repository folders (for working on the skills)
#   ./install.sh --agent  also installs the Claude Code subagents
set -euo pipefail
REPO="$(cd "$(dirname "$0")" && pwd)"
MODE=copy; AGENT=0
for a in "$@"; do
  case "$a" in
    --link) MODE=link ;;
    --agent) AGENT=1 ;;
    *) echo "unknown option: $a" >&2; exit 2 ;;
  esac
done

backup() {  # never delete someone else's file or folder, rename it instead
  if [ -e "$1" ] && [ ! -L "$1" ]; then mv "$1" "$1.bak-$(date +%Y%m%d%H%M%S)"; echo "  old version saved: $1.bak-*"; fi
  if [ -L "$1" ]; then rm "$1"; fi
}

mkdir -p "$HOME/.agents/skills" "$HOME/.claude/skills"
for SRC in "$REPO"/skills/*/; do
  SRC="${SRC%/}"; NAME="$(basename "$SRC")"; DEST="$HOME/.agents/skills/$NAME"
  if [ -d "$DEST" ] && [ ! -L "$DEST" ] && grep -q "^name: $NAME$" "$DEST/SKILL.md" 2>/dev/null; then
    rm -rf "$DEST"  # earlier install of this same skill: update in place
  fi
  backup "$DEST"
  if [ "$MODE" = link ]; then ln -s "$SRC" "$DEST"; else cp -R "$SRC" "$DEST"; fi
  if [ "$(readlink "$HOME/.claude/skills/$NAME" 2>/dev/null)" != "$DEST" ]; then
    backup "$HOME/.claude/skills/$NAME"
    ln -s "$DEST" "$HOME/.claude/skills/$NAME"
  fi
  echo "Skill $NAME: $DEST"
done
echo "Codex, OpenCode, Gemini CLI, DeepSeek Harness and others read ~/.agents/skills, Claude Code reads ~/.claude/skills"

mkdir -p "$HOME/.config/opencode/commands"
cp "$REPO"/commands/*.md "$HOME/.config/opencode/commands/"
# the kit installs no primary OpenCode agent; remove the PM and Presentations modes of earlier versions, leave other files alone
for A in PM Presentations; do
  F="$HOME/.config/opencode/agents/$A.md"
  if grep -qE "^tags: \[primary, (project-management|presentations)" "$F" 2>/dev/null; then rm -f "$F"; fi
done
echo "OpenCode: commands /pm, /pm-plan, /pm-status and others"
mkdir -p "$HOME/.claude/commands"
for C in "$REPO"/commands/*.md; do
  [ "$(basename "$C")" = pptx-deck.md ] || cp "$C" "$HOME/.claude/commands/"  # in Claude Code this name is already taken by the skill
done
echo "Claude Code: commands /pm, /pm-plan, /pm-status and others"

if [ "$AGENT" = 1 ]; then
  mkdir -p "$HOME/.claude/agents"
  cp "$REPO"/adapters/claude/*.md "$HOME/.claude/agents/"
  echo "Claude Code: subagents pm-kit and pptx-deck"
fi

PY="${PYTHON:-python3}"
if command -v "$PY" >/dev/null 2>&1; then
  PKGS=("python-pptx==1.0.2" "openpyxl>=3.1,<4")
  PIP=("$PY" -m pip install -q --disable-pip-version-check --user)
  # the second try is for a Python that refuses user installs without the flag (PEP 668)
  "$PY" -c "import pptx, openpyxl" 2>/dev/null || "${PIP[@]}" "${PKGS[@]}" 2>/dev/null \
    || "${PIP[@]}" --break-system-packages "${PKGS[@]}" \
    || echo "Could not install python-pptx and openpyxl: the skills will try again on first use"
  echo "Done."
else
  echo "Python 3 is required: https://www.python.org/downloads/ - install it and run the installer again"
fi
echo "Start with /pm. In Codex: \$pm-kit or just ask in your own words"
