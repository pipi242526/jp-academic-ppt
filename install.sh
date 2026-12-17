#!/usr/bin/env bash
set -euo pipefail

# Universal installer for jp-academic-ppt across Claude Code, OpenAI Codex, and Antigravity.
# Usage:
#   ./install.sh --claude        # Install as Claude Code plugin (via local marketplace)
#   ./install.sh --claude-skill  # Copy standalone skill into ~/.claude/skills/jp-academic-ppt
#   ./install.sh --codex         # Install as OpenAI Codex plugin (or fallback to ~/.agents/skills/)
#   ./install.sh --codex-skill   # Copy standalone skill into ~/.agents/skills/jp-academic-ppt
#   ./install.sh --antigravity   # Install as Antigravity global plugin (~/.gemini/config/plugins/)
#   ./install.sh --all           # Install for Claude Code, Codex, and Antigravity

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PLUGIN_SRC="${REPO_DIR}/plugins/jp-academic-ppt"
SKILL_SRC="${PLUGIN_SRC}/skills/jp-academic-ppt"
PLUGIN_NAME="jp-academic-ppt"
MARKETPLACE_NAME="jp-academic-ppt-marketplace"

usage() {
  cat <<'EOF'
Usage: ./install.sh [OPTION...]

Options:
  --claude        Register local marketplace and install plugin in Claude Code
  --claude-skill  Install standalone skill into ~/.claude/skills/jp-academic-ppt
  --codex         Register local marketplace and install plugin in OpenAI Codex
  --codex-skill   Install standalone skill into ~/.agents/skills/jp-academic-ppt
  --antigravity   Install plugin bundle into ~/.gemini/config/plugins/jp-academic-ppt
  --all           Run --claude, --codex, and --antigravity
  -h, --help      Show this help message
EOF
}

copy_dir_clean() {
  local src="$1"
  local dst="$2"
  local stage backup
  mkdir -p "$(dirname "$dst")"
  stage="$(mktemp -d "${dst}.stage.XXXXXX")"
  cp -R "$src/." "$stage/"
  find "$stage" -name "__pycache__" -type d -prune -exec rm -rf {} +
  find "$stage" -name ".DS_Store" -delete
  if [[ -e "$dst" || -L "$dst" ]]; then
    mkdir -p "$HOME/.local/share/$PLUGIN_NAME/backups"
    backup="$(mktemp -d "$HOME/.local/share/$PLUGIN_NAME/backups/previous.XXXXXX")"
    mv "$dst" "$backup/$PLUGIN_NAME"
    echo "Previous copy preserved at $backup/$PLUGIN_NAME"
  fi
  if ! mv "$stage" "$dst"; then
    if [[ -n "${backup:-}" ]]; then mv "$backup/$PLUGIN_NAME" "$dst"; fi
    return 1
  fi
}

install_claude_plugin() {
  if command -v claude >/dev/null 2>&1; then
    echo "[Claude Code] Adding local marketplace: ${REPO_DIR}"
    claude plugin marketplace add "${REPO_DIR}" || echo "[Claude Code] Reusing an existing marketplace if available." >&2
    echo "[Claude Code] Installing ${PLUGIN_NAME}@${MARKETPLACE_NAME}"
    claude plugin install "${PLUGIN_NAME}@${MARKETPLACE_NAME}"
  else
    echo "[Claude Code] 'claude' CLI not found; falling back to standalone skill copy (~/.claude/skills/${PLUGIN_NAME})"
    install_claude_skill
  fi
}

install_claude_skill() {
  local dst="${HOME}/.claude/skills/${PLUGIN_NAME}"
  copy_dir_clean "${SKILL_SRC}" "${dst}"
  echo "[Claude Code] Installed standalone skill -> ${dst}"
}

install_codex_plugin() {
  if command -v codex >/dev/null 2>&1; then
    echo "[Codex] Adding local marketplace: ${REPO_DIR}"
    if codex plugin marketplace add "${REPO_DIR}" && codex plugin add "${PLUGIN_NAME}@${MARKETPLACE_NAME}"; then
      echo "[Codex] Installed plugin ${PLUGIN_NAME}@${MARKETPLACE_NAME}"
      return 0
    fi
    echo "[Codex] Plugin install failed. Check the marketplace or explicitly use --codex-skill." >&2
    return 1
  else
    echo "[Codex] 'codex' CLI not found; falling back to standalone skill copy (~/.agents/skills/${PLUGIN_NAME})"
  fi
  install_codex_skill
}

install_codex_skill() {
  local dst="${HOME}/.agents/skills/${PLUGIN_NAME}"
  copy_dir_clean "${SKILL_SRC}" "${dst}"
  echo "[Codex] Installed standalone skill -> ${dst}"
}

install_antigravity_plugin() {
  local dst="${HOME}/.gemini/config/plugins/${PLUGIN_NAME}"
  copy_dir_clean "${PLUGIN_SRC}" "${dst}"
  echo "[Antigravity] Installed plugin -> ${dst}"
}

if [[ $# -eq 0 ]]; then
  usage
  exit 1
fi

for arg in "$@"; do
  case "$arg" in
    --claude)       install_claude_plugin ;;
    --claude-skill) install_claude_skill ;;
    --codex)        install_codex_plugin ;;
    --codex-skill)  install_codex_skill ;;
    --antigravity)  install_antigravity_plugin ;;
    --all)
      install_claude_plugin
      install_codex_plugin
      install_antigravity_plugin
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "Unknown option: $arg" >&2
      usage
      exit 1
      ;;
  esac
done

echo "Done."
