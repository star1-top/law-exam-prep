#!/usr/bin/env bash
set -euo pipefail

REPO_URL="https://github.com/star1-top/law-exam-prep.git"
SKILL_NAME="law-exam-prep"

install_to_dir() {
  local target_base="$1"
  local dest="${target_base}/${SKILL_NAME}"
  mkdir -p "${target_base}"
  if [ -d "${dest}/.git" ]; then
    echo "↻ Updating existing ${SKILL_NAME} in ${dest} ..."
    git -C "${dest}" pull --ff-only
  elif [ -e "${dest}" ]; then
    echo "! Target ${dest} already exists (skipping clone)."
  else
    echo "↓ Installing ${SKILL_NAME} to ${dest} ..."
    git clone --depth 1 "${REPO_URL}" "${dest}"
  fi
}

TARGET="${1:-auto}"

case "${TARGET}" in
  claude|--claude)
    install_to_dir "${HOME}/.claude/skills"
    ;;
  agents|--agents)
    install_to_dir "${HOME}/.agents/skills"
    ;;
  all|--all)
    install_to_dir "${HOME}/.agents/skills"
    install_to_dir "${HOME}/.claude/skills"
    ;;
  auto)
    install_to_dir "${HOME}/.agents/skills"
    if [ -d "${HOME}/.claude" ]; then
      ln -sfn "${HOME}/.agents/skills/${SKILL_NAME}" "${HOME}/.claude/skills/${SKILL_NAME}" 2>/dev/null || {
        mkdir -p "${HOME}/.claude/skills"
        ln -sfn "${HOME}/.agents/skills/${SKILL_NAME}" "${HOME}/.claude/skills/${SKILL_NAME}"
      }
      echo "✓ Linked into ~/.claude/skills/${SKILL_NAME} for Claude Code"
    fi
    ;;
  *)
    install_to_dir "${TARGET}"
    ;;
esac

echo "✅ law-exam-prep installed successfully!"
