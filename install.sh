#!/usr/bin/env bash
# Install source-data-audit into ~/.agents/skills and link to detected AI coding agents.
set -euo pipefail

SKILL_NAME="source-data-audit"
SRC_DIR="$(cd "$(dirname "$0")" && pwd)"
CANONICAL_DIR="${HOME}/.agents/skills/${SKILL_NAME}"

mkdir -p "${HOME}/.agents/skills"

if [ "${SRC_DIR}" != "${CANONICAL_DIR}" ]; then
  rm -rf "${CANONICAL_DIR}"
  cp -R "${SRC_DIR}" "${CANONICAL_DIR}"
  rm -rf "${CANONICAL_DIR}/.git" "${CANONICAL_DIR}/examples/demo_out" "${CANONICAL_DIR}/examples/demo_source_data.xlsx"
fi
chmod +x "${CANONICAL_DIR}/scripts/"*.py

TARGETS=(
  "${HOME}/.claude/skills"
  "${HOME}/.codex/skills"
  "${HOME}/.gemini/skills"
  "${HOME}/.gemini/config/skills"
  "${HOME}/.dsh/skills"
  "${HOME}/.workbuddy/skills"
  "${HOME}/.codebuddy/skills"
  "${HOME}/.cursor/skills"
)

echo "Canonical skill installed at: ${CANONICAL_DIR}"
for base in "${TARGETS[@]}"; do
  parent_dir="$(dirname "${base}")"
  if [ -d "${parent_dir}" ]; then
    mkdir -p "${base}"
    rm -rf "${base}/${SKILL_NAME}"
    ln -sfn "${CANONICAL_DIR}" "${base}/${SKILL_NAME}"
    echo "  Linked -> ${base}/${SKILL_NAME}"
  fi
done
echo "Done. Start a new session in your agent to load ${SKILL_NAME}."
