#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PYTHON_BIN="${PYTHON_BIN:-python3}"

if ! command -v "${PYTHON_BIN}" >/dev/null 2>&1; then
  echo "ERROR: python3 is required to build DocxToMarkdown.xlsm on Linux/macOS." >&2
  exit 1
fi

OUTPUT_PATH="${1:-${SCRIPT_DIR}/DocxToMarkdown.xlsm}"

echo "Building DocxToMarkdown.xlsm offline using ${PYTHON_BIN}..."
"${PYTHON_BIN}" "${SCRIPT_DIR}/scripts/build_xlsm.py" \
  --vba-dir "${SCRIPT_DIR}/src/vba" \
  --output "${OUTPUT_PATH}"
