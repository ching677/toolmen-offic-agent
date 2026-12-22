#!/usr/bin/env bash
# Builds dist/ToolmenOfficeAgent.app. Must run on a Mac: PyInstaller cannot cross-compile.
set -euo pipefail
cd "$(dirname "$0")"
uv sync --extra dev
uv run pyinstaller --noconfirm ToolmenOfficeAgent.spec
echo "Built: $(pwd)/dist/ToolmenOfficeAgent.app"
