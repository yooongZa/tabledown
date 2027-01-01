#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
DIST="${TABLEDOWN_DIST:-$ROOT/dist}"
APP="$DIST/Tabledown.app"
ZIP="$DIST/Tabledown.zip"
VERIFY_DIR="$(mktemp -d)"

trap 'rm -rf "$VERIFY_DIR"' EXIT

cd "$ROOT"
PYTHON="${TABLEDOWN_PYTHON:-$ROOT/.venv-macos/bin/python}"
if [[ -z "${TABLEDOWN_PYTHON:-}" && ! -x "$PYTHON" ]]; then PYTHON="$ROOT/.venv/bin/python"; fi
mkdir -p "$DIST"

APP_STAGE="$VERIFY_DIR/Tabledown.app"
"$PYTHON" scripts/macos_bundle.py build "$APP_STAGE"
"$PYTHON" scripts/macos_bundle.py sign --identity - "$APP_STAGE"
rm -rf "$APP" "$ZIP"
mv "$APP_STAGE" "$APP"

ditto -c -k --keepParent --norsrc --noextattr --noqtn --noacl \
  --zlibCompressionLevel 9 "$APP" "$ZIP"
ditto -x -k "$ZIP" "$VERIFY_DIR"
"$PYTHON" scripts/macos_bundle.py verify --identity - "$VERIFY_DIR/Tabledown.app"

du -sh "$APP" "$ZIP"
