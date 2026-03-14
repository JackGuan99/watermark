#!/usr/bin/env bash
set -euo pipefail

ENV_NAME="${1:-ppt_mask_env}"
APP_NAME="${2:-PPTWatermarkApp_v2.1_mac}"
USE_CONDA="${USE_CONDA:-1}"

cd "$(dirname "$0")"

if [[ "$USE_CONDA" == "1" ]]; then
  if ! command -v conda >/dev/null 2>&1; then
    echo "Error: conda is not installed. Install conda or set USE_CONDA=0."
    exit 1
  fi

  eval "$(conda shell.bash hook)"
  conda activate "$ENV_NAME"
fi

python -c "import PyInstaller" >/dev/null 2>&1 || python -m pip install -r requirements-build.txt

pyinstaller --noconfirm --clean --windowed --name "$APP_NAME" ppt_watermark_gui.py

APP_PATH="dist/${APP_NAME}.app"
if [[ ! -d "$APP_PATH" ]]; then
  echo "Build failed: app bundle not found at $APP_PATH"
  exit 1
fi

DMG_PATH="dist/${APP_NAME}.dmg"
if command -v hdiutil >/dev/null 2>&1; then
  rm -f "$DMG_PATH"
  hdiutil create -volname "$APP_NAME" -srcfolder "$APP_PATH" -ov -format UDZO "$DMG_PATH" >/dev/null
  echo "Build done: $APP_PATH"
  echo "DMG done: $DMG_PATH"
else
  echo "Build done: $APP_PATH"
  echo "hdiutil not found, skip dmg packaging."
fi
