#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")/.."
source .venv/bin/activate

rm -rf build dist

pyinstaller \
  --noconfirm \
  --windowed \
  --name "MSME Business Tracker" \
  --osx-bundle-identifier "com.msme.businesstracker" \
  --collect-all openpyxl \
  --collect-all fpdf \
  --collect-all platformdirs \
  --hidden-import PySide6.QtCore \
  --hidden-import PySide6.QtGui \
  --hidden-import PySide6.QtWidgets \
  app/main.py

# Ensure consistent ad-hoc signature across all bundled frameworks on Apple Silicon
codesign --force --deep --sign - "dist/MSME Business Tracker.app"

# Stage bundle + pilot install guide
DMG_STAGE="build/dmg_stage"
DMG_OUT="dist/MSME_Business_Tracker_macOS.dmg"
ZIP_OUT="dist/MSME_Business_Tracker_macOS.zip"
rm -rf "$DMG_STAGE" "$DMG_OUT" "$ZIP_OUT"
mkdir -p "$DMG_STAGE"
cp -R "dist/MSME Business Tracker.app" "$DMG_STAGE/"
cp "packaging/PILOT_INSTALL_GUIDE_MACOS.txt" "$DMG_STAGE/README_INSTALL_FIRST.txt"
ln -s /Applications "$DMG_STAGE/Applications"

ditto -c -k --sequesterRsrc --keepParent "dist/MSME Business Tracker.app" "$ZIP_OUT"
echo "Built macOS ZIP package: $ZIP_OUT"

if hdiutil create -volname "MSME Business Tracker" -srcfolder "$DMG_STAGE" -ov -format UDZO "$DMG_OUT" 2>/dev/null; then
  echo "Built macOS DMG installer: $DMG_OUT"
else
  echo "Note: hdiutil DMG creation skipped in sandbox; distribute $ZIP_OUT (or run build_macos.sh in local terminal for .dmg)."
fi
