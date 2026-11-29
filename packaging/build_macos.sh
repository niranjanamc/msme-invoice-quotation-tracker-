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

# Create distributable macOS ZIP (preserves .app bundle permissions & symlinks)
ZIP_OUT="dist/MSME_Business_Tracker_macOS.zip"
rm -f "$ZIP_OUT"
ditto -c -k --sequesterRsrc --keepParent "dist/MSME Business Tracker.app" "$ZIP_OUT"
echo "Built macOS ZIP package: $ZIP_OUT"

# Also create drag-and-drop .dmg when hdiutil disk attachment is available
DMG_STAGE="build/dmg_stage"
DMG_OUT="dist/MSME_Business_Tracker_macOS.dmg"
rm -rf "$DMG_STAGE" "$DMG_OUT"
mkdir -p "$DMG_STAGE"
cp -R "dist/MSME Business Tracker.app" "$DMG_STAGE/"
ln -s /Applications "$DMG_STAGE/Applications"

if hdiutil create -volname "MSME Business Tracker" -srcfolder "$DMG_STAGE" -ov -format UDZO "$DMG_OUT" 2>/dev/null; then
  echo "Built macOS DMG installer: $DMG_OUT"
else
  echo "Note: hdiutil DMG creation skipped in sandbox; distribute $ZIP_OUT (or run build_macos.sh in local terminal for .dmg)."
fi
