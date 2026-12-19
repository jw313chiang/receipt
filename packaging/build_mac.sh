#!/bin/bash
# macOS 打包：產生 .app 與 .dmg 安裝檔
# 用法：bash packaging/build_mac.sh   （需 Python 3.8+，第一次會自動安裝 pyinstaller、openpyxl）
set -e
cd "$(dirname "$0")/.."
APP="核銷憑證管理系統"
PY="${PYTHON:-python3}"
VER=$(grep -E '^VERSION' app.py | sed -E 's/.*"(.*)".*/\1/')

if [ ! -x .venv-build/bin/python ]; then
  "$PY" -m venv .venv-build
  .venv-build/bin/python -m pip install -q --upgrade pip
  .venv-build/bin/python -m pip install -q pyinstaller openpyxl
fi
VPY=.venv-build/bin/python

rm -rf build "dist/$APP.app" "dist/$APP"
export PYINSTALLER_CONFIG_DIR="${PYINSTALLER_CONFIG_DIR:-$PWD/build/pyinstaller-cache}"
$VPY -m PyInstaller --noconfirm --clean --windowed \
  --name "$APP" \
  --osx-bundle-identifier tw.local.voucher-manager \
  --add-data "static:static" \
  --add-data "form_template.xlsx:." \
  app.py

# 寫入正確版本號至 Info.plist 並重新 ad-hoc 簽章（修正 PyInstaller 預設 0.0.0 問題）
PLIST="dist/$APP.app/Contents/Info.plist"
/usr/libexec/PlistBuddy -c "Set :CFBundleShortVersionString $VER" "$PLIST" 2>/dev/null || \
  /usr/libexec/PlistBuddy -c "Add :CFBundleShortVersionString string $VER" "$PLIST"
/usr/libexec/PlistBuddy -c "Set :CFBundleVersion $VER" "$PLIST" 2>/dev/null || \
  /usr/libexec/PlistBuddy -c "Add :CFBundleVersion string $VER" "$PLIST"
codesign --force --deep -s - "dist/$APP.app"

# 製作 DMG（拖曳到「應用程式」即完成安裝，並內附使用說明與安裝指引）
STAGE=$(mktemp -d)
cp -R "dist/$APP.app" "$STAGE/"
ln -s /Applications "$STAGE/應用程式 Applications"
[ -f "使用說明與安裝手冊.html" ] && cp "使用說明與安裝手冊.html" "$STAGE/"
[ -f "packaging/安裝說明-Mac.txt" ] && cp "packaging/安裝說明-Mac.txt" "$STAGE/"
ARCH=$(uname -m)
DMG="dist/${APP}-v${VER}-macOS-${ARCH}.dmg"
rm -f "$DMG"
hdiutil create -volname "$APP" -srcfolder "$STAGE" -ov -format UDZO "$DMG" >/dev/null
rm -rf "$STAGE"
echo "完成：$DMG"
