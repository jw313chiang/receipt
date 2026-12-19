#!/bin/bash
# Linux 打包：產生免安裝 Python 單機壓縮包（含說明手冊與桌面捷徑安裝器 install.sh）
# 用法：bash packaging/build_linux.sh   （需 Python 3.8+ 與 python3-venv）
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

rm -rf build "dist/$APP"
export PYINSTALLER_CONFIG_DIR="${PYINSTALLER_CONFIG_DIR:-$PWD/build/pyinstaller-cache}"
$VPY -m PyInstaller --noconfirm --clean \
  --name "$APP" \
  --add-data "static:static" \
  --add-data "form_template.xlsx:." \
  app.py

[ -f "使用說明與安裝手冊.html" ] && cp "使用說明與安裝手冊.html" "dist/$APP/"
[ -f "使用說明.txt" ] && cp "使用說明.txt" "dist/$APP/"

cat > "dist/$APP/install.sh" <<'EOF'
#!/bin/bash
# 核銷憑證管理系統（Linux 免 Python 版）— 桌面與應用程式選單捷徑安裝器
set -e
APP_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_NAME="核銷憑證管理系統"
BIN_PATH="$APP_DIR/$APP_NAME"
APPS_DIR="${XDG_DATA_HOME:-$HOME/.local/share}/applications"
DESKTOP_FILE="$APPS_DIR/voucher-manager.desktop"

detect_desktop() {
  if command -v xdg-user-dir >/dev/null 2>&1; then
    local d
    d="$(xdg-user-dir DESKTOP 2>/dev/null || true)"
    [ -n "$d" ] && [ -d "$d" ] && { echo "$d"; return; }
  fi
  for d in "$HOME/桌面" "$HOME/Desktop"; do
    [ -d "$d" ] && { echo "$d"; return; }
  done
}

DESKTOP_DIR="$(detect_desktop)"

if [ "$1" = "--uninstall" ]; then
  rm -f "$DESKTOP_FILE"
  [ -n "$DESKTOP_DIR" ] && rm -f "$DESKTOP_DIR/${APP_NAME}.desktop"
  echo "已移除桌面與選單捷徑（您的文件/核銷憑證管理系統資料庫完整保留未刪除）。"
  exit 0
fi

chmod +x "$BIN_PATH"
mkdir -p "$APPS_DIR"
cat > "$DESKTOP_FILE" <<ENTRY
[Desktop Entry]
Version=1.0
Type=Application
Name=${APP_NAME}
Comment=單機離線核銷憑證登記、統計分析與 Excel 列印系統
Exec="${BIN_PATH}"
Path=${APP_DIR}
Icon=x-office-spreadsheet
Terminal=true
Categories=Office;Finance;
StartupNotify=true
ENTRY
chmod +x "$DESKTOP_FILE"
echo "已建立應用程式選單捷徑：$DESKTOP_FILE"

if [ -n "$DESKTOP_DIR" ] && [ -d "$DESKTOP_DIR" ]; then
  cp "$DESKTOP_FILE" "$DESKTOP_DIR/${APP_NAME}.desktop"
  chmod +x "$DESKTOP_DIR/${APP_NAME}.desktop"
  command -v gio >/dev/null 2>&1 && gio set "$DESKTOP_DIR/${APP_NAME}.desktop" metadata::trusted true 2>/dev/null || true
  echo "已建立桌面捷徑：$DESKTOP_DIR/${APP_NAME}.desktop"
fi

echo "安裝完成！您也可以直接執行：\"$BIN_PATH\""
echo "（若欲改為隨身碟可攜模式，請於此資料夾建立空白檔 portable.txt）"
EOF
chmod +x "dist/$APP/install.sh"

ARCH=$(uname -m)
TAR="dist/${APP}-v${VER}-Linux-${ARCH}.tar.gz"
rm -f "$TAR"
tar -czf "$TAR" -C dist "$APP"
echo "完成：$TAR"
