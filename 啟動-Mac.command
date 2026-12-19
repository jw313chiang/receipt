#!/bin/bash
# 核銷憑證管理系統 — macOS 一鍵自動安裝與啟動腳本
cd "$(dirname "$0")" || exit 1

# 自動解除從網路或壓縮檔下載後的 macOS Gatekeeper 隔離屬性
xattr -dr com.apple.quarantine . 2>/dev/null || true

find_python() {
  local cand
  for cand in \
    ".venv/bin/python" \
    "/opt/homebrew/bin/python3" \
    "/usr/local/bin/python3" \
    "/Library/Frameworks/Python.framework/Versions/Current/bin/python3" \
    "$(command -v python3 2>/dev/null)"; do
    if [ -n "$cand" ] && [ -x "$cand" ]; then
      if "$cand" -c "import sys; assert sys.version_info >= (3, 8)" >/dev/null 2>&1; then
        echo "$cand"
        return 0
      fi
    fi
  done
  return 1
}

PY="$(find_python)"
if [ -z "$PY" ]; then
  echo "============================================================"
  echo " 未偵測到可用的 Python 3.8+ 環境，準備自動安裝..."
  echo "============================================================"
  if command -v brew >/dev/null 2>&1; then
    echo "偵測到 Homebrew，正在自動安裝 python@3.12..."
    brew install python@3.12 || true
    PY="$(find_python)"
  fi
fi

if [ -z "$PY" ]; then
  echo ""
  echo "將自動下載官方通用版 Python 3.12 安裝程式（適用 Apple 晶片與 Intel Mac）..."
  PY_PKG="/tmp/python-3.12.8-macos11.pkg"
  if curl -fSL "https://www.python.org/ftp/python/3.12.8/python-3.12.8-macos11.pkg" -o "$PY_PKG"; then
    echo "下載完成！已為您開啟 Python 安裝視窗，請依畫面點選「繼續」完成安裝後，"
    echo "再重新雙擊「啟動-Mac.command」即可自動啟動系統。"
    open "$PY_PKG"
  else
    echo "自動下載失敗（可能目前為離線環境）。請擇一方式處理："
    echo "  方式 1（最推薦）：直接改用免安裝 Python 的「.dmg 獨立應用程式版」。"
    echo "  方式 2：連網後於終端機執行  xcode-select --install"
    echo "  方式 3：前往 https://www.python.org/downloads/ 下載安裝 Python 3。"
  fi
  if [ -t 0 ]; then
    read -r -p "按 Enter 鍵結束…"
  fi
  exit 1
fi

"$PY" install_and_run.py "$@"
STATUS=$?
if [ $STATUS -ne 0 ] && [ -t 0 ]; then
  read -r -p "程式異常結束（代碼 $STATUS），按 Enter 鍵關閉視窗…"
fi
exit $STATUS
