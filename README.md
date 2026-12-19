# 核銷憑證管理系統 v1.7.0

專為嘉義縣太保市南新國民小學設計的**單機離線核銷憑證與統計分析管理系統**，完整支援 **Windows 10 / 11** 與 **macOS（Apple Silicon / Intel）** 雙系統自動安裝與獨立封裝。

> 完整互動式圖文操作與安裝手冊請直接雙擊開啟 [使用說明與安裝手冊.html](使用說明與安裝手冊.html)（系統啟動後亦可點右上角「📖 使用說明」開啟 `/manual.html`）。

---

## 核心特色

- **100% 單機離線運作**：Python 3 + SQLite（`data.db`）+ 本機 HTTP 介面（`127.0.0.1:8765`），零外部 CDN 依賴。
- **憑證編號 `A5:B5` 固定留空**：嚴格符合會計核銷規範；系統自動配發年度流水號（`115-0001`）與日期編號（`1151219-01`）用於管理與輸出檔名。
- **標楷體美化＋依字數自動調整字體大小**：
  - 核銷憑證與雙工作表統計報表全面採用 **標楷體**。
  - 依預算科目、用途說明、付款方式、品項明細與總金額的實際字數與換行數動態調整字級與換行，空白用途 `L5` 不再顯示 `0`，大金額絕不爆格變 `###`。
- **簡潔視覺引導＋全解析度流體介面**：
  - 核銷頁頂部即時亮燈「① 日期與基本資料 ➔ ② 填寫品項明細 ➔ ③ 用途與標楷體列印」引導條。
  - CSS `clamp()` 流體字級與斷點排版，自 4K 大螢幕至平板／窄視窗自動縮放，支援瀏覽器直接列印。
- **永久記憶自訂選項與多維度統計**：
  - 預算科目、付款方式、統計分類皆可手動新增並永久記錄，升級不覆蓋使用者資料。
  - 內建 6 大統計方案（含水費、電費、水電費合計 `OR` 模式涵蓋新舊資料），一鍵匯出標楷體 A4 雙工作表統計報表。
- **輸出開啟自動容錯**：點「🖨 儲存並開啟 Excel 列印」時自動清除打包環境變數，macOS 依序嘗試系統預設 → Microsoft Excel → Numbers → LibreOffice → WPS Office → Finder 選中，若未安裝試算表軟體則自動觸發瀏覽器下載。

---

## 雙系統快速安裝與執行

### Windows 10 / 11
- **方式 A（免 Python 獨立版）**：執行 `dist/核銷憑證管理系統-v1.7.0-Windows-Setup.exe` 或解壓 `核銷憑證管理系統-v1.7.0-Windows-免安裝版.zip`。
- **方式 B（原始碼一鍵自動安裝執行）**：直接雙擊 `啟動-Windows.bat`（自動排除 Microsoft Store 空殼假 Python；無 Python 時自動透過 `winget` 或 PowerShell 靜默安裝 Python 3.12，再自動建立 `.venv`、安裝 `openpyxl` 與桌面捷徑並啟動）。

### macOS（Apple Silicon / Intel）
- **方式 A（免 Python 獨立版）**：開啟 `dist/核銷憑證管理系統-v1.7.0-macOS-arm64.dmg` 將 `.app` 拖曳至 `Applications`（首次開啟如遇 Gatekeeper 提示，至「系統設定 → 隱私權與安全性 → 強制打開」）。
- **方式 B（原始碼一鍵自動安裝執行）**：直接雙擊 `啟動-Mac.command`（自動解除隔離屬性；無 Python 時自動以 Homebrew 安裝或下載官方通用 `python-3.12.8-macos11.pkg`，再自動建立 `.venv` 與安裝 `openpyxl` 並啟動）。

### 進階參數與離線部署
```bash
# 自動建立桌面快速啟動捷徑並啟動系統
python3 install_and_run.py --create-shortcut

# 僅檢查與建置 .venv 環境（不啟動伺服器）
python3 install_and_run.py --check-only

# 製作無網路離線套件包（放進專案 vendor/ 後即可全離線安裝）
pip download openpyxl -d vendor
```

---

## 自行打包與雲端自動建置

- **macOS 本機打包**：執行 `bash packaging/build_mac.sh` 產出 `.app`（自動寫入 `Info.plist` 版本號與重簽）及 `.dmg`。
- **Windows 本機打包**：於 Windows 執行 `packaging\build_windows.bat` 產出免安裝 `.zip` 與 Inno Setup 安裝檔 `.exe`。
- **GitHub Actions 自動建置**：推送 `v*` 標籤或於 Actions 手動觸發 `.github/workflows/build.yml`，自動產出各平台安裝檔。
