@echo off
chcp 65001 >nul
REM Windows 打包：產生安裝檔（Setup.exe）與免安裝版（zip）
REM 用法：在 Windows 上雙擊此檔，或於命令列執行 packaging\build_windows.bat
REM 需求：Python 3.8+（安裝時勾選 Add to PATH）；安裝檔另需 Inno Setup 6（https://jrsoftware.org/isdl.php）
cd /d "%~dp0\.."
set APP=核銷憑證管理系統
for /f "tokens=2 delims==" %%A in ('findstr /r "^VERSION =" app.py') do set VER=%%A
set VER=%VER: =%
set VER=%VER:"=%
set APP_VERSION=%VER%

if not exist .venv-build\Scripts\python.exe (
  python -m venv .venv-build || py -3 -m venv .venv-build || goto :nopy
  .venv-build\Scripts\python -m pip install -q --upgrade pip
  .venv-build\Scripts\python -m pip install -q pyinstaller openpyxl
)

rmdir /s /q build 2>nul
rmdir /s /q "dist\%APP%" 2>nul
.venv-build\Scripts\python -m PyInstaller --noconfirm --clean --windowed --name "%APP%" --add-data "static;static" --add-data "form_template.xlsx;." app.py || goto :fail

REM 收錄離線使用說明手冊（若存在）
if exist "使用說明與安裝手冊.html" copy /y "使用說明與安裝手冊.html" "dist\%APP%\" >nul
if exist "使用說明.txt" copy /y "使用說明.txt" "dist\%APP%\" >nul

REM 免安裝（可攜）版：資料存在程式資料夾內
copy /y nul "dist\%APP%\portable.txt" >nul
powershell -NoProfile -Command "Compress-Archive -Force -Path 'dist\%APP%' -DestinationPath 'dist\%APP%-v%VER%-Windows-免安裝版.zip'"
del "dist\%APP%\portable.txt"

REM 安裝檔
set ISCC="%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if not exist %ISCC% set ISCC="%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist %ISCC% (
  %ISCC% packaging\installer.iss || goto :fail
  echo 完成：dist\ 內的 Setup 安裝檔與免安裝版 zip
) else (
  echo 未安裝 Inno Setup 6，僅產生免安裝版 zip。安裝 Inno Setup 後重跑即可產生 Setup.exe
)
pause
exit /b 0

:nopy
echo 找不到 Python，請先安裝：https://www.python.org/downloads/
pause
exit /b 1
:fail
echo 打包失敗，請檢查上方錯誤訊息。
pause
exit /b 1
