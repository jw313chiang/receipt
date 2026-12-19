@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
title 核銷憑證管理系統

set "PY_CMD="
call :detect_python
if defined PY_CMD goto :run_app

echo ============================================================
echo  未偵測到可用的 Python 3.8 以上版本
echo  （已自動排除 Windows 市集未安裝之空白 python.exe 捷徑）
echo ============================================================
echo.
where winget >nul 2>nul
if errorlevel 1 goto :ps_auto_install

set "INSTALL_ANS=Y"
set /p "INSTALL_ANS=是否由系統自動下載安裝 Python 3.12（預設 Y）？ [Y/n]："
if /i "%INSTALL_ANS%"=="n" goto :manual_download
if /i "%INSTALL_ANS%"=="no" goto :manual_download

echo.
echo [1/2] 正在透過 winget 自動下載並安裝 Python 3.12，請稍候...
winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
echo.
call :detect_python
if defined PY_CMD (
    echo Python 安裝完成，正在建立環境並啟動系統...
    goto :run_app
)
echo winget 安裝未立即生效，嘗試檢查官方安裝包或請重新雙擊啟動。
goto :ps_auto_install

:ps_auto_install
where powershell >nul 2>nul
if errorlevel 1 goto :manual_download
set "PS_ANS=Y"
set /p "PS_ANS=是否由系統自動下載官方 Python 3.12 並靜默安裝（預設 Y）？ [Y/n]："
if /i "%PS_ANS%"=="n" goto :manual_download
if /i "%PS_ANS%"=="no" goto :manual_download

echo.
echo 正在下載官方 Python 3.12 安裝程式並自動安裝，約需 1~2 分鐘，請稍候...
set "PY_SETUP=%TEMP%\python-3.12.8-amd64.exe"
powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe' -OutFile '%PY_SETUP%'"
if not exist "%PY_SETUP%" goto :manual_download
"%PY_SETUP%" /quiet InstallAllUsers=0 PrependPath=1 Include_test=0
del /f /q "%PY_SETUP%" >nul 2>nul
call :detect_python
if defined PY_CMD (
    echo Python 3.12 自動安裝完成！正在建立環境並啟動系統...
    goto :run_app
)
echo 已完成安裝，請關閉此視窗後重新雙擊「啟動-Windows.bat」即可啟動。
pause
exit /b 1

:manual_download
echo.
echo 請擇一方式處理：
echo   1. 【最推薦】直接改用免安裝 Python 的「Windows-Setup.exe」或「免安裝版.zip」。
echo   2. 將自動為您開啟 Python 官方下載頁，安裝第一頁底部請務必勾選：
echo      [v] Add python.exe to PATH
echo.
start "" "https://www.python.org/downloads/"
pause
exit /b 1

:run_app
%PY_CMD% install_and_run.py %*
if errorlevel 1 (
    echo.
    echo 程式執行發生錯誤，請參考上方訊息排解。
    pause
    exit /b 1
)
exit /b 0

:detect_python
if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -c "import sys; assert sys.version_info >= (3, 8)" >nul 2>nul
    if not errorlevel 1 (
        set "PY_CMD=".venv\Scripts\python.exe""
        exit /b 0
    )
)
py -3 -c "import sys; assert sys.version_info >= (3, 8)" >nul 2>nul
if not errorlevel 1 (
    set "PY_CMD=py -3"
    exit /b 0
)
python -c "import sys; assert sys.version_info >= (3, 8)" >nul 2>nul
if not errorlevel 1 (
    set "PY_CMD=python"
    exit /b 0
)
python3 -c "import sys; assert sys.version_info >= (3, 8)" >nul 2>nul
if not errorlevel 1 (
    set "PY_CMD=python3"
    exit /b 0
)
for %%V in (313 312 311 310 39 38) do (
    if exist "%LocalAppData%\Programs\Python\Python%%V\python.exe" (
        "%LocalAppData%\Programs\Python\Python%%V\python.exe" -c "import sys; assert sys.version_info >= (3, 8)" >nul 2>nul
        if not errorlevel 1 (
            set "PY_CMD="%LocalAppData%\Programs\Python\Python%%V\python.exe""
            exit /b 0
        )
    )
)
exit /b 1
