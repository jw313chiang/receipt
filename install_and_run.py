#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
核銷憑證管理系統 — 跨平台自動環境建置與啟動引導器（僅使用 Python 標準函式庫）

功能：
1. 自動於專案目錄建立獨立虛擬環境 .venv（避開 macOS Homebrew / Linux PEP 668 限制，不汙染系統 Python）。
2. 自動檢查並安裝依賴套件 openpyxl（優先支援 vendor/ 目錄離線 .whl 安裝，無離線包則自動線上 pip 安裝）。
3. 支援 --create-shortcut（及首次互動啟動詢問）建立 Windows / macOS / Linux 桌面快速啟動捷徑。
4. 支援 --check-only（僅檢查並完成環境建置，不啟動 HTTP 伺服器，供自動化測試驗證）。
5. 環境就緒後以 .venv 內的 Python 啟動 app.py，並轉發其餘命令列參數。
"""
import os
import platform
import shlex
import shutil
import stat
import subprocess
import sys
import venv

APP_NAME = "核銷憑證管理系統"
MIN_PY = (3, 8)
ROOT = os.path.dirname(os.path.abspath(__file__))
VENV_DIR = os.path.join(ROOT, ".venv")
VENDOR_DIR = os.path.join(ROOT, "vendor")
APP_PY = os.path.join(ROOT, "app.py")
IS_WIN = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"


def _is_tty():
    return bool(sys.stdin and sys.stdin.isatty() and sys.stdout and sys.stdout.isatty())


def _pause_on_error():
    if _is_tty():
        try:
            input("\n按 Enter 鍵結束…")
        except EOFError:
            pass


def _venv_python(venv_dir=VENV_DIR):
    if IS_WIN:
        return os.path.join(venv_dir, "Scripts", "python.exe")
    return os.path.join(venv_dir, "bin", "python")


def _check_python_version():
    if sys.version_info < MIN_PY:
        ver = ".".join(map(str, sys.version_info[:3]))
        req = ".".join(map(str, MIN_PY))
        print(f"[錯誤] 目前 Python 版本為 {ver}，本系統需要 Python {req} 以上版本。")
        print("請至 https://www.python.org/downloads/ 下載新版 Python，或改用免安裝 Python 的獨立安裝包。")
        _pause_on_error()
        sys.exit(1)


def _print_linux_venv_help():
    print("\n[排解指引] 您的系統缺少 Python 虛擬環境模組（python3-venv / ensurepip）。")
    if shutil.which("apt") or shutil.which("apt-get"):
        py_minor = f"{sys.version_info.major}.{sys.version_info.minor}"
        print(f"請於終端機執行：sudo apt update && sudo apt install -y python3-venv python{py_minor}-venv")
    elif shutil.which("dnf"):
        print("請於終端機執行：sudo dnf install -y python3 python3-pip")
    elif shutil.which("pacman"):
        print("請於終端機執行：sudo pacman -Sy --needed python python-pip")
    elif shutil.which("zypper"):
        print("請於終端機執行：sudo zypper install -y python3 python3-venv python3-pip")
    else:
        print("請使用您作業系統的套件管理器安裝 python3-venv 與 python3-pip。")


def _venv_healthy(vpy):
    if not os.path.isfile(vpy):
        return False
    try:
        r = subprocess.run(
            [vpy, "-c", "import sys; assert sys.version_info >= (3, 8)"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=15,
        )
        if r.returncode != 0:
            return False
        rp = subprocess.run(
            [vpy, "-m", "pip", "--version"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=15,
        )
        return rp.returncode == 0
    except Exception:
        return False


def ensure_venv():
    vpy = _venv_python()
    if _venv_healthy(vpy):
        return vpy

    if os.path.exists(VENV_DIR):
        print("偵測到既有 .venv 不完整或跨系統搬移，正在重新建立獨立虛擬環境…")
    else:
        print("首次啟動：正在建立獨立 Python 虛擬環境 (.venv)…")

    try:
        builder = venv.EnvBuilder(with_pip=True, clear=os.path.exists(VENV_DIR))
        builder.create(VENV_DIR)
    except Exception as exc:
        print(f"[錯誤] 建立虛擬環境失敗：{exc}")
        if not IS_WIN and not IS_MAC:
            _print_linux_venv_help()
        _pause_on_error()
        sys.exit(1)

    if not _venv_healthy(vpy):
        # 嘗試用 ensurepip 補齊 pip
        subprocess.run([vpy, "-m", "ensurepip", "--upgrade"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        if not _venv_healthy(vpy):
            print("[錯誤] 虛擬環境建立後缺少 pip 模組。")
            if not IS_WIN and not IS_MAC:
                _print_linux_venv_help()
            _pause_on_error()
            sys.exit(1)

    print(f"虛擬環境就緒：{VENV_DIR}")
    return vpy


def _has_openpyxl(vpy):
    try:
        r = subprocess.run(
            [vpy, "-c", "import openpyxl; print(openpyxl.__version__)"],
            capture_output=True,
            text=True,
            timeout=15,
        )
        if r.returncode == 0:
            return r.stdout.strip() or "installed"
    except Exception:
        pass
    return None


def ensure_dependencies(vpy):
    ver = _has_openpyxl(vpy)
    if ver:
        return ver

    # 1. 優先檢查 vendor/ 離線套件包 (.whl)
    whl_files = []
    if os.path.isdir(VENDOR_DIR):
        whl_files = [f for f in os.listdir(VENDOR_DIR) if f.lower().endswith(".whl")]

    if whl_files:
        print(f"偵測到離線套件目錄 vendor/（共 {len(whl_files)} 個 .whl），正在離線安裝 openpyxl…")
        r = subprocess.run([
            vpy, "-m", "pip", "install",
            "--disable-pip-version-check", "--no-input",
            "--no-index", "--find-links", VENDOR_DIR,
            "openpyxl",
        ])
        ver = _has_openpyxl(vpy)
        if r.returncode == 0 and ver:
            print(f"離線安裝成功：openpyxl {ver}")
            return ver
        print("提示：vendor/ 離線包未能完成安裝，改嘗試透過網路線上安裝…")

    # 2. 線上透過 .venv 的 pip 安裝
    print("正在為虛擬環境自動下載並安裝必要套件 openpyxl（僅首次需要，請稍候）…")
    r = subprocess.run([
        vpy, "-m", "pip", "install",
        "--disable-pip-version-check", "--no-input",
        "openpyxl",
    ])
    ver = _has_openpyxl(vpy)
    if r.returncode == 0 and ver:
        print(f"套件安裝完成：openpyxl {ver}")
        return ver

    print("\n" + "=" * 60)
    print("[錯誤] 無法自動安裝 openpyxl 套件。可能原因與排解方式：")
    print("  1. 電腦目前未連線網際網路，或受校園／機關防火牆代理限制。")
    print("  2. 【無網路離線安裝法】：請在可上網的電腦執行：")
    print("       pip download openpyxl -d vendor")
    print("     將產生的 vendor 資料夾複製到本程式目錄旁，再次啟動即可離線自動安裝。")
    print("  3. 或直接改用本系統提供的「免安裝 Python 獨立安裝版」（.exe / .dmg / .tar.gz）。")
    print("=" * 60)
    _pause_on_error()
    sys.exit(1)


def _detect_desktop_dir():
    override = os.environ.get("VOUCHER_DESKTOP_DIR")
    if override:
        os.makedirs(override, exist_ok=True)
        return override
    home = os.path.expanduser("~")
    if IS_WIN:
        try:
            r = subprocess.run(
                ["powershell", "-NoProfile", "-Command", "[Environment]::GetFolderPath('Desktop')"],
                capture_output=True, text=True, timeout=10,
            )
            p = (r.stdout or "").strip()
            if r.returncode == 0 and p and os.path.isdir(p):
                return p
        except Exception:
            pass
    elif not IS_MAC:
        if shutil.which("xdg-user-dir"):
            try:
                r = subprocess.run(["xdg-user-dir", "DESKTOP"], capture_output=True, text=True, timeout=5)
                p = (r.stdout or "").strip()
                if r.returncode == 0 and p and os.path.isdir(p):
                    return p
            except Exception:
                pass
        for cand in ("桌面", "Desktop"):
            p = os.path.join(home, cand)
            if os.path.isdir(p):
                return p
    return os.path.join(home, "Desktop")


def _shortcut_paths():
    desktop = _detect_desktop_dir()
    if IS_WIN:
        return [os.path.join(desktop, f"{APP_NAME}.lnk")]
    if IS_MAC:
        return [os.path.join(desktop, f"{APP_NAME}.command")]
    apps_dir = os.environ.get("VOUCHER_APPS_DIR") or os.path.expanduser("~/.local/share/applications")
    return [
        os.path.join(apps_dir, "voucher-manager.desktop"),
        os.path.join(desktop, f"{APP_NAME}.desktop"),
    ]


def create_desktop_shortcut():
    desktop = _detect_desktop_dir()
    created = []
    try:
        if IS_WIN:
            if not os.path.isdir(desktop):
                raise FileNotFoundError(f"找不到桌面資料夾：{desktop}")
            lnk_path = os.path.join(desktop, f"{APP_NAME}.lnk")
            bat_path = os.path.join(ROOT, "啟動-Windows.bat")
            target = bat_path if os.path.exists(bat_path) else _venv_python()
            args_str = "" if os.path.exists(bat_path) else f'"{os.path.join(ROOT, "install_and_run.py")}"'
            env = os.environ.copy()
            env["AG_LNK"] = lnk_path
            env["AG_TARGET"] = target
            env["AG_ARGS"] = args_str
            env["AG_WORKDIR"] = ROOT
            env["AG_DESC"] = APP_NAME
            ps_cmd = (
                "$ws = New-Object -ComObject WScript.Shell; "
                "$s = $ws.CreateShortcut($env:AG_LNK); "
                "$s.TargetPath = $env:AG_TARGET; "
                "if ($env:AG_ARGS) { $s.Arguments = $env:AG_ARGS }; "
                "$s.WorkingDirectory = $env:AG_WORKDIR; "
                "$s.Description = $env:AG_DESC; "
                "$s.IconLocation = 'shell32.dll,21'; "
                "$s.Save()"
            )
            r = subprocess.run(["powershell", "-NoProfile", "-Command", ps_cmd], env=env, capture_output=True, text=True)
            if r.returncode != 0:
                raise RuntimeError(r.stderr.strip() or "PowerShell 建立捷徑失敗")
            created.append(lnk_path)

        elif IS_MAC:
            if not os.path.isdir(desktop):
                raise FileNotFoundError(f"找不到桌面資料夾：{desktop}")
            cmd_path = os.path.join(desktop, f"{APP_NAME}.command")
            quoted_root = shlex.quote(ROOT)
            content = (
                "#!/bin/bash\n"
                f"cd {quoted_root} || exit 1\n"
                "exec ./啟動-Mac.command \"$@\"\n"
            )
            with open(cmd_path, "w", encoding="utf-8") as f:
                f.write(content)
            os.chmod(cmd_path, os.stat(cmd_path).st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
            subprocess.run(["xattr", "-d", "com.apple.quarantine", cmd_path],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            created.append(cmd_path)

        else:
            launcher = os.path.join(ROOT, "啟動-Linux.sh")
            exec_cmd = f'"{launcher}"' if os.path.exists(launcher) else f'"{sys.executable}" "{os.path.abspath(__file__)}"'
            desktop_entry = (
                "[Desktop Entry]\n"
                "Version=1.0\n"
                "Type=Application\n"
                f"Name={APP_NAME}\n"
                "Comment=單機離線核銷憑證登記、統計分析與 Excel 列印系統\n"
                f"Exec={exec_cmd}\n"
                f"Path={ROOT}\n"
                "Icon=x-office-spreadsheet\n"
                "Terminal=true\n"
                "Categories=Office;Finance;\n"
                "StartupNotify=true\n"
            )
            apps_dir = os.environ.get("VOUCHER_APPS_DIR") or os.path.expanduser("~/.local/share/applications")
            os.makedirs(apps_dir, exist_ok=True)
            app_entry_path = os.path.join(apps_dir, "voucher-manager.desktop")
            with open(app_entry_path, "w", encoding="utf-8") as f:
                f.write(desktop_entry)
            os.chmod(app_entry_path, 0o755)
            created.append(app_entry_path)

            if os.path.isdir(desktop):
                desk_entry_path = os.path.join(desktop, f"{APP_NAME}.desktop")
                with open(desk_entry_path, "w", encoding="utf-8") as f:
                    f.write(desktop_entry)
                os.chmod(desk_entry_path, 0o755)
                if shutil.which("gio"):
                    subprocess.run(["gio", "set", desk_entry_path, "metadata::trusted", "true"],
                                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                created.append(desk_entry_path)

        for p in created:
            print(f"已建立快速啟動捷徑：{p}")
        return created
    except Exception as exc:
        print(f"[提示] 建立桌面捷徑未成功（不影響系統執行）：{exc}")
        return []


def maybe_prompt_first_run_shortcut():
    marker = os.path.join(VENV_DIR, ".shortcut_prompted")
    if os.path.exists(marker) or not _is_tty():
        return
    if any(os.path.exists(p) for p in _shortcut_paths()):
        try:
            with open(marker, "w", encoding="utf-8") as f:
                f.write("exists\n")
        except OSError:
            pass
        return
    try:
        ans = input(f"\n是否要在桌面建立「{APP_NAME}」快速啟動捷徑？ [y/N]：").strip().lower()
    except (EOFError, KeyboardInterrupt):
        print()
        return
    try:
        with open(marker, "w", encoding="utf-8") as f:
            f.write("prompted\n")
    except OSError:
        pass
    if ans in ("y", "yes", "1", "是"):
        create_desktop_shortcut()


def main():
    args = sys.argv[1:]
    if "-h" in args or "--help" in args:
        print(
            f"{APP_NAME} — 跨平台自動安裝與啟動器\n\n"
            "用法：python3 install_and_run.py [選項] [轉發給 app.py 的參數]\n\n"
            "選項：\n"
            "  --check-only          僅檢查／建置 .venv 與安裝 openpyxl，不啟動伺服器\n"
            "  --create-shortcut     為當前作業系統建立桌面快速啟動捷徑\n"
            "  --no-shortcut-prompt  略過首次啟動的桌面捷徑詢問\n"
            "  --no-browser          啟動伺服器但不自動開啟瀏覽器（轉發給 app.py）\n"
            "  --port <PORT>         指定本機服務連接埠（預設 8765，轉發給 app.py）\n"
        )
        return 0

    check_only = False
    want_shortcut = False
    no_prompt = False
    app_args = []
    for a in args:
        if a == "--check-only":
            check_only = True
        elif a == "--create-shortcut":
            want_shortcut = True
        elif a == "--no-shortcut-prompt":
            no_prompt = True
        else:
            app_args.append(a)

    _check_python_version()
    vpy = ensure_venv()
    oxl_ver = ensure_dependencies(vpy)

    if want_shortcut:
        create_desktop_shortcut()
    elif not check_only and not no_prompt:
        maybe_prompt_first_run_shortcut()

    if check_only:
        print(
            f"[環境檢查通過] OS={platform.system()} ({platform.machine()}) | "
            f"Python={platform.python_version()} | venv={vpy} | openpyxl={oxl_ver}"
        )
        return 0

    if not os.path.isfile(APP_PY):
        print(f"[錯誤] 找不到主程式：{APP_PY}")
        _pause_on_error()
        return 1

    try:
        return subprocess.call([vpy, APP_PY] + app_args)
    except KeyboardInterrupt:
        return 0


if __name__ == "__main__":
    sys.exit(main())
