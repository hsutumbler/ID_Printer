"""製作免安裝版資料夾與 zip（在 Windows 上，用要內含的那個 Python 執行）。

用法: python packaging/build_portable.py <輸出目錄>
Python 是 64 位元就產生 x64 版，是 32 位元就產生 x32 版。
32 位元的 Python 3.8（最後支援 Windows 7 的版本）會產生 win7 版。
"""
import os
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
WIN7 = sys.version_info[:2] == (3, 8)
ARCH = "win7" if WIN7 else "x64" if struct.calcsize("P") == 8 else "x32"
sys.path.insert(0, str(REPO))
from modules.version import VERSION  # noqa: E402

NAME = f"ID_Printer_v{VERSION}_{ARCH}"

LAUNCHER = """@echo off
cd /d "%~dp0"
if not exist "python\\pythonw.exe" (
  chcp 65001 >nul
  echo 找不到 python 資料夾。請先把整個 zip 解壓縮，再執行這個檔案。
  pause
  exit /b 1
)
start "" "python\\pythonw.exe" -E -s main.py
"""

DEBUG_LAUNCHER = """@echo off
chcp 65001 >nul
cd /d "%~dp0"
"python\\python.exe" -E -s main.py
echo.
echo 程式已結束。如果有錯誤訊息，請把這個畫面截圖。
pause
"""

# Windows 7 的批次檔不能穩定使用 UTF-8（chcp 65001），改存成繁體中文 Windows 的 Big5
WIN7_LAUNCHER = """@echo off
cd /d "%~dp0"
if not exist "python\\pythonw.exe" (
  echo 找不到 python 資料夾。請先把整個 zip 解壓縮，再執行這個檔案。
  pause
  exit /b 1
)
"python\\python.exe" -E -s -c "import _ctypes, _tkinter"
if errorlevel 1 (
  echo.
  echo 這台電腦缺少必要的 Windows 7 更新，程式無法啟動。
  echo 請聯絡資訊室安裝 Service Pack 1 和 KB3063858。
  pause
  exit /b 1
)
start "" "python\\pythonw.exe" -E -s main.py
"""

CARD_NOTE = {
    "win7": "這是 Windows 7 專用的 32 位元版，32 和 64 位元的 Windows 7 都能用，晶片讀卡機和 COM 埠讀卡機都可以使用。\n"
            "電腦需要先有 Service Pack 1 和 KB3063858（或較舊的 KB2533623）更新。",
    "x32": "這是 32 位元版，64 位元的 Windows 11 也能執行。\n"
           "晶片讀卡機和 COM 埠讀卡機都可以使用。",
    "x64": "這是 64 位元版，只能用晶片讀卡機讀健保卡。\n"
           "舊式 COM 埠讀卡機的 DLL（CsHis.dll）是 32 位元，請改用 x32 版。",
}

README = """ID_Printer 免安裝版（{arch}）
程式版本：{version}（{commit}）

{note}

使用步驟
1. 把整個 zip 解壓縮到桌面或 D 槽，不要直接在 zip 裡面執行。
2. 點兩下 ID_Printer.bat 啟動。
3. 程式會自動尋找 Zebra 標籤機，名稱顯示在畫面下方，不需要設定。
4. 插入健保卡，按「讀取健保卡」。USB 晶片讀卡機會自動偵測。
   舊式 COM 埠讀卡機要在 config.ini 的 com_port 設定 COM 埠號。

程式沒有出現時
點兩下 ID_Printer_debug.bat，把視窗裡的訊息截圖。
如果 Windows 或防毒軟體顯示已封鎖，請聯絡資訊室協助放行。

資料夾說明
config.ini  設定，用記事本開啟修改，存檔後重新開啟程式
            右下角的版次在 [系統設定] 的「版次」
records     每天的列印記錄，內含病人資料
logs        程式執行記錄，可能含病人資料
更新版本時，請把舊資料夾的 config.ini 和 records 複製到新資料夾。
"""

# 執行時用不到的部分
SKIP_TOP = {"Doc", "include", "libs", "Scripts", "Tools"}
SKIP_LIB = {"test", "idlelib", "ensurepip", "turtledemo", "lib2to3", "site-packages"}


def write_text(path, text, encoding="utf-8"):
    with open(path, "w", encoding=encoding, newline="\r\n") as f:
        f.write(text)


def copy_python(dest):
    src = Path(sys.base_prefix)

    def ignore(folder, names):
        folder = Path(folder)
        skip = {n for n in names if n == "__pycache__" or n.endswith((".pdb", ".pyc"))}
        if folder == src:
            skip |= SKIP_TOP & set(names)
        elif folder == src / "Lib":
            skip |= SKIP_LIB & set(names)
        return skip

    shutil.copytree(src, dest, ignore=ignore)


def copy_ucrt(dest):
    """附上 Windows 7 沒有內建的 C 執行階段（Windows SDK 提供的可轉散發檔案）"""
    kits = Path(os.environ["ProgramFiles(x86)"]) / "Windows Kits" / "10" / "Redist"
    folders = sorted(kits.glob("10.*/ucrt/DLLs/x86"))
    if not folders:
        raise SystemExit(f"找不到 Windows SDK 的 ucrt 檔案: {kits}")
    print("UCRT:", folders[0])
    for dll in folders[0].glob("*.dll"):
        shutil.copy2(dll, dest)


def main():
    out = Path(sys.argv[1]).resolve()
    app = out / NAME
    if app.exists():
        shutil.rmtree(app)
    app.mkdir(parents=True)

    copy_python(app / "python")
    subprocess.run(
        [sys.executable, "-m", "pip", "install", "--only-binary", ":all:", "--no-compile",
         "--target", str(app / "python" / "Lib" / "site-packages"),
         "-r", str(REPO / "packaging" / ("requirements-win7.txt" if WIN7 else "requirements-portable.txt"))],
        check=True,
    )

    if WIN7:
        copy_ucrt(app / "python")

    shutil.copy2(REPO / "main.py", app)
    shutil.copy2(REPO / "config.ini", app)
    shutil.copytree(REPO / "modules", app / "modules", ignore=shutil.ignore_patterns("__pycache__"))
    shutil.copytree(REPO / "DLL", app / "DLL")

    commit = os.environ.get("BUILD_COMMIT", "local")[:7]
    if WIN7:
        write_text(app / "ID_Printer.bat", WIN7_LAUNCHER, "cp950")
        write_text(app / "ID_Printer_debug.bat",
                   DEBUG_LAUNCHER.replace("chcp 65001 >nul\n", ""), "cp950")
    else:
        write_text(app / "ID_Printer.bat", LAUNCHER)
        write_text(app / "ID_Printer_debug.bat", DEBUG_LAUNCHER)
    # Windows 7 內建的解壓縮不支援中文檔名
    write_text(app / ("README.txt" if WIN7 else "使用說明.txt"),
               README.format(arch=ARCH, version=VERSION, commit=commit, note=CARD_NOTE[ARCH]), "utf-8-sig")

    zip_path = out / f"{NAME}.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for f in sorted(app.rglob("*")):
            if f.is_file():
                z.write(f, f.relative_to(out))
    if "GITHUB_ENV" in os.environ:
        with open(os.environ["GITHUB_ENV"], "a", encoding="utf-8") as f:
            f.write(f"NAME={NAME}\n")
    print(f"{zip_path} {zip_path.stat().st_size / 1e6:.1f} MB")


if __name__ == "__main__":
    main()
