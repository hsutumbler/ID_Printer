"""製作免安裝版資料夾與 zip（在 Windows 上，用要內含的那個 Python 執行）。

用法: python packaging/build_portable.py <輸出目錄>
Python 是 64 位元就產生 x64 版，是 32 位元就產生 x32 版。
"""
import os
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
ARCH = "x64" if struct.calcsize("P") == 8 else "x32"
NAME = f"ID_Printer_{ARCH}"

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

CARD_NOTE = {
    "x32": "這是 32 位元版，可以載入健保卡 DLL。櫃台要讀健保卡請用這一版。",
    "x64": "這是 64 位元版，不能讀健保卡，因為健保卡 DLL（CsHis.dll）是 32 位元。\n"
           "手工輸入、列印標籤和今日記錄都可以使用。要讀健保卡請改用 ID_Printer_x32。",
}

README = """ID_Printer 免安裝版（{arch}）
程式版本：{commit}

{note}

使用步驟
1. 把整個 zip 解壓縮到桌面或 D 槽，不要直接在 zip 裡面執行。
2. 把 Zebra 標籤機設為 Windows 的預設印表機。
3. 點兩下 ID_Printer.bat 啟動。

程式沒有出現時
點兩下 ID_Printer_debug.bat，把視窗裡的訊息截圖。
如果 Windows 或防毒軟體顯示已封鎖，請聯絡資訊室協助放行。

資料夾說明
config.ini  設定（採檢管清單、讀卡機 COM 埠等）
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
         "-r", str(REPO / "packaging" / "requirements-portable.txt")],
        check=True,
    )

    shutil.copy2(REPO / "main.py", app)
    shutil.copy2(REPO / "config.ini", app)
    shutil.copytree(REPO / "modules", app / "modules", ignore=shutil.ignore_patterns("__pycache__"))
    shutil.copytree(REPO / "DLL", app / "DLL")

    commit = os.environ.get("BUILD_COMMIT", "local")[:7]
    write_text(app / "ID_Printer.bat", LAUNCHER)
    write_text(app / "ID_Printer_debug.bat", DEBUG_LAUNCHER)
    write_text(app / "使用說明.txt",
               README.format(arch=ARCH, commit=commit, note=CARD_NOTE[ARCH]), "utf-8-sig")

    zip_path = out / f"{NAME}.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for f in sorted(app.rglob("*")):
            if f.is_file():
                z.write(f, f.relative_to(out))
    print(f"{zip_path} {zip_path.stat().st_size / 1e6:.1f} MB")


if __name__ == "__main__":
    main()
