"""用免安裝版內含的 Python 檢查套件、DLL、標籤產生與送印。

用法（工作目錄為免安裝版資料夾）: python\\python.exe -E -s smoke_test.py [印表機輸出檔]
"""
import os
import struct
import sys
import tempfile
import time

# CI 的輸出不是中文編碼，印中文會出錯
sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

APP = os.getcwd()
sys.path.insert(0, APP)

import PIL, barcode, reportlab, serial, sv_ttk, win32api, win32com.client, win32print  # noqa: E401,F401

for mod in (PIL, barcode, reportlab, serial, sv_ttk, win32print):
    assert os.path.abspath(mod.__file__).lower().startswith(APP.lower()), mod.__file__

import main
from modules.nhi_card_dll import NHICardDLL, NHICardDLLError
from modules.print_manager import PrintManager

is_32bit = struct.calcsize("P") == 4
dll_path = main.get_dll_path()
assert dll_path, "config.ini 的 dll_path 找不到檔案"
try:
    dll = NHICardDLL(dll_path)
    loaded = hasattr(dll.dll, "hisGetBasicData")
except NHICardDLLError as e:
    print("DLL:", e)
    loaded = False
assert os.getcwd() == APP, "載入 DLL 後工作目錄沒有恢復"
assert loaded == is_32bit, f"DLL 載入結果不符: loaded={loaded}, 32bit={is_32bit}"
print("DLL loaded:", loaded)

patient = {
    "id": "A123456789", "name": "測試病人", "dob": "1978/07/23", "sex": "男", "chart_no": "1161",
    "order_no": "DLO1234567", "tube": "04黃頭管(SST)", "note": "測試備註",
}
is_win7_build = sys.version_info[:2] == (3, 8)
if is_win7_build:
    # Windows 7 的微軟正黑體是 .ttf，假裝沒有 .ttc 來測試
    real_exists = os.path.exists
    os.path.exists = lambda p: not str(p).lower().endswith(".ttc") and real_exists(p)
pm = PrintManager()
assert pm.font_registered and pm.zpl_chinese_font_path, "找不到中文字型"
if is_win7_build:
    assert pm.zpl_chinese_font_path.endswith("msjh.ttf"), pm.zpl_chinese_font_path
    assert pm.zpl_bold_font_path.endswith("msjhbd.ttf"), pm.zpl_bold_font_path
pdf = os.path.join(tempfile.gettempdir(), "smoke.pdf")
pm._generate_label_pdf(patient, pdf)
assert open(pdf, "rb").read(5) == b"%PDF-"
zpl = pm._generate_zpl_content(patient)
assert zpl.strip().startswith("^XA") and zpl.strip().endswith("^XZ")

if len(sys.argv) > 1:
    target = sys.argv[1]
    print("printer:", win32print.GetDefaultPrinter())
    pm._send_zpl_to_printer(zpl)
    expected = zpl.encode("utf-8")
    for _ in range(60):
        if os.path.exists(target) and os.path.getsize(target) >= len(expected):
            break
        time.sleep(1)
    assert expected in open(target, "rb").read(), "印表機收到的內容與 ZPL 不同"
    print("ZPL received by printer port:", len(expected), "bytes")
print("OK")
