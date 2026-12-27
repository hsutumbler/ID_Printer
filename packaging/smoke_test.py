"""用免安裝版內含的 Python 檢查套件、DLL、標籤產生與送印。

用法（工作目錄為免安裝版資料夾）: python\\python.exe -E -s smoke_test.py [印表機輸出檔]
"""
import os
import struct
import sys
import tempfile
import threading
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
from modules.print_manager import PrintManager, PrintManagerError

is_32bit = struct.calcsize("P") == 4
dll_path = main.get_dll_path()
assert dll_path, "config.ini 的 dll_path 找不到檔案"
try:
    dll = NHICardDLL(dll_path)
    loaded = hasattr(dll.dll, "hisGetBasicData")
except NHICardDLLError as e:
    print("DLL:", e)
    loaded = False
if loaded:
    # 雲端電腦沒有讀卡機：開埠要失敗，並說明找不到 COM 埠
    try:
        dll.read_card(3)
        raise SystemExit("沒有讀卡機卻讀取成功")
    except NHICardDLLError as e:
        print("read_card:", e)
        assert "COM3" in str(e) and "找不到讀卡機" in str(e), e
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

expected = zpl.encode("utf-8")


def wait_for_file(path):
    """等虛擬印表機寫出 ZPL，讀完後刪除檔案"""
    content = b""
    for _ in range(60):
        try:
            content = open(path, "rb").read()
            if expected in content:
                os.remove(path)
                return
        except OSError:
            pass
        time.sleep(0.5)
    raise SystemExit(f"印表機收到的內容與 ZPL 不同（{len(content)} bytes）")


def queued_jobs(name):
    handle = win32print.OpenPrinter(name)
    try:
        return win32print.EnumJobs(handle, 0, 10, 1)
    finally:
        win32print.ClosePrinter(handle)


def control_printer(name, command):
    handle = win32print.OpenPrinter(name, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS})
    try:
        win32print.SetPrinter(handle, 0, None, command)
    finally:
        win32print.ClosePrinter(handle)


target = sys.argv[1] if len(sys.argv) > 1 else None
if target:
    # 預設印表機是另一台，要自動找到 FakeZebra
    assert win32print.GetDefaultPrinter() == "FakeOffice"
    assert pm.find_label_printer() == "FakeZebra"
    pm._send_zpl_to_printer(zpl)
    wait_for_file(target)
    assert not queued_jobs("FakeZebra") and not queued_jobs("FakeOffice")
    print("ZPL received by printer port:", len(expected), "bytes")

    # 多台 Zebra 時先選連線中的，再選直接連接的；沒有 Zebra 時不能改用其他印表機
    def printer(name, driver="", offline=False, network=False):
        return {"name": name, "driver": driver, "offline": offline, "network": network}

    office = printer("FakeOffice", "Apeos C3530")
    pm.list_printers = lambda: [
        office, printer("A Zebra", offline=True), printer(r"\\srv\Zebra", network=True),
        printer("標籤", "ZDesigner ZD421-203dpi ZPL"),
    ]
    assert pm.find_label_printer() == "標籤"
    pm.fixed_printer_name = "A Zebra"
    assert pm.find_label_printer() == "A Zebra"
    pm.fixed_printer_name = "已移除的印表機"
    assert pm.find_label_printer() == "標籤"
    pm.list_printers = lambda: [office]
    assert pm.find_label_printer() == ""
    try:
        pm._send_zpl_to_printer(zpl)
        raise SystemExit("找不到標籤機卻顯示成功")
    except PrintManagerError as e:
        print("no printer:", e)

# 用假的 DLL 檢查讀卡流程：開埠 → 讀卡 → 關埠，失敗時也要關埠
import ctypes
from modules import ui


class FakeDLL:
    def __init__(self, code):
        self.code, self.calls = code, []

    def csOpenCom(self, port):
        self.calls.append(("open", port))
        return 0

    def csCloseCom(self):
        self.calls.append(("close",))
        return 0

    def hisGetBasicData(self, buffer, length):
        self.calls.append(("read",))
        data = "000012345678測試病人".encode("big5").ljust(32) + b"A1234567890670723M1040929"
        ctypes.memmove(buffer, data.ljust(72), 72)
        return self.code


from modules import pcsc_reader

readers, card_data = pcsc_reader.PCSCReader().read_card()
print("winscard readers:", readers)
assert card_data is None


class FakeWinscard:
    """模擬兩台晶片讀卡機：第一台插醫事人員卡，第二台插健保卡"""

    READERS = "Reader A\0Reader B\0\0"
    PROFILE = ("000012345678".encode() + "測試病人".encode("big5").ljust(20)
               + b"A1234567890670723M1040929")

    def __init__(self, code=0):
        self.code, self.open_cards, self.contexts = code, 0, 0

    def SCardEstablishContext(self, scope, r1, r2, context):
        self.contexts += 1
        return 0

    def SCardReleaseContext(self, context):
        self.contexts -= 1
        return 0

    def SCardListReadersW(self, context, groups, names, size):
        size._obj.value = len(self.READERS)
        if names is not None:
            names[:len(self.READERS)] = self.READERS
        return 0

    def SCardConnectW(self, context, reader, share, protocols, card, protocol):
        if reader == "Reader B" and self.code:
            return self.code
        card._obj.value, protocol._obj.value = (1 if reader == "Reader A" else 2), 2
        self.open_cards += 1
        return 0

    def SCardBeginTransaction(self, card):
        return 0

    def SCardEndTransaction(self, card, disposition):
        return 0

    def SCardDisconnect(self, card, disposition):
        self.open_cards -= 1
        return 0

    def SCardTransmit(self, card, request, send, send_length, recv_request, received, length):
        command = bytes(send)
        if card.value == 1:
            response = b"\x6a\x82"
        elif command[1] == 0xA4:
            assert len(command) == 21 and command[4] == 16
            response = b"\x90\x00"
        elif command[1] == 0xCA:
            response = b"\x61\x39"
        else:
            assert command == b"\x00\xc0\x00\x00\x39"
            response = self.PROFILE + b"\x90\x00"
        received[:len(response)] = response
        length._obj.value = len(response)
        return 0


dialogs = []
main_thread = threading.get_ident()


def fake_showerror(title, message, **kwargs):
    dialogs.append((message, threading.get_ident() == main_thread, str(app.read_button["state"])))


ui.messagebox.showerror = ui.messagebox.showwarning = fake_showerror  # 真的對話框會讓測試停住
# 使用者用 Windows 7 記事本改版次，存檔會加上 BOM
config_text = open("config.ini", encoding="utf-8").read()
assert "版次 = Ver_2_20261223" in config_text
with open("config.ini", "w", encoding="utf-8-sig") as f:
    f.write(config_text.replace("版次 = Ver_2_20261223", "版次 = 第3版 100%"))
assert main.get_dll_path() == dll_path
root, app = ui.create_app(dll_path)
assert "第3版 100%" in [w.cget("text") for w in root.winfo_children() if w.winfo_class() == "Label"]
assert app.tube_types, "加上 BOM 後讀不到設定"
nhi = NHICardDLL.__new__(NHICardDLL)
nhi.dll_path, nhi.initialized, nhi.is_gnt_dll, nhi.com_object = "CsHis.dll", True, False, None
app.card_reader.nhi_dll, app.card_reader.use_dll = nhi, True
no_pcsc = app.card_reader.pcsc = pcsc_reader.PCSCReader(FakeWinscard())
no_pcsc.read_card = lambda: ([], None)


def read(code, expected_calls=(("open", 2), ("read",), ("close",))):
    nhi.dll = FakeDLL(code)
    app.start_read_card()
    assert str(app.read_button["state"]) == "disabled"
    deadline = time.time() + 15
    while str(app.read_button["state"]) == "disabled" and time.time() < deadline:
        root.update()
        time.sleep(0.02)
    assert str(app.read_button["state"]) == "normal", "讀卡後按鈕沒有恢復"
    assert nhi.dll.calls == list(expected_calls), nhi.dll.calls


read(0)
assert app.patient_name_var.get() == "測試病人" and app.patient_id_var.get() == "A123456789"
assert not dialogs, dialogs
for code, text in ((4000, "沒有回應"), (4013, "沒有插入健保卡"), (4999, "4999")):
    dialogs.clear()
    read(code)
    assert len(dialogs) == 1 and text in dialogs[0][0] and dialogs[0][1:] == (True, "normal"), dialogs

# 晶片讀卡機：讀到健保卡就不使用 DLL；沒插卡時改試 DLL，並提示插卡
card = FakeWinscard()
app.card_reader.pcsc = pcsc_reader.PCSCReader(card)
app._clear_data_without_confirm()
dialogs.clear()
read(4000, expected_calls=())
assert not dialogs, dialogs
assert (app.patient_name_var.get(), app.patient_id_var.get(), app.patient_dob_var.get(),
        app.patient_sex_var.get()) == ("測試病人", "A123456789", "067/07/23", "男")
assert (card.open_cards, card.contexts) == (0, 0)
app.card_reader.pcsc = pcsc_reader.PCSCReader(FakeWinscard(0x8010000C))
read(4000)
assert len(dialogs) == 1 and "晶片讀卡機沒有讀到健保卡" in dialogs[0][0], dialogs
dialogs.clear()
app.card_reader.pcsc = pcsc_reader.PCSCReader(FakeWinscard(0x8010000B))
read(0, expected_calls=())
assert len(dialogs) == 1 and "其他程式使用" in dialogs[0][0], dialogs
print("read flow OK")

if target:
    # 印表機暫停時：不能顯示成功、不能留下記錄、工作要從佇列取消、單號留在清單；恢復後可以印出
    def records():
        return app.record_manager.get_today_records()

    dialogs.clear()
    app.card_reader.pcsc = no_pcsc
    read(0)  # 要有病人資料才能列印
    assert not dialogs and app.current_patient_data, dialogs
    app.order_tree.insert("", "end", values=("DLO1234567", "04黃頭管(SST)", "冰浴", 2))
    app.order_tree.insert("", "end", values=("DLO7654321", "07紫頭管3mL", "", 1))
    count = len(records())
    control_printer("FakeZebra", win32print.PRINTER_CONTROL_PAUSE)
    dialogs.clear()
    app.print_labels()
    print("paused:", dialogs)
    assert len(dialogs) == 1 and "已暫停列印" in dialogs[0][0], dialogs
    assert "列印失敗" in app.status_text.get()
    assert len(app.order_tree.get_children()) == 2 and len(records()) == count
    for _ in range(20):
        if not queued_jobs("FakeZebra"):
            break
        time.sleep(0.5)
    assert not queued_jobs("FakeZebra"), "失敗的工作還留在佇列"

    control_printer("FakeZebra", win32print.PRINTER_CONTROL_RESUME)
    dialogs.clear()
    app.print_labels()
    assert not dialogs, dialogs
    assert "已送出 3 張" in app.status_text.get(), app.status_text.get()
    assert not app.order_tree.get_children() and len(records()) == count + 2
    assert os.path.getsize(target) > 0
    log = open("logs/app_log.log", encoding="utf-8").read()
    assert "測試病人" not in log and "A123456789" not in log, "日誌含有病人資料"

    # 找不到 Zebra 時提示並停止，不送到其他印表機
    app.print_manager.list_printers = lambda: [office]
    app.print_labels()
    assert len(dialogs) == 1 and "找不到 Zebra" in dialogs[0][0], dialogs
    assert len(records()) == count + 2
    print("print flow OK")
root.destroy()
print("OK")
