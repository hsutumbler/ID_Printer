# 晶片讀卡機（PC/SC）模組
"""
用 Windows 內建的智慧卡服務（winscard.dll）讀取健保卡基本資料。
一般 USB 晶片讀卡機都適用，不需要 COM 埠、健保署 DLL 或安全模組。
"""

import ctypes
from ctypes import byref, c_size_t, c_ubyte, c_uint32, c_void_p, c_wchar_p
from .logger import logger

# 選擇健保卡應用程式、讀取基本資料
SELECT_NHI = bytes.fromhex("00A4040010" "D1580000010000000000000000001100")
READ_PROFILE = bytes.fromhex("00CA1100020000")

SCARD_SCOPE_USER = 0
SCARD_SHARE_SHARED = 2
SCARD_PROTOCOL_T0_T1 = 3
SCARD_LEAVE_CARD = 0
SCARD_E_SHARING_VIOLATION = 0x8010000B
NO_CARD_CODES = (0x8010000C, 0x80100069)  # 沒有插卡、卡片已移除


class PCSCError(Exception):
    """晶片讀卡機錯誤"""
    pass


class _IORequest(ctypes.Structure):
    _fields_ = [("dwProtocol", c_uint32), ("cbPciLength", c_uint32)]


def _load_winscard():
    """載入 winscard.dll 並設定函式簽名，非 Windows 回傳 None"""
    if not hasattr(ctypes, "WinDLL"):
        return None
    lib = ctypes.WinDLL("winscard.dll")
    handle, dword_p, bytes_p = c_size_t, ctypes.POINTER(c_uint32), ctypes.POINTER(c_ubyte)
    signatures = {
        "SCardEstablishContext": [c_uint32, c_void_p, c_void_p, ctypes.POINTER(handle)],
        "SCardReleaseContext": [handle],
        "SCardListReadersW": [handle, c_wchar_p, c_void_p, dword_p],
        "SCardConnectW": [handle, c_wchar_p, c_uint32, c_uint32, ctypes.POINTER(handle), dword_p],
        "SCardDisconnect": [handle, c_uint32],
        "SCardBeginTransaction": [handle],
        "SCardEndTransaction": [handle, c_uint32],
        "SCardTransmit": [handle, ctypes.POINTER(_IORequest), bytes_p, c_uint32, c_void_p, bytes_p, dword_p],
    }
    for name, argtypes in signatures.items():
        function = getattr(lib, name)
        function.argtypes = argtypes
        function.restype = c_uint32
    return lib


def parse_profile(data):
    """解析健保卡基本資料（固定位元組位置，姓名為 Big5）"""
    def text(start, end):
        return data[start:end].decode("cp950", errors="replace").strip(" \u3000\0")

    return {
        "CARD_NUMBER": text(0, 12),
        "FULL_NAME": text(12, 32),
        "ID_NUMBER": text(32, 42),
        "BIRTH_DATE": text(42, 49),
        "SEX": text(49, 50),
    }


class PCSCReader:
    def __init__(self, lib=None):
        self.lib = lib or _load_winscard()

    def read_card(self):
        """
        逐一檢查晶片讀卡機，讀取第一張健保卡。

        返回:
            (讀卡機名稱清單, 健保卡資料)，沒有找到健保卡時資料為 None
        """
        if self.lib is None:
            return [], None

        context = c_size_t()
        code = self.lib.SCardEstablishContext(SCARD_SCOPE_USER, None, None, byref(context))
        if code != 0:
            logger.info(f"無法使用智慧卡服務，代碼: 0x{code:08X}")
            return [], None

        try:
            readers = self._list_readers(context)
            logger.info(f"晶片讀卡機: {readers}")
            busy = []
            for reader in readers:
                try:
                    card_data = self._read_from(context, reader, busy)
                except PCSCError as e:
                    # 可能是醫事人員卡或其他卡片，繼續檢查下一台
                    logger.warning(f"{reader}: {e}")
                    continue
                if card_data:
                    return readers, card_data
            if busy:
                raise PCSCError(f"晶片讀卡機正被其他程式使用：{'、'.join(busy)}\n\n請關閉其他讀卡程式後再讀一次。")
            return readers, None
        finally:
            self.lib.SCardReleaseContext(context)

    def _list_readers(self, context):
        size = c_uint32()
        if self.lib.SCardListReadersW(context, None, None, byref(size)) != 0:
            return []
        names = ctypes.create_unicode_buffer(size.value)
        if self.lib.SCardListReadersW(context, None, names, byref(size)) != 0:
            return []
        return [name for name in names[:size.value].split("\0") if name]

    def _read_from(self, context, reader, busy):
        """讀取一台讀卡機，沒有插卡時回傳 None"""
        card, protocol = c_size_t(), c_uint32()
        code = self.lib.SCardConnectW(context, reader, SCARD_SHARE_SHARED, SCARD_PROTOCOL_T0_T1,
                                      byref(card), byref(protocol))
        if code in NO_CARD_CODES:
            logger.info(f"{reader}: 沒有插卡")
            return None
        if code == SCARD_E_SHARING_VIOLATION:
            busy.append(reader)
            return None
        if code != 0:
            raise PCSCError(f"無法連接卡片，代碼: 0x{code:08X}")

        try:
            # 讀取期間避免其他程式插入指令
            code = self.lib.SCardBeginTransaction(card)
            if code != 0:
                raise PCSCError(f"無法開始讀取，代碼: 0x{code:08X}")
            try:
                self._transmit(card, protocol.value, SELECT_NHI)
                data = self._transmit(card, protocol.value, READ_PROFILE)
            finally:
                self.lib.SCardEndTransaction(card, SCARD_LEAVE_CARD)
        finally:
            self.lib.SCardDisconnect(card, SCARD_LEAVE_CARD)

        if len(data) < 50:
            raise PCSCError(f"健保卡資料長度不足: {len(data)} bytes")
        logger.info(f"{reader}: 已讀取健保卡")
        return parse_profile(data)

    def _transmit(self, card, protocol, command):
        """傳送指令並回傳資料，卡片回報錯誤時拋出例外"""
        data = b""
        while True:
            send = (c_ubyte * len(command))(*command)
            received = (c_ubyte * 258)()
            length = c_uint32(len(received))
            request = _IORequest(protocol, ctypes.sizeof(_IORequest))
            code = self.lib.SCardTransmit(card, byref(request), send, len(command), None, received, byref(length))
            if code != 0:
                raise PCSCError(f"讀取卡片失敗，代碼: 0x{code:08X}")
            response = bytes(received)[:length.value]
            if len(response) < 2:
                raise PCSCError("卡片沒有回傳狀態")
            data += response[:-2]
            sw1, sw2 = response[-2], response[-1]
            if sw1 == 0x61:
                # 還有資料，用 GET RESPONSE 取回
                command = bytes([0x00, 0xC0, 0x00, 0x00, sw2])
                continue
            if (sw1, sw2) != (0x90, 0x00):
                raise PCSCError(f"不是健保卡或無法讀取，卡片狀態: {sw1:02X}{sw2:02X}")
            return data
