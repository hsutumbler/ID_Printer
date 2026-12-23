# 使用者介面模組
import tkinter as tk
from tkinter import ttk, messagebox, font
import configparser
import datetime
import os
import queue
import sys
from .logger import logger, mask_name
from .card_reader import CardReader, CardReaderError
from .data_processor import DataProcessor, DataProcessingError
from .print_manager import PrintManager, PrintManagerError
from .record_manager import RecordManager, RecordManagerError
from .version import APP_TITLE, VERSION_LABEL
from . import theme
from .widgets import COLORS, Card, StepHeader, Segmented, StatusPill, OrderList, resolve_tube_color, NO_TUBE

# Windows 7 的字型沒有印表機圖示，會顯示成方框，所以只在較新的系統顯示
if sys.platform == 'win32' and sys.getwindowsversion() < (6, 2):
    PRINT_ICON = ""
else:
    PRINT_ICON = "🖨  "

PRINTER_WARNING_COLOR = '#b42318'

class MedicalCardApp:
    def __init__(self, root, dll_path=None):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1180x720")  # 寬螢幕雙欄版面
        self.root.resizable(True, True)  # 允許調整視窗大小
        self.root.minsize(1040, 660)  # 最小視窗大小需容納所有欄位
        
        # 介面樣式：定案1（Sun Valley 淺色主題），需在設定字體前套用
        theme.apply_base_theme(self.root)
        
        # 設定全局字體為微軟正黑體
        self.default_font = "微軟正黑體"
        self.setup_fonts()
        
        # 初始化各模組
        try:
            # 初始化健保卡讀取模組，傳入 DLL 路徑
            self.card_reader = CardReader(dll_path)
            
            # 初始化其他模組
            self.data_processor = DataProcessor()
            self.print_manager = PrintManager()
            self.record_manager = RecordManager()
            
            # 記錄 DLL 使用狀態和離線模式
            self.dll_path = dll_path
            self.dll_enabled = self.card_reader.use_dll
            self.offline_mode = self.card_reader.offline_mode
            self.offline_auto_print = self.card_reader.offline_auto_print
            
            logger.info("所有模組初始化完成")
        except Exception as e:
            logger.error(f"模組初始化失敗: {e}")
            messagebox.showerror("初始化錯誤", f"系統初始化失敗: {e}")
            return
        
        # 病人資料
        self.current_patient_data = None
        self.records_tree = None
        self.records_data = {}
        
        # 初始化讀取時間變數
        self.read_time_var = tk.StringVar()
        
        # 建立 UI
        self.create_widgets()
        
        # 套用定案1 的淺灰立體按鈕
        theme.apply_raised_buttons(self.root, self.default_font)
        theme.apply_primary_button(self.root, self.default_font, self.print_button)
        
        # 顯示今日統計
        self.update_statistics()
        
    def setup_fonts(self):
        """設定全局字體為微軟正黑體"""
        # 獲取所有 Tkinter 字體名稱
        font_names = list(font.families())
        
        # 檢查微軟正黑體是否可用
        if "微軟正黑體" in font_names:
            self.default_font = "微軟正黑體"
        elif "Microsoft JhengHei" in font_names:
            self.default_font = "Microsoft JhengHei"
        elif "Microsoft JhengHei UI" in font_names:
            self.default_font = "Microsoft JhengHei UI"
        else:
            # 如果都不可用，使用系統預設字體
            self.default_font = "TkDefaultFont"
            logger.warning("找不到微軟正黑體字體，使用系統預設字體")
            
        # 設定 Tkinter 預設字體
        default_font = font.nametofont("TkDefaultFont")
        default_font.configure(family=self.default_font)
        
        text_font = font.nametofont("TkTextFont")
        text_font.configure(family=self.default_font)
        
        fixed_font = font.nametofont("TkFixedFont")
        fixed_font.configure(family=self.default_font)
        
        # 設定 ttk 主題
        style = ttk.Style()
        style.configure(".", font=(self.default_font, 10))
        style.configure("TButton", font=(self.default_font, 10))
        style.configure("TLabel", font=(self.default_font, 10))
        style.configure("TEntry", font=(self.default_font, 10))
        
        # 創建一個主要按鈕樣式
        style.configure("primary.TButton", font=(self.default_font, 10, "bold"))
        
        logger.info(f"設定全局字體為: {self.default_font}")
        
        logger.info("使用者介面初始化完成")

    def create_widgets(self):
        """建立 UI 元件：上方標題列 + 頁面（主畫面、今日統計、補列印）"""
        f = self.default_font
        self.root.configure(bg=COLORS['app_bg'])
        
        self.status_text = tk.StringVar()
        # 根據離線模式設定初始狀態訊息
        if self.offline_mode:
            if self.dll_enabled:
                self.status_text.set("離線模式已啟用 - 請插入健保卡並點擊讀取")
            else:
                self.status_text.set("離線模式 - 未找到健保卡 DLL，請檢查健保署讀卡機控制軟體安裝")
        else:
            self.status_text.set("請插入健保卡並點擊讀取")
        
        self.mode_var = tk.StringVar(value="card")  # 預設為讀卡模式
        self.page_var = tk.StringVar(value="main")
        self.stats_text = tk.StringVar()
        
        # ===== 上方標題列 =====
        header = tk.Frame(self.root, bg=COLORS['header_bg'], height=60, padx=22)
        header.pack(fill='x')
        header.pack_propagate(False)
        tk.Frame(self.root, bg=COLORS['divider'], height=1).pack(fill='x')
        
        tk.Label(header, text="健保卡標籤列印系統", bg=COLORS['header_bg'], fg=COLORS['text'],
                 font=(f, 15, 'bold')).pack(side='left')
        tk.Label(header, text="檢驗科抽血櫃台", bg=COLORS['header_bg'], fg=COLORS['faint'],
                 font=(f, 10)).pack(side='left', padx=(8, 24))
        
        # 頁面切換
        Segmented(header, self.page_var, [("main", "主畫面"), ("records", "今日記錄")],
                  f, command=self.show_page, size=11, container_bg=COLORS['header_bg'],
                  selected_bg=COLORS['seg_bg'], padx=14, pady=6).pack(side='left')
        
        # 讀卡 / 手工模式
        self.mode_switch = Segmented(header, self.mode_var, [("card", "讀卡模式"), ("manual", "手工模式")],
                                     f, command=self.on_mode_change, size=10)
        self.mode_switch.pack(side='right')
        
        # 狀態標籤
        self.status_label = StatusPill(header, self.status_text, f)
        self.status_label.pack(side='right', padx=(0, 14))
        
        # ===== 頁面容器 =====
        pages = tk.Frame(self.root, bg=COLORS['app_bg'])
        pages.pack(fill='both', expand=True)
        pages.rowconfigure(0, weight=1)
        pages.columnconfigure(0, weight=1)
        self.pages = {}
        for name in ("main", "records"):
            page = tk.Frame(pages, bg=COLORS['app_bg'], padx=22, pady=18)
            page.grid(row=0, column=0, sticky='nsew')
            self.pages[name] = page
        
        self.create_main_page(self.pages["main"])
        self.stats_content_created = False
        self.create_stats_content()
        self.show_page()
        
        # 版本號標籤 - 放在主視窗右下方
        tk.Label(self.root, text=VERSION_LABEL, bg=COLORS['app_bg'], fg=COLORS['faint'],
                 font=(f, 8)).place(relx=1.0, rely=1.0, anchor='se', x=-8, y=-2)

    def create_main_page(self, page):
        """主畫面：左欄病人資料，右欄掃描檢驗單與列印"""
        f = self.default_font
        page.columnconfigure(0, weight=0, minsize=380)
        page.columnconfigure(1, weight=1)
        page.rowconfigure(0, weight=1)
        
        # ===== 左欄：1 病人資料 =====
        patient_card = Card(page, padding=20)
        patient_card.grid(row=0, column=0, sticky='nsew', padx=(0, 18))
        StepHeader(patient_card, 1, "病人資料", f, hint="請核對姓名與生日").pack(fill='x', pady=(0, 10))
        
        self.patient_chart_no_var = tk.StringVar()
        self.patient_id_var = tk.StringVar()
        self.patient_name_var = tk.StringVar()
        self.patient_sex_var = tk.StringVar()
        self.patient_dob_var = tk.StringVar()
        self.patient_note_var = tk.StringVar()
        
        # 姓名（放大顯示，方便核對）
        self.name_entry = ttk.Entry(patient_card, textvariable=self.patient_name_var,
                                    font=(f, 24, 'bold'), state='readonly', width=10)
        self.name_entry.pack(fill='x')
        self.patient_summary_var = tk.StringVar()
        tk.Label(patient_card, textvariable=self.patient_summary_var, bg=COLORS['card_bg'], fg=COLORS['muted'],
                 font=(f, 11), anchor='w').pack(fill='x', pady=(4, 12))
        
        fields = tk.Frame(patient_card, bg=COLORS['card_bg'])
        fields.pack(fill='x')
        fields.columnconfigure(0, weight=1, uniform='patient_field')
        fields.columnconfigure(1, weight=1, uniform='patient_field')
        
        def field(label_text, variable, row, column, state, columnspan=1):
            cell = tk.Frame(fields, bg=COLORS['card_bg'])
            cell.grid(row=row, column=column, columnspan=columnspan, sticky='ew',
                      padx=(0, 6) if column == 0 and columnspan == 1 else (6, 0) if column == 1 else 0, pady=(0, 10))
            tk.Label(cell, text=label_text, bg=COLORS['card_bg'], fg=COLORS['muted'], font=(f, 10),
                     anchor='w').pack(fill='x', pady=(0, 3))
            entry = ttk.Entry(cell, textvariable=variable, font=(f, 13), state=state, width=8)
            entry.pack(fill='x')
            return entry
        
        self.chart_no_entry = field("病歷號", self.patient_chart_no_var, 0, 0, 'normal')
        self.id_entry = field("身分證", self.patient_id_var, 0, 1, 'readonly')
        self.sex_entry = field("性別", self.patient_sex_var, 1, 0, 'readonly')
        self.dob_entry = field("生日", self.patient_dob_var, 1, 1, 'readonly')
        self.note_entry = field("備註（限 10 字）", self.patient_note_var, 2, 0, 'normal', columnspan=2)
        
        # 綁定備註欄位的字數限制
        self.patient_note_var.trace_add('write', self._on_note_change)
        
        # 讀卡 / 清除按鈕放在左欄底部
        left_buttons = tk.Frame(patient_card, bg=COLORS['card_bg'])
        left_buttons.pack(side='bottom', fill='x')
        left_buttons.columnconfigure(0, weight=1, uniform='left_button')
        left_buttons.columnconfigure(1, weight=1, uniform='left_button')
        self.read_button = ttk.Button(left_buttons, text="讀取健保卡", command=self.start_read_card)
        self.read_button.grid(row=0, column=0, sticky='ew', padx=(0, 6))
        ttk.Button(left_buttons, text="清除資料", command=self.clear_data).grid(row=0, column=1, sticky='ew', padx=(6, 0))
        
        # ===== 右欄：2 掃描檢驗單、3 列印 =====
        order_card = Card(page, padding=20)
        order_card.grid(row=0, column=1, sticky='nsew')
        self.create_order_section(order_card)
        
        # 綁定輸入欄位的變更事件
        for var in (self.patient_chart_no_var, self.patient_id_var, self.patient_name_var,
                    self.patient_dob_var, self.patient_sex_var):
            var.trace_add('write', self._on_data_change)
        for var in (self.patient_sex_var, self.patient_dob_var):
            var.trace_add('write', self._update_patient_summary)
        self._update_patient_summary()

    def _update_patient_summary(self, *args):
        """姓名下方的「性別 · 生日」摘要"""
        parts = [self.patient_sex_var.get().strip(), self.patient_dob_var.get().strip()]
        self.patient_summary_var.set(" · ".join(p for p in parts if p) or "尚未讀取病人資料")

    def show_page(self):
        """切換頁面；切到今日統計或補列印時重新載入記錄"""
        name = self.page_var.get()
        self.pages[name].tkraise()
        if name == "records" and getattr(self, 'stats_content_created', False):
            logger.info("切換到今日記錄頁面，重新載入資料")
            self.refresh_stats_content()

    def _load_order_settings(self):
        """從 config.ini 讀取採檢管清單與列印張數設定"""
        config = configparser.ConfigParser()
        config.read('config.ini', encoding='utf-8')
        
        # 每行一種採檢管，格式「名稱 | 管色」，管色可省略
        raw_tubes = config.get('採檢管設定', 'tube_types', fallback='')
        tubes = []
        colors = {}
        for line in raw_tubes.replace(',', '\n').splitlines():
            name, _, color_name = line.partition('|')
            name = name.strip()
            if not name or name in tubes:
                continue
            tubes.append(name)
            color = resolve_tube_color(color_name)
            if color:
                colors[name] = color
            elif color_name.strip():
                logger.warning(f"無法辨識採檢管 {name} 的管色: {color_name.strip()}")
        if not tubes:
            tubes = ["04黃頭管(SST)", "05綠頭管", "07紫頭管3mL"]
            colors = {tubes[0]: resolve_tube_color('黃'), tubes[1]: resolve_tube_color('綠'),
                      tubes[2]: resolve_tube_color('紫')}
            logger.warning("config.ini 未設定採檢管清單，使用預設清單")
        self.tube_types = tubes
        self.tube_colors = colors
        
        self.default_copies = config.getint('標籤設定', 'default_print_count', fallback=1)
        self.max_copies = config.getint('標籤設定', 'max_print_count', fallback=10)
        logger.info(f"採檢管清單: {', '.join(self.tube_types)}")

    def create_order_section(self, card):
        """建立右欄：掃描單號、選擇採檢管與張數、單號清單、列印"""
        self._load_order_settings()
        f = self.default_font
        
        StepHeader(card, 2, "掃描檢驗單", f).pack(fill='x', pady=(0, 12))
        
        # 輸入列：單號、採檢管、張數、加入（標籤在上方）
        input_frame = tk.Frame(card, bg=COLORS['card_bg'])
        input_frame.pack(fill='x')
        input_frame.columnconfigure(0, weight=3, uniform='order_input')
        input_frame.columnconfigure(1, weight=2, uniform='order_input')
        
        def caption(text, column):
            tk.Label(input_frame, text=text, bg=COLORS['card_bg'], fg=COLORS['muted'], font=(f, 10),
                     anchor='w').grid(row=0, column=column, sticky='w', pady=(0, 3))
        
        caption("單號", 0)
        self.order_no_var = tk.StringVar()
        self.order_no_entry = ttk.Entry(input_frame, textvariable=self.order_no_var, font=(f, 14), width=10)
        self.order_no_entry.grid(row=1, column=0, sticky='ew', padx=(0, 12))
        # 條碼掃描器會在單號後送出 Enter，按 Enter 即加入清單
        self.order_no_entry.bind('<Return>', lambda event: self.add_order(allow_blank_order=False))
        
        caption("採檢管", 1)
        # 第一個選項「不指定」：只印病人基本資料，不印採檢管
        self.tube_var = tk.StringVar(value=NO_TUBE)
        self.tube_combo = ttk.Combobox(input_frame, textvariable=self.tube_var, values=[NO_TUBE] + self.tube_types,
                                       state='readonly', font=(f, 12), width=8)
        self.tube_combo.grid(row=1, column=1, sticky='ew', padx=(0, 12))
        
        caption("張數", 2)
        self.copies_var = tk.IntVar(value=self.default_copies)
        self.copies_spinbox = ttk.Spinbox(input_frame, from_=1, to=self.max_copies, width=3,
                                          textvariable=self.copies_var, font=(f, 12))
        self.copies_spinbox.grid(row=1, column=2, sticky='ew', padx=(0, 12))
        self.copies_spinbox.bind('<Return>', lambda event: self.add_order())
        # 清單是空的時，「共列印 X 張」跟著張數欄位顯示
        self.copies_var.trace_add('write', lambda *args: self._on_orders_changed())
        
        ttk.Button(input_frame, text="＋ 加入", command=self.add_order, width=8).grid(row=1, column=3, sticky='ns')
        
        # ===== 3 列印（放在卡片底部）=====
        print_bar = tk.Frame(card, bg=COLORS['card_bg'])
        print_bar.pack(side='bottom', fill='x')
        tk.Frame(print_bar, bg=COLORS['row_border'], height=1).pack(fill='x', pady=(0, 14))
        bar = tk.Frame(print_bar, bg=COLORS['card_bg'])
        bar.pack(fill='x')
        StepHeader(bar, 3, "列印", f).pack(side='left')
        
        # 標籤機選擇，記在 config.ini 供下次使用
        printer_row = tk.Frame(print_bar, bg=COLORS['card_bg'])
        printer_row.pack(fill='x', pady=(12, 0))
        tk.Label(printer_row, text="標籤機", bg=COLORS['card_bg'], fg=COLORS['muted'],
                 font=(f, 10)).pack(side='left', padx=(0, 8))
        self.printer_var = tk.StringVar(value=self.print_manager.detect_label_printer())
        self.printer_combo = ttk.Combobox(printer_row, textvariable=self.printer_var, state='readonly',
                                          font=(f, 11), width=28, postcommand=self._refresh_printers)
        self.printer_combo.pack(side='left')
        self.printer_combo.bind('<<ComboboxSelected>>', self._on_printer_selected)
        self.printer_hint = tk.Label(printer_row, bg=COLORS['card_bg'], font=(f, 10), anchor='w')
        self.printer_hint.pack(side='left', fill='x', expand=True, padx=(10, 0))
        self._update_printer_hint()
        
        # 一律使用大標籤機（ZPL）列印
        self.printer_mode_var = tk.StringVar(value="zpl")
        
        self.print_button = ttk.Button(bar, text=f"{PRINT_ICON}列印標籤", command=self.print_labels,
                                       state=tk.DISABLED)
        self.print_button.pack(side='right', ipadx=10)
        
        totals = tk.Frame(bar, bg=COLORS['card_bg'])
        totals.pack(side='right', padx=(0, 18))
        self.label_count_var = tk.StringVar()
        tk.Label(totals, textvariable=self.label_count_var, bg=COLORS['card_bg'], fg=COLORS['text'],
                 font=(f, 14, 'bold'), anchor='e').pack(fill='x')
        
        # 提示文字
        self.order_summary_var = tk.StringVar(value="雙擊採檢管或張數即可修改，按 ✕ 刪除")
        tk.Label(card, textvariable=self.order_summary_var, bg=COLORS['card_bg'], fg=COLORS['faint'],
                 font=(f, 10), anchor='w').pack(side='bottom', fill='x', pady=(8, 12))
        
        # 單號清單
        self.order_tree = OrderList(card, [NO_TUBE] + self.tube_types, self.max_copies, f,
                                    on_change=self._on_order_list_edited,
                                    on_error=lambda msg: messagebox.showwarning("張數錯誤", msg),
                                    tube_colors=self.tube_colors)
        self.order_tree.pack(fill='both', expand=True, pady=(16, 0))
        self.order_tree.bind('<Delete>', lambda event: self.delete_selected_orders())
        
        self._on_orders_changed()

    def _refresh_printers(self):
        """展開選單時重新取得印表機清單"""
        self.printer_combo.config(values=[name for name, _ in self.print_manager.list_printers()])

    def _on_printer_selected(self, event=None):
        self.print_manager.set_printer(self.printer_var.get())
        self.printer_combo.selection_clear()
        self._update_printer_hint()

    def _update_printer_hint(self):
        """顯示驅動程式名稱，看起來不是 Zebra 標籤機時提醒"""
        name = self.printer_var.get()
        if not name:
            self.printer_hint.config(text="請選擇標籤機", fg=PRINTER_WARNING_COLOR)
            return
        driver = self.print_manager.get_printer_driver(name)
        if self.print_manager.looks_like_label_printer(name, driver):
            self.printer_hint.config(text=driver, fg=COLORS['muted'])
        else:
            self.printer_hint.config(text=f"⚠ 可能不是 Zebra 標籤機：{driver or '驅動程式不明'}",
                                     fg=PRINTER_WARNING_COLOR)

    def _check_printer_selected(self):
        """沒選標籤機就不列印，避免送到其他印表機"""
        if self.printer_var.get() or sys.platform != 'win32':
            return True
        messagebox.showwarning("尚未選擇標籤機", "請先在畫面下方的「標籤機」選擇要使用的標籤機")
        return False

    def _on_order_list_edited(self, edited=None):
        """清單中的單號被修改或刪除"""
        if edited:
            item_id, values = edited
            logger.info(f"修改單號 {values[0]}: 採檢管 {values[1]}, 張數 {values[2]}")
        self._on_orders_changed()

    def _get_orders(self):
        """取得清單中的所有單號資料"""
        orders = []
        for item_id in self.order_tree.get_children():
            order_no, tube, copies = self.order_tree.item(item_id, 'values')
            orders.append({"item_id": item_id, "order_no": str(order_no), "tube": tube, "copies": int(copies)})
        return orders

    def _on_orders_changed(self):
        """清單變更後更新提示文字與列印按鈕狀態"""
        orders = self._get_orders()
        if orders:
            total_labels = sum(o["copies"] for o in orders)
        else:
            # 清單是空的：按「列印標籤」會直接依輸入列（張數欄位）列印
            try:
                total_labels = self._parse_copies(self.copies_var.get()) or 0
            except tk.TclError:  # 張數欄位正在輸入、還不是數字
                total_labels = 0
        self.label_count_var.set(f"共列印 {total_labels} 張")
        self._update_print_button_state()

    def _update_print_button_state(self):
        """有病人資料就能列印（清單是空的時，直接依輸入列列印）"""
        if not hasattr(self, 'print_button'):
            return
        if self.current_patient_data:
            self.print_button.config(state=tk.NORMAL)
        else:
            self.print_button.config(state=tk.DISABLED)

    def _parse_copies(self, value):
        """檢查張數，正確時回傳整數，錯誤時回傳 None"""
        try:
            copies = int(str(value).strip())
        except (ValueError, tk.TclError):
            return None
        if 1 <= copies <= self.max_copies:
            return copies
        return None

    def _read_input_row(self):
        """檢查輸入列（單號可空白），正確時回傳 (單號, 採檢管, 張數)，錯誤時回傳 None"""
        order_no = self.order_no_var.get().strip().upper()
        
        if order_no:
            # 單號只能包含英文字母與數字（條碼格式）
            if not order_no.isascii() or not order_no.isalnum():
                messagebox.showwarning("單號錯誤", f"單號格式不正確：{order_no}\n請重新掃描檢驗單條碼")
                self.order_no_entry.select_range(0, tk.END)
                self.order_no_entry.focus_set()
                return None
            
            # 重複單號警告
            if any(o["order_no"] == order_no for o in self._get_orders()):
                messagebox.showwarning("單號重複", f"單號 {order_no} 已在清單中")
                self.order_no_var.set("")
                self.order_no_entry.focus_set()
                return None
        
        copies = self._parse_copies(self.copies_spinbox.get())
        if copies is None:
            messagebox.showwarning("張數錯誤", f"張數必須為 1-{self.max_copies} 之間的整數")
            self.copies_spinbox.focus_set()
            return None
        
        return order_no, self.tube_var.get(), copies

    def _reset_input_row(self):
        """清空單號、張數恢復預設，準備掃描下一張"""
        self.order_no_var.set("")
        self.copies_var.set(self.default_copies)
        self.order_no_entry.focus_set()

    def add_order(self, allow_blank_order=True):
        """將輸入列加入清單（單號可空白，只印病人基本資料與採檢管）"""
        self._close_order_editor()
        # 在單號欄按 Enter 但沒有內容時不加入，避免誤加空白列
        if not allow_blank_order and not self.order_no_var.get().strip():
            self.order_no_entry.focus_set()
            return
        
        row = self._read_input_row()
        if row is None:
            return
        order_no, tube, copies = row
        item_id = self.order_tree.insert('', 'end', values=(order_no, tube, copies))
        self.order_tree.see(item_id)
        logger.info(f"加入單號: {order_no or '（無單號）'}, 採檢管: {tube}, 張數: {copies}")
        
        self._reset_input_row()
        self._on_orders_changed()

    def delete_selected_orders(self):
        """刪除清單中選取的單號"""
        self._close_order_editor()
        selected = self.order_tree.selection()
        if not selected:
            messagebox.showinfo("刪除", "請先在清單中選取要刪除的單號")
            return
        for item_id in selected:
            logger.info(f"刪除單號: {self.order_tree.item(item_id, 'values')[0]}")
            self.order_tree.delete(item_id)
        self._on_orders_changed()

    def clear_orders(self):
        """清空單號清單"""
        self._close_order_editor()
        self.order_tree.delete(*self.order_tree.get_children())
        self.order_no_var.set("")
        self.tube_var.set(NO_TUBE)
        self.copies_var.set(self.default_copies)
        self._on_orders_changed()

    def _close_order_editor(self):
        """關閉清單中的編輯元件"""
        self.order_tree.close_editor()

    def create_stats_content(self):
        """建立今日記錄頁面：今日統計、列印記錄、匯出與補印"""
        if self.stats_content_created:
            return
        f = self.default_font
        
        stats_card = Card(self.pages["records"], padding=20)
        stats_card.pack(fill='both', expand=True)
        title_row = tk.Frame(stats_card, bg=COLORS['card_bg'])
        title_row.pack(fill='x', pady=(0, 14))
        tk.Label(title_row, text="今日記錄", bg=COLORS['card_bg'], fg=COLORS['text'],
                 font=(f, 14, 'bold')).pack(side='left')
        
        tiles = tk.Frame(stats_card, bg=COLORS['card_bg'])
        tiles.pack(fill='x', pady=(0, 14))
        self.stat_vars = {}
        for index, (key, text) in enumerate((("total_reads", "讀取次數"), ("total_prints", "列印筆數"),
                                             ("total_labels", "列印標籤張數"))):
            tile = tk.Frame(tiles, bg=COLORS['table_head_bg'], highlightthickness=1,
                            highlightbackground='#eef0f3', padx=16, pady=10)
            tile.grid(row=0, column=index, sticky='ew', padx=(0 if index == 0 else 12, 0))
            tiles.columnconfigure(index, weight=1, uniform='stat_tile')
            tk.Label(tile, text=text, bg=COLORS['table_head_bg'], fg=COLORS['muted'], font=(f, 10),
                     anchor='w').pack(fill='x')
            var = tk.StringVar(value="0")
            tk.Label(tile, textvariable=var, bg=COLORS['table_head_bg'], fg=COLORS['text'], font=(f, 22, 'bold'),
                     anchor='w').pack(fill='x')
            self.stat_vars[key] = var
        
        tk.Label(stats_card, text="補印：選取一筆記錄後按「列印」，再輸入要補印的張數。",
                 bg=COLORS['card_bg'], fg=COLORS['muted'], font=(f, 10), anchor='w').pack(fill='x', pady=(0, 8))
        
        # 匯出與列印按鈕放在右下角（需在表格之前 pack 才能保留底部空間）
        bottom = tk.Frame(stats_card, bg=COLORS['card_bg'])
        bottom.pack(side='bottom', fill='x', pady=(14, 0))
        ttk.Button(bottom, text=f"{PRINT_ICON}列印", command=self.reprint_selected_labels, width=8).pack(side='right')
        ttk.Button(bottom, text="匯出", command=self.export_today_complete_data, width=8).pack(side='right', padx=(0, 12))
        
        self.records_tree, self.records_data = self._create_records_table(stats_card, 'browse')
        
        self.stats_content_created = True
        
        # 初始載入資料
        self.refresh_stats_content()

    def _create_records_table(self, parent, selectmode):
        """建立今日列印記錄表格，回傳 (Treeview, 對應記錄的字典)"""
        tree_frame = tk.Frame(parent, bg=COLORS['card_bg'])
        tree_frame.pack(fill='both', expand=True)
        columns = ('序號', '單號', '採檢管', '病歷號', '身分證字號', '姓名', '生日', '列印時間', '備註', '列印張數')
        tree = ttk.Treeview(tree_frame, columns=columns, show='headings', selectmode=selectmode)
        widths = (50, 120, 120, 80, 110, 80, 90, 150, 90, 70)
        for col, width in zip(columns, widths):
            tree.heading(col, text=col, anchor='w')
            tree.column(col, width=width, anchor='w')
        scrollbar = ttk.Scrollbar(tree_frame, orient='vertical', command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        tree.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        return tree, {}

    def refresh_stats_content(self):
        """重新載入今日統計與補列印頁面的記錄"""
        try:
            self.update_statistics()
            records = self.record_manager.get_today_records()
            print_records = [r for r in records if r.get('操作類型') == '列印']
            
            for tree, data in ((self.records_tree, self.records_data),):
                tree.delete(*tree.get_children())
                data.clear()
                if print_records:
                    for i, record in enumerate(print_records, 1):
                        values = (
                            i,
                            record.get('單號') or '',
                            record.get('採檢管') or '',
                            record.get('病歷號', '')[:10],
                            record.get('身分證字號', '')[:12],
                            record.get('姓名', '')[:8],
                            record.get('出生年月日', '')[:12],
                            record.get('時間戳記', '')[:19],
                            record.get('備註', '')[:10],
                            record.get('列印張數', '1')
                        )
                        item_id = tree.insert('', 'end', values=values)
                        data[item_id] = record
                else:
                    empty_id = tree.insert('', 'end', values=("—", "今日尚無列印記錄", "", "", "", "", "", "", "", ""))
                    data[empty_id] = None
            
            logger.info(f"統計頁面已更新，共 {len(records)} 筆記錄")
            
        except Exception as e:
            logger.error(f"重新載入統計內容失敗: {e}")
            self.status_text.set(f"載入統計資料失敗: {e}")

    def start_read_card(self):
        """開始讀取健保卡"""
        # 只在讀卡模式下執行（手工模式下按鈕已禁用）
        if self.mode_var.get() == "card":
            # 讀卡模式：執行讀卡
            self.status_text.set("健保卡讀取中，請稍候...")
            self.read_button.config(state=tk.DISABLED)
            # 讀卡期間不可列印（避免印到上一位病人的資料）
            self.current_patient_data = None
            self._update_print_button_state()
            logger.info("使用者點擊讀取健保卡按鈕")

            # 在單獨的執行緒中執行讀卡，避免 UI 阻塞
            # 背景執行緒不能操作畫面，結果先放進佇列，再由主執行緒更新
            results = queue.Queue()
            self.card_reader.read_patient_info(
                callback=lambda data: results.put((self._on_read_success, data)),
                error_callback=lambda error: results.put((self._on_read_error, error))
            )
            self._poll_read_result(results)

    def _poll_read_result(self, results):
        """在主執行緒等待讀卡結果"""
        try:
            handler, value = results.get_nowait()
        except queue.Empty:
            self.root.after(100, self._poll_read_result, results)
            return
        handler(value)

    def _on_read_success(self, raw_data):
        """讀卡成功回調"""
        try:
            # 處理原始資料
            processed_data = self.data_processor.process_raw_data(raw_data)
            # 使用複本：下方設定欄位時會觸發 _on_data_change 更新 current_patient_data
            self.current_patient_data = dict(processed_data)

            # 更新 UI 顯示
            self.patient_chart_no_var.set(processed_data.get("chart_no", ""))
            self.patient_id_var.set(processed_data["id"])
            self.patient_name_var.set(processed_data["name"])
            self.patient_dob_var.set(processed_data["dob"])
            self.patient_sex_var.set(processed_data.get("sex", ""))
            self.patient_note_var.set("")  # 讀卡後備註欄位清空，供使用者輸入
            
            # 讀卡成功後，將姓名、性別和生日欄位改為可編輯狀態（供核對和修改）
            self.name_entry.configure(state='normal')
            self.sex_entry.configure(state='normal')
            self.dob_entry.configure(state='normal')
            
            # 新病人：清空上一位病人的單號清單，避免印錯人
            self.clear_orders()
            
            # 設定狀態訊息
            self.status_text.set("讀取成功-請核對病人姓名與生日，並掃描檢驗單條碼")
            self.order_no_entry.focus_set()
            
            # 記錄讀取事件
            try:
                self.record_manager.log_operation(
                    processed_data, 
                    processed_data["read_time"], 
                    0, 
                    "讀取" + (" (離線模式)" if self.offline_mode else "")
                )
            except RecordManagerError as e:
                logger.warning(f"記錄讀取事件失敗: {e}")
            
            # 更新統計
            self.update_statistics()
            
            logger.info(f"讀取健保卡成功，病人: {mask_name(processed_data['name'])}")
            
        except DataProcessingError as e:
            self._on_read_error(e)
        except Exception as e:
            self._on_read_error(e)
        finally:
            # 只在讀卡模式下啟用讀取按鈕
            if self.mode_var.get() == "card":
                self.read_button.config(state=tk.NORMAL)

    def _show_debug_info_window(self, raw_data, processed_data):
        """
        顯示除錯訊息視窗（顯示回傳的原始資料和解析後的資料）
        此視窗用於除錯，之後如果程式正確會移除
        """
        try:
            # 建立新視窗
            debug_window = tk.Toplevel(self.root)
            debug_window.title("健保卡讀取除錯資訊")
            debug_window.geometry("700x600")
            debug_window.resizable(True, True)
            
            # 建立主框架
            main_frame = ttk.Frame(debug_window, padding="10")
            main_frame.pack(fill=tk.BOTH, expand=True)
            
            # 標題
            title_label = ttk.Label(main_frame, text="健保卡讀取回傳資訊", 
                                   font=(self.default_font, 12, "bold"))
            title_label.pack(pady=(0, 10))
            
            # 建立 Notebook（分頁）
            notebook = ttk.Notebook(main_frame)
            notebook.pack(fill=tk.BOTH, expand=True)
            
            # 分頁1：原始資料
            raw_frame = ttk.Frame(notebook, padding="10")
            notebook.add(raw_frame, text="原始資料")
            
            raw_text = tk.Text(raw_frame, wrap=tk.WORD, font=("Consolas", 10))
            raw_scrollbar = ttk.Scrollbar(raw_frame, orient=tk.VERTICAL, command=raw_text.yview)
            raw_text.configure(yscrollcommand=raw_scrollbar.set)
            
            # 顯示原始資料
            raw_info = "=== 原始回傳資料 ===\n\n"
            raw_info += f"完整資料字典:\n{raw_data}\n\n"
            
            # 如果有完整字串，顯示它
            if "CARD_WHOLE_STR" in raw_data:
                raw_info += f"完整健保卡字串:\n{raw_data['CARD_WHOLE_STR']}\n\n"
                raw_info += f"字串長度: {len(raw_data['CARD_WHOLE_STR'])} 字元\n\n"
                raw_info += f"字串（repr）:\n{repr(raw_data['CARD_WHOLE_STR'])}\n\n"
            
            # 顯示所有原始欄位
            raw_info += "=== 原始欄位 ===\n\n"
            for key, value in raw_data.items():
                raw_info += f"{key}: {value}\n"
            
            raw_text.insert(tk.END, raw_info)
            raw_text.config(state=tk.DISABLED)
            raw_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            raw_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            
            # 分頁2：解析後的資料
            parsed_frame = ttk.Frame(notebook, padding="10")
            notebook.add(parsed_frame, text="解析後的資料")
            
            parsed_text = tk.Text(parsed_frame, wrap=tk.WORD, font=("Consolas", 10))
            parsed_scrollbar = ttk.Scrollbar(parsed_frame, orient=tk.VERTICAL, command=parsed_text.yview)
            parsed_text.configure(yscrollcommand=parsed_scrollbar.set)
            
            # 顯示解析後的資料
            parsed_info = "=== 解析後的資料 ===\n\n"
            parsed_info += f"完整資料字典:\n{processed_data}\n\n"
            
            parsed_info += "=== 各欄位詳情 ===\n\n"
            parsed_info += f"身分證字號: {processed_data.get('id', 'N/A')}\n"
            parsed_info += f"姓名: {processed_data.get('name', 'N/A')}\n"
            parsed_info += f"出生日期: {processed_data.get('dob', 'N/A')}\n"
            parsed_info += f"性別: {processed_data.get('sex', 'N/A')}\n"
            parsed_info += f"健保卡號後四碼: {processed_data.get('card_no', 'N/A')}\n"
            parsed_info += f"讀取時間: {processed_data.get('read_time', 'N/A')}\n"
            
            parsed_text.insert(tk.END, parsed_info)
            parsed_text.config(state=tk.DISABLED)
            parsed_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            parsed_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            
            # 分頁3：資料對照
            compare_frame = ttk.Frame(notebook, padding="10")
            notebook.add(compare_frame, text="資料對照")
            
            compare_text = tk.Text(compare_frame, wrap=tk.WORD, font=("Consolas", 10))
            compare_scrollbar = ttk.Scrollbar(compare_frame, orient=tk.VERTICAL, command=compare_text.yview)
            compare_text.configure(yscrollcommand=compare_scrollbar.set)
            
            # 顯示資料對照
            compare_info = "=== 原始資料 → 解析後資料 ===\n\n"
            compare_info += f"原始卡號: {raw_data.get('CARD_NUMBER', 'N/A')} → 解析後: {processed_data.get('card_no', 'N/A')}\n"
            compare_info += f"原始姓名: {raw_data.get('FULL_NAME', 'N/A')} → 解析後: {processed_data.get('name', 'N/A')}\n"
            compare_info += f"原始身分證: {raw_data.get('ID_NUMBER', 'N/A')} → 解析後: {processed_data.get('id', 'N/A')}\n"
            compare_info += f"原始出生日期: {raw_data.get('BIRTH_DATE', 'N/A')} → 解析後: {processed_data.get('dob', 'N/A')}\n"
            compare_info += f"原始性別: {raw_data.get('SEX', 'N/A')} → 解析後: {processed_data.get('sex', 'N/A')}\n"
            
            compare_text.insert(tk.END, compare_info)
            compare_text.config(state=tk.DISABLED)
            compare_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            compare_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            
            # 關閉按鈕
            button_frame = ttk.Frame(main_frame)
            button_frame.pack(pady=(10, 0))
            
            close_button = ttk.Button(button_frame, text="關閉", command=debug_window.destroy)
            close_button.pack()
            
            logger.info("顯示除錯訊息視窗")
            
        except Exception as e:
            logger.error(f"顯示除錯訊息視窗失敗: {e}")
            # 如果除錯視窗建立失敗，不影響主程式運作
            pass
    
    def _on_read_error(self, error):
        """讀卡失敗回調"""
        error_msg = str(error)
        
        # 狀態列只顯示第一行，並截短以避免過長
        short_error = error_msg.split("\n")[0]
        if len(short_error) > 50:
            short_error = short_error[:47] + "..."
            
        # 在狀態列顯示簡短錯誤訊息
        self.status_text.set(f"讀取失敗: {short_error}")
        
        logger.error(f"讀取健保卡失敗: {error_msg}")
        
        # 確保按鈕狀態正確（只在讀卡模式下啟用讀取按鈕）
        if self.mode_var.get() == "card":
            self.read_button.config(state=tk.NORMAL)
        self.current_patient_data = None
        self._update_print_button_state()
        
        # 按鈕恢復後才顯示訊息，視窗沒被注意到時仍可重新讀卡
        messagebox.showerror("無法讀取健保卡", error_msg, parent=self.root)

    def _on_note_change(self, *args):
        """當備註欄位變更時，限制字數"""
        current_text = self.patient_note_var.get()
        if len(current_text) > 10:
            # 截斷到10字
            self.patient_note_var.set(current_text[:10])

    def _on_data_change(self, *args):
        """當手動輸入的資料變更時"""
        if self.mode_var.get() == "manual":
            # 檢查所有必填欄位是否都有值
            id_value = self.patient_id_var.get().strip()
            name_value = self.patient_name_var.get().strip()
            dob_value = self.patient_dob_var.get().strip()
            
            if id_value and name_value and dob_value:
                # 更新當前病人資料
                self.current_patient_data = {
                    "chart_no": self.patient_chart_no_var.get().strip(),
                    "id": id_value,
                    "name": name_value,
                    "sex": self.patient_sex_var.get().strip(),
                    "dob": dob_value,
                    "note": self.patient_note_var.get().strip(),
                    "read_time": datetime.datetime.now().strftime("%Y/%m/%d %H:%M:%S")
                }
            else:
                self.current_patient_data = None
            self._update_print_button_state()
        else:
            # 讀卡模式下，當資料變更時也要更新 current_patient_data
            if self.current_patient_data:
                self.current_patient_data["chart_no"] = self.patient_chart_no_var.get().strip()
                self.current_patient_data["sex"] = self.patient_sex_var.get().strip()
                self.current_patient_data["note"] = self.patient_note_var.get().strip()

    def print_labels(self):
        """列印清單中所有單號的標籤（每筆依其張數列印）"""
        self._close_order_editor()
        
        # 驗證病人資料
        if not self.current_patient_data:
            messagebox.showwarning("列印錯誤", "請先讀取健保卡資料")
            return
        
        if not self._check_printer_selected():
            return
        
        orders = self._get_orders()
        direct_print = not orders
        if direct_print:
            # 清單是空的：直接依輸入列列印（單號、採檢管都可空白，只印病人基本資料）
            row = self._read_input_row()
            if row is None:
                return
            order_no, tube, copies = row
            orders = [{"item_id": None, "order_no": order_no, "tube": tube, "copies": copies}]

        # 準備列印資料，包含當前的備註和病歷號內容
        patient_print_data = self.current_patient_data.copy()
        patient_print_data["note"] = self.patient_note_var.get().strip()
        patient_print_data["chart_no"] = self.patient_chart_no_var.get().strip()
        patient_print_data["sex"] = self.patient_sex_var.get().strip()

        # 取得選擇的標籤機模式
        printer_mode = self.printer_mode_var.get()
        mode_text = 'ZPL' if printer_mode == 'zpl' else 'PDF'
        total_labels = sum(o["copies"] for o in orders)

        self.print_button.config(state=tk.DISABLED)
        self.read_button.config(state=tk.DISABLED)
        logger.info(f"使用者點擊列印全部標籤，共 {len(orders)} 筆單號、{total_labels} 張，模式: {printer_mode}")
        
        printed_orders = 0
        printed_labels = 0
        failed = None
        
        try:
            for order in orders:
                order_label = order['order_no'] or "（無單號）"
                self.status_text.set(f"標籤列印中... {order_label}（{printed_orders + 1}/{len(orders)}，{mode_text}模式）")
                self.root.update_idletasks()
                
                print_data = patient_print_data.copy()
                print_data["order_no"] = order["order_no"]
                print_data["tube"] = "" if order["tube"] == NO_TUBE else order["tube"]
                
                sent = order["copies"]
                try:
                    self.print_manager.print_labels(print_data, order["copies"], printer_mode)
                except Exception as e:
                    failed = (order_label, str(e))
                    sent = getattr(e, 'sent', 0)
                    logger.error(f"列印 {order_label} 失敗: {e}")
                
                # 已送出的從清單移除；失敗的留著，張數改成還沒印的數量，可再按一次列印
                remaining = order["copies"] - sent
                if order["item_id"] is not None:
                    if remaining:
                        self.order_tree.item(order["item_id"], values=(order["order_no"], order["tube"], remaining))
                    else:
                        self.order_tree.delete(order["item_id"])
                elif remaining:
                    self.copies_var.set(remaining)
                else:
                    self._reset_input_row()
                printed_labels += sent
                
                # 記錄列印事件（每筆單號一筆記錄），只記實際送出的張數
                if sent:
                    print_time = datetime.datetime.now().strftime("%Y/%m/%d %H:%M:%S")
                    try:
                        self.record_manager.log_operation(print_data, print_time, sent, "列印")
                    except RecordManagerError as e:
                        logger.warning(f"記錄列印事件失敗: {e}")
                
                # 印表機有問題時後面的單號也印不出來，先停下來
                if failed:
                    break
                printed_orders += 1
            
            self.update_statistics()
            
            if not failed:
                self.status_text.set(f"已送出 {printed_labels} 張到「{self.printer_var.get()}」，請確認標籤有印出來")
                logger.info(f"列印資料已送出，病人: {mask_name(patient_print_data.get('name'))}，"
                            f"共 {printed_orders} 筆單號、{printed_labels} 張")
            else:
                order_label, error_msg = failed
                self.status_text.set(f"列印失敗，已送出 {printed_labels} 張，還有 {total_labels - printed_labels} 張沒印")
                messagebox.showerror(
                    "列印失敗",
                    f"{order_label}：{error_msg}\n\n"
                    f"已送出 {printed_labels} 張，還有 {total_labels - printed_labels} 張沒印"
                    f"（{'輸入的內容仍保留' if direct_print else '沒印的單號仍留在清單中'}）。\n"
                    "處理好印表機後，再按一次「列印標籤」。"
                )
                
        finally:
            self._on_orders_changed()
            # 只在讀卡模式下啟用讀取按鈕
            if self.mode_var.get() == "card":
                self.read_button.config(state=tk.NORMAL)

    def _ask_reprint_count(self, print_data, default_count):
        """跳出對話框詢問補印張數，按「列印」回傳張數，按取消回傳 None"""
        f = self.default_font
        bg = COLORS['card_bg']
        dialog = tk.Toplevel(self.root)
        dialog.title("補列印")
        dialog.configure(bg=bg)
        dialog.resizable(False, False)
        dialog.transient(self.root)
        
        body = tk.Frame(dialog, bg=bg, padx=24, pady=20)
        body.pack(fill='both', expand=True)
        
        # 病人與單號，方便核對
        tk.Label(body, text=f"{print_data['name']}　{print_data['chart_no']}", bg=bg, fg=COLORS['text'],
                 font=(f, 14, 'bold'), anchor='w').pack(fill='x')
        detail = print_data['order_no'] or "（無單號）"
        if print_data['tube']:
            detail += f"　{print_data['tube']}"
        tk.Label(body, text=detail, bg=bg, fg=COLORS['muted'], font=(f, 11), anchor='w').pack(fill='x', pady=(2, 14))
        
        row = tk.Frame(body, bg=bg)
        row.pack(fill='x')
        tk.Label(row, text="要列印幾張？", bg=bg, fg=COLORS['text'], font=(f, 12)).pack(side='left')
        count_var = tk.StringVar(value=str(default_count))
        spin = ttk.Spinbox(row, from_=1, to=self.max_copies, width=4, textvariable=count_var, font=(f, 12))
        spin.pack(side='left', padx=(8, 6))
        tk.Label(row, text=f"張（1～{self.max_copies}）", bg=bg, fg=COLORS['muted'], font=(f, 10)).pack(side='left')
        
        result = {'count': None}
        
        def on_ok(event=None):
            count = self._parse_copies(count_var.get())
            if count is None:
                messagebox.showwarning("張數錯誤", f"請輸入 1 到 {self.max_copies} 之間的數字", parent=dialog)
                return
            result['count'] = count
            dialog.destroy()
        
        buttons = tk.Frame(body, bg=bg)
        buttons.pack(fill='x', pady=(20, 0))
        ok_button = ttk.Button(buttons, text=f"{PRINT_ICON}列印", command=on_ok, width=8)
        ok_button.configure(style=self.print_button.cget('style'))  # 和「列印標籤」同樣的深色主要按鈕
        ok_button.pack(side='right')
        cancel_button = ttk.Button(buttons, text="取消", command=dialog.destroy, width=8)
        if self.root.tk.call('ttk::style', 'layout', theme.BUTTON_STYLE):  # 和其他按鈕同樣的淺灰立體樣式
            cancel_button.configure(style=theme.BUTTON_STYLE)
        cancel_button.pack(side='right', padx=(0, 10))
        
        dialog.bind('<Return>', on_ok)
        dialog.bind('<Escape>', lambda event: dialog.destroy())
        
        # 置中於主視窗
        dialog.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dialog.winfo_reqwidth()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dialog.winfo_reqheight()) // 3
        dialog.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        
        dialog.grab_set()
        spin.focus_set()
        spin.selection_range(0, 'end')
        self.root.wait_window(dialog)
        return result['count']

    def reprint_selected_labels(self):
        """補列印選中的記錄"""
        try:
            if not self.records_tree:
                messagebox.showwarning("補列印", "尚未載入列印記錄")
                return
            
            selected_items = self.records_tree.selection()
            if not selected_items:
                messagebox.showwarning("補列印", "請先選擇要補列印的記錄")
                return
            
            record = self.records_data.get(selected_items[0])
            if not record or not self._check_printer_selected():
                return
            
            print_data = {
                "chart_no": record.get('病歷號', '').strip(),
                "id": record.get('身分證字號', '').strip(),
                "name": record.get('姓名', '').strip(),
                "dob": record.get('出生年月日', '').strip(),
                "note": record.get('備註', '').strip(),
                "card_no": record.get('健保卡號', '').strip(),
                "sex": (record.get('性別') or '').strip(),
                "order_no": (record.get('單號') or '').strip(),
                "tube": (record.get('採檢管') or '').strip(),
                "read_time": record.get('時間戳記', '')
            }
            
            # 詢問要補印幾張（預設帶入原本的張數）
            original_count = self._parse_copies(record.get('列印張數', '1')) or 1
            print_count = self._ask_reprint_count(print_data, original_count)
            if not print_count:
                return  # 按取消就不印
            
            printer_mode = self.printer_mode_var.get()
            sent = print_count
            error = None
            try:
                self.print_manager.print_labels(print_data, print_count, printer_mode)
            except PrintManagerError as e:
                logger.error(f"補列印失敗: {mask_name(print_data.get('name'))} - {e}")
                sent, error = e.sent, e
            
            if sent:
                print_time = datetime.datetime.now().strftime("%Y/%m/%d %H:%M:%S")
                try:
                    self.record_manager.log_operation(print_data, print_time, sent, "補列印")
                except RecordManagerError as e:
                    logger.warning(f"記錄補列印事件失敗: {e}")
            if error:
                self.status_text.set(f"補列印失敗，已送出 {sent} 張，還有 {print_count - sent} 張沒印")
                messagebox.showerror("補列印失敗", f"{error}\n\n已送出 {sent} 張，還有 {print_count - sent} 張沒印。")
            else:
                self.status_text.set(f"已送出 {sent} 張到「{self.printer_var.get()}」，請確認標籤有印出來")
            
            self.update_statistics()
            self.refresh_stats_content()
            
        except Exception as e:
            logger.error(f"補列印功能執行失敗: {e}")
            messagebox.showerror("補列印錯誤", f"補列印功能執行失敗:\n{e}")
    
    def on_mode_change(self):
        """處理模式切換"""
        mode = self.mode_var.get()
        if mode == "card":
            self.status_text.set("請插入健保卡並點擊讀取")
            self.read_button.configure(text="讀取健保卡", state=tk.NORMAL)
            # 轉換到讀卡模式：禁用輸入框
            self._set_entry_state('readonly')
        else:
            self.status_text.set("請直接在下方輸入病人資料")
            # 手工模式：按鈕保持原文字但變成灰色且無法按壓
            self.read_button.configure(text="讀取健保卡", state=tk.DISABLED)
            # 轉換到手工模式：啟用輸入框
            self._set_entry_state('normal')
        
        # 直接清除當前資料，不詢問
        self._clear_data_without_confirm()
        logger.info(f"切換至{'讀卡' if mode == 'card' else '手工'}模式")

    def _set_entry_state(self, state):
        """設定所有輸入框的狀態"""
        # 病歷號在所有模式下都可以編輯
        self.chart_no_entry.configure(state='normal')
        # 身分證字號：讀卡模式唯讀，手工模式可編輯
        self.id_entry.configure(state=state)
        # 姓名、性別和生日：讀卡模式初始唯讀，讀取後可編輯；手工模式可編輯
        self.name_entry.configure(state=state)
        self.sex_entry.configure(state=state)
        self.dob_entry.configure(state=state)
        # 備註欄位在兩種模式下都可以輸入
        self.note_entry.configure(state='normal')

    def _clear_data_without_confirm(self):
        """直接清除病人資料，不顯示確認對話框"""
        self.current_patient_data = None
        self.patient_chart_no_var.set("")
        self.patient_id_var.set("")
        self.patient_name_var.set("")
        self.patient_dob_var.set("")
        self.patient_sex_var.set("")
        self.patient_note_var.set("")
        self.clear_orders()
        logger.info("清除病人資料")

    def clear_data(self):
        """清除病人資料（帶確認對話框）"""
        if messagebox.askyesno("確認清除", "確定要清除目前的病人資料與單號清單嗎？"):
            self._clear_data_without_confirm()
            # 如果是手工模式，清除後聚焦到身分證字號欄位
            if self.mode_var.get() == "manual":
                self.id_entry.focus()

    def show_statistics(self, auto_export=False):
        """顯示今日統計，並提供匯出 CSV 功能
        
        參數:
            auto_export: 是否自動開啟匯出對話框
        """
        try:
            stats = self.record_manager.get_statistics()
            records = self.record_manager.get_today_records()
            
            stats_msg = f"""今日統計資訊:
            
讀取次數: {stats['total_reads']} 次
列印次數: {stats['total_prints']} 次  
列印標籤: {stats['total_labels']} 張
總記錄數: {stats['total_records']} 筆

最近 5 筆記錄:"""
            
            # 顯示最近 5 筆記錄
            recent_records = records[-5:] if len(records) > 5 else records
            for i, record in enumerate(reversed(recent_records), 1):
                stats_msg += f"\n{i}. {record.get('時間戳記', '')} - {record.get('姓名', '')} - {record.get('操作類型', '')}"
            
            def export_csv():
                try:
                    from tkinter import filedialog
                    import csv
                    
                    # 取得當前日期作為預設檔名
                    today_str = datetime.datetime.now().strftime("%Y%m%d")
                    default_filename = f"健保卡標籤統計_{today_str}.csv"
                    
                    # 詢問儲存位置
                    file_path = filedialog.asksaveasfilename(
                        initialfile=default_filename,
                        defaultextension=".csv",
                        filetypes=[("CSV 檔案", "*.csv"), ("所有檔案", "*.*")]
                    )
                    
                    if not file_path:
                        return False  # 使用者取消
                    
                    # 寫入 CSV 檔案
                    with open(file_path, 'w', newline='', encoding='utf-8-sig') as f:
                        writer = csv.writer(f)
                        
                        # 寫入標題列
                        if records and len(records) > 0:
                            writer.writerow(records[0].keys())
                            
                            # 寫入資料列
                            for record in records:
                                writer.writerow(record.values())
                        
                        # 寫入統計資訊
                        writer.writerow([])
                        writer.writerow(["統計資訊"])
                        writer.writerow(["讀取次數", stats['total_reads']])
                        writer.writerow(["列印次數", stats['total_prints']])
                        writer.writerow(["列印標籤", stats['total_labels']])
                        writer.writerow(["總記錄數", stats['total_records']])
                    
                    messagebox.showinfo("匯出成功", f"已成功匯出統計資料至:\n{file_path}")
                    logger.info(f"使用者匯出統計資料: {file_path}")
                    return True
                    
                except Exception as e:
                    messagebox.showerror("匯出錯誤", f"匯出 CSV 檔案失敗:\n{e}")
                    logger.error(f"匯出 CSV 檔案失敗: {e}")
                    return False
            
            # 如果是自動匯出模式，直接開啟匯出對話框
            if auto_export:
                export_csv()
                return
            
            # 創建統計視窗
            stats_window = tk.Toplevel(self.root)
            stats_window.title("今日統計")
            stats_window.geometry("600x500")  # 增加視窗大小
            stats_window.resizable(True, True)
            stats_window.minsize(600, 500)    # 設定最小大小
            stats_window.transient(self.root)
            stats_window.grab_set()
            
            # 置中顯示
            stats_window.update_idletasks()
            x = (stats_window.winfo_screenwidth() // 2) - (600 // 2)
            y = (stats_window.winfo_screenheight() // 2) - (500 // 2)
            stats_window.geometry(f"600x500+{x}+{y}")
            
            # 主要框架
            main_frame = ttk.Frame(stats_window, padding=20)
            main_frame.pack(fill='both', expand=True)
            
            # 標題
            title_label = ttk.Label(main_frame, text="今日統計資訊", font=(self.default_font, 14, "bold"))
            title_label.pack(pady=(0, 20))
            
            # 統計資訊
            stats_frame = ttk.Frame(main_frame)
            stats_frame.pack(fill='both', expand=True)
            
            stats_text = tk.Text(stats_frame, wrap='word', height=15, width=50, font=(self.default_font, 10))
            stats_text.insert('1.0', stats_msg)
            stats_text.config(state='disabled')  # 設為唯讀
            
            scrollbar = ttk.Scrollbar(stats_frame, orient='vertical', command=stats_text.yview)
            stats_text.configure(yscrollcommand=scrollbar.set)
            
            stats_text.pack(side='left', fill='both', expand=True)
            scrollbar.pack(side='right', fill='y')
            
            # 按鈕框架 - 使用更好的布局
            button_frame = ttk.Frame(main_frame)
            button_frame.pack(fill='x', pady=20)
            
            # 確保按鈕框架置中
            button_frame.columnconfigure(0, weight=1)
            button_frame.columnconfigure(1, weight=1)
            button_frame.columnconfigure(2, weight=1)
            
            def close_window():
                stats_window.destroy()
            
            # 建立按鈕容器 (置中顯示)
            inner_button_frame = ttk.Frame(button_frame)
            inner_button_frame.grid(row=0, column=1, sticky="nsew")
            
            # 匯出按鈕 - 使用更大的按鈕
            export_button = ttk.Button(
                inner_button_frame, 
                text="匯出 CSV", 
                command=export_csv, 
                width=20,  # 增加寬度
                padding=(10, 5)  # 增加內邊距
            )
            export_button.pack(side='left', padx=20, pady=10)
            
            # 關閉按鈕 - 使用更大的按鈕
            close_button = ttk.Button(
                inner_button_frame, 
                text="關閉", 
                command=close_window, 
                width=20,  # 增加寬度
                padding=(10, 5)  # 增加內邊距
            )
            close_button.pack(side='left', padx=20, pady=10)
            
        except Exception as e:
            messagebox.showerror("統計錯誤", f"取得統計資訊失敗:\n{e}")

    def update_statistics(self):
        """更新統計顯示"""
        try:
            stats = self.record_manager.get_statistics()
            stats_text = f"今日: 讀取 {stats['total_reads']} 次 | 列印 {stats['total_prints']} 次 | 共 {stats['total_labels']} 張標籤"
            self.stats_text.set(stats_text)
            for key, var in getattr(self, 'stat_vars', {}).items():
                var.set(str(stats[key]))
        except Exception as e:
            self.stats_text.set("統計資訊載入失敗")
            logger.warning(f"更新統計失敗: {e}")

    def export_today_complete_data(self):
        """匯出今日完整資料為 CSV 檔案"""
        try:
            from tkinter import filedialog
            import csv
            import datetime
            
            # 取得今日記錄
            records = self.record_manager.get_today_records()
            
            if not records:
                messagebox.showinfo("匯出資料", "今日尚無記錄可匯出")
                return
            
            # 取得當前日期作為預設檔名
            today_str = datetime.datetime.now().strftime("%Y%m%d")
            default_filename = f"健保卡標籤完整資料_{today_str}.csv"
            
            # 詢問儲存位置
            file_path = filedialog.asksaveasfilename(
                initialfile=default_filename,
                defaultextension=".csv",
                filetypes=[("CSV 檔案", "*.csv"), ("所有檔案", "*.*")]
            )
            
            if not file_path:
                return  # 使用者取消
            
            # 寫入 CSV 檔案
            with open(file_path, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                
                # 寫入標題列
                headers = ["病歷號", "身分證字號", "姓名", "性別", "生日", "單號", "採檢管", "列印時間", "備註", "健保卡號", "操作類型", "列印張數"]
                writer.writerow(headers)
                
                # 寫入資料列
                for record in records:
                    row = [
                        record.get('病歷號', ''),
                        record.get('身分證字號', ''),
                        record.get('姓名', ''),
                        record.get('性別') or '',
                        record.get('出生年月日', ''),
                        record.get('單號') or '',
                        record.get('採檢管') or '',
                        record.get('時間戳記', ''),
                        record.get('備註', ''),
                        record.get('健保卡號', ''),
                        record.get('操作類型', ''),
                        record.get('列印張數', '')
                    ]
                    writer.writerow(row)
            
            messagebox.showinfo("匯出成功", f"已成功匯出 {len(records)} 筆記錄至:\n{file_path}")
            logger.info(f"使用者匯出完整資料: {file_path}, 共 {len(records)} 筆記錄")
            
        except Exception as e:
            messagebox.showerror("匯出錯誤", f"匯出 CSV 檔案失敗:\n{e}")
            logger.error(f"匯出完整資料失敗: {e}")





    def show_card_reader_settings(self):
        """顯示健保卡讀卡機設定對話框"""
        settings_window = tk.Toplevel(self.root)
        settings_window.title("健保卡讀卡機設定")
        settings_window.geometry("650x650")  # 大幅增加視窗大小
        settings_window.resizable(True, True)  # 允許調整大小
        settings_window.minsize(650, 650)  # 設定最小大小
        settings_window.transient(self.root)
        settings_window.grab_set()
        
        # 置中顯示
        settings_window.update_idletasks()
        x = (settings_window.winfo_screenwidth() // 2) - (650 // 2)
        y = (settings_window.winfo_screenheight() // 2) - (650 // 2)
        settings_window.geometry(f"650x650+{x}+{y}")
        
        # 設定視窗圖示 (如果有的話)
        try:
            settings_window.iconbitmap(self.root.iconbitmap())
        except:
            pass
        
        # 建立可捲動的畫布和框架
        canvas = tk.Canvas(settings_window)
        scrollbar = ttk.Scrollbar(settings_window, orient="vertical", command=canvas.yview)
        
        # 主要內容框架
        main_frame = ttk.Frame(canvas, padding=20)
        
        # 設定捲動區域
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        scrollbar.pack(side="right", fill="y")
        
        # 將框架加入到畫布
        canvas_frame = canvas.create_window((0, 0), window=main_frame, anchor="nw")
        
        # 調整畫布大小
        def configure_canvas(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfig(canvas_frame, width=event.width)
        
        canvas.bind("<Configure>", configure_canvas)
        main_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        
        # 標題
        title_label = ttk.Label(main_frame, text="健保卡讀卡機設定", font=(self.default_font, 14, "bold"))
        title_label.pack(pady=(0, 20))
        
        # 讀取配置檔案
        import configparser
        config = configparser.ConfigParser()
        config.read('config.ini', encoding='utf-8')
        
        # 主要設定區域 - 使用 Grid 佈局以提高可讀性
        settings_notebook = ttk.Notebook(main_frame)
        settings_notebook.pack(fill='both', expand=True, pady=10)
        
        # === DLL 設定頁面 ===
        dll_page = ttk.Frame(settings_notebook, padding=15)
        settings_notebook.add(dll_page, text="DLL 設定")
        
        # DLL 路徑設定
        dll_frame = ttk.LabelFrame(dll_page, text="讀卡機 DLL 路徑", padding=15)
        dll_frame.pack(fill='x', pady=10, padx=5, ipady=10)
        
        dll_path_var = tk.StringVar(value=config.get('健保卡設定', 'dll_path', fallback=''))
        
        # 使用 Grid 佈局
        ttk.Label(dll_frame, text="DLL 檔案路徑:", font=(self.default_font, 10)).grid(row=0, column=0, sticky='w', pady=5)
        dll_path_entry = ttk.Entry(dll_frame, textvariable=dll_path_var, width=60)  # 增加寬度
        dll_path_entry.grid(row=0, column=1, sticky='ew', pady=5, padx=5)
        
        # 瀏覽按鈕
        def browse_dll():
            from tkinter import filedialog
            dll_file = filedialog.askopenfilename(
                title="選擇健保卡讀卡機 DLL 檔案",
                filetypes=[("DLL 檔案", "*.dll"), ("所有檔案", "*.*")]
            )
            if dll_file:
                dll_path_var.set(dll_file)
        
        browse_button = ttk.Button(dll_frame, text="瀏覽檔案...", command=browse_dll, width=15)
        browse_button.grid(row=0, column=2, padx=5, pady=5)
        
        # 常見路徑提示
        path_hint_label = ttk.Label(
            dll_frame, 
            text="常見路徑: C:\\Program Files\\NHI\\NHICardReader.dll 或 C:\\Windows\\System32\\NHICardReader.dll",
            foreground="gray"
        )
        path_hint_label.grid(row=1, column=0, columnspan=3, sticky='w', pady=5)
        
        # 讀卡機類型設定
        type_frame = ttk.LabelFrame(dll_page, text="讀卡機控制軟體類型", padding=15)
        type_frame.pack(fill='x', pady=10, padx=5, ipady=5)
        
        reader_type_var = tk.StringVar(value=config.get('健保卡設定', 'reader_type', fallback='dll'))
        
        # 使用水平排列的單選按鈕
        type_inner_frame = ttk.Frame(type_frame)
        type_inner_frame.pack(fill='x', pady=5)
        
        ttk.Radiobutton(
            type_inner_frame, text="DLL 函式庫", value="dll", 
            variable=reader_type_var, padding=5
        ).pack(side='left', padx=20)
        
        ttk.Radiobutton(
            type_inner_frame, text="COM 元件", value="com", 
            variable=reader_type_var, padding=5
        ).pack(side='left', padx=20)
        
        ttk.Radiobutton(
            type_inner_frame, text="API 介面", value="api", 
            variable=reader_type_var, padding=5
        ).pack(side='left', padx=20)
        
        # 說明標籤
        ttk.Label(
            type_frame, 
            text="請選擇與健保署提供的讀卡機控制軟體相符的類型",
            foreground="gray"
        ).pack(pady=5)
        
        # === 進階設定頁面 ===
        advanced_page = ttk.Frame(settings_notebook, padding=15)
        settings_notebook.add(advanced_page, text="進階設定")
        
        # 其他設定
        other_frame = ttk.LabelFrame(advanced_page, text="讀卡參數設定", padding=15)
        other_frame.pack(fill='x', pady=10, padx=5)
        
        retry_var = tk.StringVar(value=config.get('健保卡設定', 'retry_count', fallback='3'))
        timeout_var = tk.StringVar(value=config.get('健保卡設定', 'read_timeout', fallback='30'))
        sound_var = tk.BooleanVar(value=config.get('健保卡設定', 'enable_sound', fallback='false').lower() == 'true')
        
        # 使用 Grid 佈局
        param_frame = ttk.Frame(other_frame)
        param_frame.pack(fill='x', pady=10)
        
        # 重試次數
        ttk.Label(param_frame, text="讀卡失敗重試次數:", width=20).grid(row=0, column=0, sticky='w', pady=8)
        retry_entry = ttk.Entry(param_frame, textvariable=retry_var, width=8)
        retry_entry.grid(row=0, column=1, sticky='w', pady=8, padx=5)
        ttk.Label(param_frame, text="次  (建議值: 1-5)", foreground="gray").grid(row=0, column=2, sticky='w', pady=8)
        
        # 逾時時間
        ttk.Label(param_frame, text="讀卡逾時時間:", width=20).grid(row=1, column=0, sticky='w', pady=8)
        timeout_entry = ttk.Entry(param_frame, textvariable=timeout_var, width=8)
        timeout_entry.grid(row=1, column=1, sticky='w', pady=8, padx=5)
        ttk.Label(param_frame, text="秒  (建議值: 10-60)", foreground="gray").grid(row=1, column=2, sticky='w', pady=8)
        
        # 音效設定
        sound_frame = ttk.Frame(other_frame)
        sound_frame.pack(fill='x', pady=5)
        
        sound_check = ttk.Checkbutton(
            sound_frame, text="啟用讀卡音效提示", 
            variable=sound_var, padding=5
        )
        sound_check.pack(anchor='w', pady=5)
        
        # 狀態顯示
        status_frame = ttk.LabelFrame(main_frame, text="讀卡機狀態", padding=15)
        status_frame.pack(fill='x', pady=15, padx=5)
        
        status_text = tk.StringVar()
        if self.dll_enabled:
            status_text.set(f"讀卡機狀態: 已連接 (使用 DLL: {self.dll_path or '預設路徑'})")
        else:
            status_text.set("讀卡機狀態: 未連接")
            
        status_label = ttk.Label(
            status_frame, 
            textvariable=status_text, 
            foreground="blue",
            font=(self.default_font, 10)
        )
        status_label.pack(pady=5)
        
        # 測試按鈕區域
        test_frame = ttk.LabelFrame(main_frame, text="DLL 連線測試", padding=15)
        test_frame.pack(fill='x', pady=10, padx=5)
        
        # 測試說明
        ttk.Label(
            test_frame, 
            text="點擊下方按鈕測試 DLL 連線是否正常。請先設定 DLL 路徑再進行測試。",
            wraplength=600
        ).pack(pady=5)
        
        def test_dll():
            dll_path = dll_path_var.get().strip()
            
            if not dll_path:
                messagebox.showinfo("測試", "請先指定 DLL 路徑")
                return
                
            if not os.path.exists(dll_path):
                messagebox.showerror("測試失敗", f"找不到 DLL 檔案: {dll_path}")
                return
                
            try:
                # 嘗試載入 DLL
                from .nhi_card_dll import NHICardDLL, NHICardDLLError
                try:
                    nhi_dll = NHICardDLL(dll_path)
                    status_text.set(f"讀卡機狀態: 已連接 (DLL 載入成功: {dll_path})")
                    messagebox.showinfo("測試成功", f"成功載入 DLL: {dll_path}")
                except NHICardDLLError as e:
                    status_text.set(f"讀卡機狀態: 未連接 (DLL 載入失敗)")
                    messagebox.showerror("測試失敗", f"DLL 載入失敗: {e}")
            except Exception as e:
                messagebox.showerror("測試錯誤", f"測試過程中發生錯誤: {e}")
        
        # 測試按鈕置中顯示
        test_button_frame = ttk.Frame(test_frame)
        test_button_frame.pack(pady=10)
        
        test_button = ttk.Button(
            test_button_frame, 
            text="測試 DLL 連線", 
            command=test_dll,
            width=20
        )
        test_button.pack(pady=5)
        
        # 分隔線
        separator = ttk.Separator(main_frame, orient='horizontal')
        separator.pack(fill='x', pady=15)
        
        # 操作按鈕區域 - 使用明顯的樣式和位置
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill='x', pady=10)
        
        # 提示標籤 - 使用明顯的顏色和字體
        hint_label = ttk.Label(
            button_frame, 
            text="完成設定後，請點擊「儲存設定」按鈕",
            foreground="blue",
            font=(self.default_font, 11, "bold")
        )
        hint_label.pack(pady=10)
        
        # 按鈕容器 - 確保按鈕居中顯示
        button_inner_frame = ttk.Frame(button_frame)
        button_inner_frame.pack(anchor='center', pady=5)
        
        def save_settings():
            try:
                # 驗證設定
                try:
                    retry_count = int(retry_var.get())
                    if retry_count < 0 or retry_count > 10:
                        messagebox.showerror("設定錯誤", "重試次數必須在 0-10 之間")
                        return
                except ValueError:
                    messagebox.showerror("設定錯誤", "重試次數必須是數字")
                    return
                    
                try:
                    timeout = int(timeout_var.get())
                    if timeout < 5 or timeout > 120:
                        messagebox.showerror("設定錯誤", "逾時時間必須在 5-120 秒之間")
                        return
                except ValueError:
                    messagebox.showerror("設定錯誤", "逾時時間必須是數字")
                    return
                
                # 更新配置檔案
                config.set('健保卡設定', 'dll_path', dll_path_var.get())
                config.set('健保卡設定', 'reader_type', reader_type_var.get())
                config.set('健保卡設定', 'retry_count', retry_var.get())
                config.set('健保卡設定', 'read_timeout', timeout_var.get())
                config.set('健保卡設定', 'enable_sound', str(sound_var.get()).lower())
                
                with open('config.ini', 'w', encoding='utf-8') as f:
                    config.write(f)
                
                messagebox.showinfo("設定儲存", "健保卡讀卡機設定已儲存！\n重新啟動程式後生效。")
                settings_window.destroy()
                
            except Exception as e:
                messagebox.showerror("儲存錯誤", f"儲存設定時發生錯誤: {e}")
        
        def cancel_settings():
            settings_window.destroy()
        
        # 使用更大、更明顯的按鈕
        button_style = {'font': (self.default_font, 11), 'width': 20, 'padding': 8}
        
        save_button = ttk.Button(
            button_inner_frame, 
            text="儲存設定", 
            command=save_settings,
            style='primary.TButton',  # 嘗試使用主題樣式
            width=20
        )
        save_button.pack(side='left', padx=30, pady=10)
        
        cancel_button = ttk.Button(
            button_inner_frame, 
            text="取消", 
            command=cancel_settings,
            width=20
        )
        cancel_button.pack(side='left', padx=30, pady=10)



    def show_manual_input_dialog(self):
        """顯示手動輸入病人資料對話框"""
        dialog = tk.Toplevel(self.root)
        dialog.title("手動輸入病人資料")
        dialog.geometry("500x400")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        
        # 置中顯示
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() // 2) - (500 // 2)
        y = (dialog.winfo_screenheight() // 2) - (400 // 2)
        dialog.geometry(f"500x400+{x}+{y}")
        
        # 主要框架
        main_frame = ttk.Frame(dialog, padding=20)
        main_frame.pack(fill='both', expand=True)
        
        # 標題
        title_label = ttk.Label(main_frame, text="手動輸入病人資料", 
                               font=(self.default_font, 14, "bold"))
        title_label.pack(pady=(0, 20))
        
        # 警告標籤
        warning_label = ttk.Label(main_frame, 
                                 text="⚠️ 請仔細核對病人身分，確保資料正確無誤！",
                                 foreground="red", font=(self.default_font, 10, "bold"))
        warning_label.pack(pady=(0, 15))
        
        # 輸入欄位
        input_frame = ttk.Frame(main_frame)
        input_frame.pack(fill='x', pady=10)
        
        # 病歷號
        ttk.Label(input_frame, text="病歷號:", width=12, anchor='w').grid(row=0, column=0, sticky='w', pady=5)
        chart_no_var = tk.StringVar()
        chart_no_entry = ttk.Entry(input_frame, textvariable=chart_no_var, width=20)
        chart_no_entry.grid(row=0, column=1, sticky='ew', pady=5, padx=5)
        
        # 身分證字號
        ttk.Label(input_frame, text="身分證字號:", width=12, anchor='w').grid(row=1, column=0, sticky='w', pady=5)
        id_var = tk.StringVar()
        id_entry = ttk.Entry(input_frame, textvariable=id_var, width=20)
        id_entry.grid(row=1, column=1, sticky='ew', pady=5, padx=5)
        
        # 姓名
        ttk.Label(input_frame, text="姓名:", width=12, anchor='w').grid(row=2, column=0, sticky='w', pady=5)
        name_var = tk.StringVar()
        name_entry = ttk.Entry(input_frame, textvariable=name_var, width=20)
        name_entry.grid(row=2, column=1, sticky='ew', pady=5, padx=5)
        
        # 生日
        ttk.Label(input_frame, text="生日:", width=12, anchor='w').grid(row=3, column=0, sticky='w', pady=5)
        dob_var = tk.StringVar()
        dob_entry = ttk.Entry(input_frame, textvariable=dob_var, width=20)
        dob_entry.grid(row=3, column=1, sticky='ew', pady=5, padx=5)
        ttk.Label(input_frame, text="(民國年YYY/MM/DD)", foreground="gray").grid(row=3, column=2, sticky='w', pady=5, padx=5)
        
        # 設定欄位權重
        input_frame.columnconfigure(1, weight=1)
        
        # 按鈕框架
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill='x', pady=20)
        
        def confirm_input():
            # 驗證輸入
            if not id_var.get().strip():
                messagebox.showerror("輸入錯誤", "請輸入身分證字號")
                return
            if not name_var.get().strip():
                messagebox.showerror("輸入錯誤", "請輸入姓名")
                return
            if not dob_var.get().strip():
                messagebox.showerror("輸入錯誤", "請輸入生日")
                return
            
            # 建立病人資料
            from .data_processor import DataProcessor
            import datetime
            
            raw_data = {
                "ID_NUMBER": id_var.get().strip(),
                "FULL_NAME": name_var.get().strip(),
                "BIRTH_DATE": dob_var.get().strip(),
                "SEX": ""  # 移除性別欄位
            }
            
            try:
                # 處理資料
                processor = DataProcessor()
                processed_data = processor.process_raw_data(raw_data)
                # 加入病歷號
                processed_data["chart_no"] = chart_no_var.get().strip()
                self.current_patient_data = processed_data
                
                # 更新 UI 顯示
                self.patient_chart_no_var.set(processed_data.get("chart_no", ""))
                self.patient_id_var.set(processed_data["id"])
                self.patient_name_var.set(processed_data["name"])
                self.patient_dob_var.set(processed_data["dob"])
                self.patient_note_var.set("")  # 手工模式備註欄位清空，供使用者輸入
                
                # 更新狀態
                self.status_text.set("手動輸入完成！請確認資料並掃描檢驗單條碼")
                self._update_print_button_state()
                
                # 記錄操作
                try:
                    self.record_manager.log_operation(
                        processed_data, 
                        processed_data["read_time"], 
                        0, 
                        "手動輸入 (離線模式)"
                    )
                except Exception as e:
                    logger.warning(f"記錄手動輸入事件失敗: {e}")
                
                # 更新統計
                self.update_statistics()
                
                logger.info(f"手動輸入病人資料成功，病人: {mask_name(processed_data['name'])}")
                
                # 關閉對話框
                dialog.destroy()
                
                # 顯示確認訊息
                messagebox.showinfo("輸入完成", f"已成功輸入病人資料：\n\n姓名: {processed_data['name']}\nID: {processed_data['id']}")
                
            except Exception as e:
                messagebox.showerror("處理錯誤", f"處理輸入資料時發生錯誤:\n{e}")
                logger.error(f"處理手動輸入資料失敗: {e}")
        
        def cancel_input():
            dialog.destroy()
        
        # 按鈕
        confirm_button = ttk.Button(button_frame, text="確認輸入", command=confirm_input, width=15)
        confirm_button.pack(side='left', padx=10)
        
        cancel_button = ttk.Button(button_frame, text="取消", command=cancel_input, width=15)
        cancel_button.pack(side='left', padx=10)
        
        # 焦點設定
        chart_no_entry.focus()
        
        # 綁定 Enter 鍵
        def on_enter(event):
            confirm_input()
        
        chart_no_entry.bind('<Return>', on_enter)
        id_entry.bind('<Return>', on_enter)
        name_entry.bind('<Return>', on_enter)
        dob_entry.bind('<Return>', on_enter)



    def on_closing(self):
        """程式關閉時的處理"""
        if messagebox.askokcancel("退出", "確定要退出程式嗎？"):
            logger.info("使用者關閉程式")
            self.root.destroy()

def create_app(dll_path=None):
    """建立並啟動應用程式"""
    root = tk.Tk()
    app = MedicalCardApp(root, dll_path)
    
    # 設定關閉事件
    root.protocol("WM_DELETE_WINDOW", app.on_closing)
    
    # 設定圖示 (如果有的話)
    try:
        # root.iconbitmap("icon.ico")  # 如果有圖示檔案
        pass
    except:
        pass
    
    return root, app
