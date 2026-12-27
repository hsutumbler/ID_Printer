# 列印管理模組
import os
import tempfile
import time
import subprocess
import platform
import configparser
import io
from .logger import logger, mask_name

try:
    # 修正 reportlab 與新版 Python 的相容性問題
    import hashlib
    # 如果 hashlib 沒有 usedforsecurity 參數支援，添加相容性處理
    if not hasattr(hashlib, '_usedforsecurity_supported'):
        original_md5 = hashlib.md5
        def patched_md5(*args, **kwargs):
            kwargs.pop('usedforsecurity', None)
            return original_md5(*args, **kwargs)
        hashlib.md5 = patched_md5
    
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    REPORTLAB_AVAILABLE = True
    logger.info("ReportLab 載入成功，已修正相容性問題")
except ImportError:
    REPORTLAB_AVAILABLE = False
    logger.warning("ReportLab 未安裝，將使用簡單文字檔案列印")
except Exception as e:
    REPORTLAB_AVAILABLE = False
    logger.error(f"ReportLab 載入失敗: {e}，將使用簡單文字檔案列印")

# 嘗試匯入條碼生成套件
try:
    import barcode
    from barcode.writer import ImageWriter
    from PIL import Image, ImageDraw, ImageFont
    
    # 修正 Pillow 10.0+ 版本相容性：添加 getsize() 方法到 FreeTypeFont
    # 新版本 Pillow (10.0+) 移除了 getsize()，改用 getbbox() 或 textbbox()
    # python-barcode 套件仍在使用舊的 getsize() API
    try:
        # 定義 getsize() 修補方法
        def _patched_getsize(self, text, direction=None):
            """為 FreeTypeFont 添加 getsize() 方法相容性修補"""
            try:
                # 優先使用 getbbox() (Pillow 10.0+ 推薦方法)
                if hasattr(self, 'getbbox'):
                    bbox = self.getbbox(text)
                    if bbox and len(bbox) >= 4:
                        return (bbox[2] - bbox[0], bbox[3] - bbox[1])
                # 備用：使用 textbbox() (需要提供起始位置)
                elif hasattr(self, 'textbbox'):
                    bbox = self.textbbox((0, 0), text)
                    if bbox and len(bbox) >= 4:
                        return (bbox[2] - bbox[0], bbox[3] - bbox[1])
            except Exception as e:
                logger.debug(f"getsize() 修補方法執行失敗: {e}")
            return (0, 0)
        
        # 為 FreeTypeFont 類別添加 getsize 方法（如果不存在）
        if hasattr(ImageFont, 'FreeTypeFont'):
            if not hasattr(ImageFont.FreeTypeFont, 'getsize'):
                ImageFont.FreeTypeFont.getsize = _patched_getsize
                logger.debug("已為 FreeTypeFont 添加 getsize() 相容性修補")
        
        # 也為 ImageFont 基類添加（如果存在）
        if hasattr(ImageFont, 'ImageFont') and not hasattr(ImageFont.ImageFont, 'getsize'):
            ImageFont.ImageFont.getsize = _patched_getsize
            logger.debug("已為 ImageFont 基類添加 getsize() 相容性修補")
            
    except Exception as e:
        logger.warning(f"字型相容性修補失敗: {e}")
    
    # 強制匯入條碼子模組，確保 PyInstaller 打包時包含它們
    # 使用正確的匯入方式：barcode.code128 而不是 from barcode import code128
    try:
        import barcode.code128
        import barcode.code39
        import barcode.ean13
        import barcode.ean8
        from barcode.writer import base
        from barcode.writer import image as writer_image
        from barcode.writer import svg
        logger.debug("條碼子模組匯入成功")
    except ImportError as e:
        logger.warning(f"部分條碼子模組匯入失敗（可能不影響功能）: {e}")
    
    BARCODE_AVAILABLE = True
    IMAGE_AVAILABLE = True
except ImportError:
    BARCODE_AVAILABLE = False
    IMAGE_AVAILABLE = False
    logger.warning("python-barcode 未安裝，將使用文字模擬條碼")

# Windows 列印佇列的狀態碼
ERROR_INVALID_PARAMETER = 87  # 工作已不在佇列中
JOB_DONE = 0x80 | 0x1000  # PRINTED | COMPLETE
PRINTER_ATTRIBUTE_WORK_OFFLINE = 0x400
PRINTER_STATUS_OFFLINE = 0x80 | 0x1000  # OFFLINE | NOT_AVAILABLE
STATUS_PROBLEMS = (
    # (說明, 工作狀態, 印表機狀態)
    ("缺紙", 0x40, 0x10),
    ("卡紙", 0, 0x8),
    ("上蓋沒有關好", 0, 0x400000),
    ("離線", 0x20, PRINTER_STATUS_OFFLINE),
    ("已暫停列印", 0x1, 0x1),
    ("需要人員處理", 0x400, 0x100000),
    ("發生錯誤", 0x2 | 0x200, 0x2),
)
PROBLEM_SECONDS = 3
JOB_TIMEOUT_SECONDS = 15

class PrintManagerError(Exception):
    """列印管理錯誤"""
    sent = 0  # 失敗前已送出的張數

class PrintManager:
    def __init__(self):
        # 讀取配置檔案
        self.config = configparser.ConfigParser()
        self.config.read('config.ini', encoding='utf-8-sig')
        
        # 條碼設定
        self.use_barcode = self.config.getboolean('標籤設定', 'use_barcode', fallback=True)
        self.barcode_type = self.config.get('標籤設定', 'barcode_type', fallback='code128')
        
        # 從配置檔案獲取標籤尺寸
        label_width_mm = float(self.config.get('標籤設定', 'label_width', fallback='50'))
        label_height_mm = float(self.config.get('標籤設定', 'label_height', fallback='35'))
        
        # 標籤尺寸設定
        if REPORTLAB_AVAILABLE:
            self.label_width = label_width_mm * mm
            self.label_height = label_height_mm * mm
        else:
            self.label_width = label_width_mm
            self.label_height = label_height_mm
            
        # 印表機設定
        self.label_width_mm = label_width_mm
        self.label_height_mm = label_height_mm
        self.print_mode = self.config.get('印表機設定', 'print_mode', fallback='pdf')
        # config.ini 指定的標籤機（通常留空，由程式自動尋找 Zebra）
        self.fixed_printer_name = self.config.get('印表機設定', 'printer_name', fallback='', raw=True).strip()
        self.printer_name = ""  # 目前使用的標籤機，由 find_label_printer 決定
        self.show_print_dialog = self.config.getboolean('印表機設定', 'show_print_dialog', fallback=True)
        
        # 嘗試註冊中文字體 (如果有的話)
        self.font_registered = False
        self.pdf_bold_font = 'ChineseFont'  # 找不到粗體時使用一般字型
        if REPORTLAB_AVAILABLE:
            self._try_register_chinese_font()
        
        # ZPL 圖形模式設定
        self.zpl_chinese_font_path = None
        self.zpl_chinese_font_size = 22  # 點數，與 ZPL 字型大小對應
        self.zpl_bold_font_path = None  # 姓名列使用的粗體字型
        if IMAGE_AVAILABLE:
            self._load_chinese_font_for_zpl()
        
        # 預先載入條碼類別，確保 PyInstaller 打包時包含必要的模組
        if BARCODE_AVAILABLE and self.use_barcode:
            try:
                # 預先載入常用的條碼類別，確保打包時包含
                _ = barcode.get_barcode_class('code128')
                _ = barcode.get_barcode_class('code39')
                logger.debug("條碼類別預載入成功")
            except Exception as e:
                logger.warning(f"條碼類別預載入失敗: {e}")
        
        logger.info(f"列印管理模組初始化完成 - 標籤尺寸: {label_width_mm}x{label_height_mm}mm, 列印模式: {self.print_mode}")

    def _try_register_chinese_font(self):
        """註冊微軟正黑體供 PDF 模式使用（一般字型 ChineseFont、粗體 ChineseFontBold）"""
        try:
            # 優先使用標準微軟正黑體，如果找不到則嘗試粗體版本
            font_paths = [
                "C:/Windows/Fonts/msjh.ttc",   # 微軟正黑體（標準版）
                "C:/Windows/Fonts/msjh.ttf",   # Windows 7 的檔名
                "C:/Windows/Fonts/msjhbd.ttc", # 微軟正黑體（粗體版，備用）
                "C:/Windows/Fonts/msjhbd.ttf", # Windows 7 的檔名
            ]
            
            for font_path in font_paths:
                if os.path.exists(font_path):
                    try:
                        pdfmetrics.registerFont(TTFont('ChineseFont', font_path))
                        self.font_registered = True
                        logger.info(f"成功註冊字型: {font_path} (微軟正黑體)")
                        break
                    except Exception as e:
                        logger.debug(f"無法註冊字型 {font_path}: {e}")
                        continue
            
            # 跨平台備用方案（如果 Windows 上找不到）
            if not self.font_registered:
                if platform.system() == "Darwin":  # macOS
                    fallback_fonts = ["/System/Library/Fonts/PingFang.ttc"]
                elif platform.system() == "Linux":
                    fallback_fonts = ["/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc"]
                else:
                    fallback_fonts = []
                for font_path in fallback_fonts:
                    if os.path.exists(font_path):
                        try:
                            pdfmetrics.registerFont(TTFont('ChineseFont', font_path))
                            self.font_registered = True
                            logger.info(f"成功註冊字型: {font_path} (備用)")
                            break
                        except Exception:
                            continue
            
            if not self.font_registered:
                logger.warning("未找到微軟正黑體字型，PDF 模式將使用預設字體")
                logger.warning("請確認系統中已安裝微軟正黑體 (msjh.ttc 或 msjhbd.ttc)")
                return
            
            # 粗體字型（姓名列使用），找不到時使用一般字型
            bold_path = "C:/Windows/Fonts/msjhbd.ttc"
            if not os.path.exists(bold_path):
                bold_path = "C:/Windows/Fonts/msjhbd.ttf"  # Windows 7 的檔名
            if os.path.exists(bold_path):
                try:
                    pdfmetrics.registerFont(TTFont('ChineseFontBold', bold_path))
                    self.pdf_bold_font = 'ChineseFontBold'
                    logger.info(f"成功註冊粗體字型: {bold_path}")
                except Exception as e:
                    logger.debug(f"無法註冊粗體字型 {bold_path}: {e}")
                
        except Exception as e:
            logger.warning(f"註冊微軟正黑體失敗: {e}")
    
    def _load_chinese_font_for_zpl(self):
        """載入微軟正黑體供 ZPL 圖形模式使用（統一使用微軟正黑體）"""
        try:
            # 優先使用標準微軟正黑體，如果找不到則嘗試粗體版本
            font_paths = [
                "C:/Windows/Fonts/msjh.ttc",   # 微軟正黑體（標準版）
                "C:/Windows/Fonts/msjh.ttf",   # Windows 7 的檔名
                "C:/Windows/Fonts/msjhbd.ttc", # 微軟正黑體（粗體版，備用）
                "C:/Windows/Fonts/msjhbd.ttf", # Windows 7 的檔名
            ]
            
            for font_path in font_paths:
                if os.path.exists(font_path):
                    try:
                        # 測試是否可以載入字型
                        ImageFont.truetype(font_path, self.zpl_chinese_font_size)
                        self.zpl_chinese_font_path = font_path
                        logger.info(f"ZPL 圖形模式使用字型: {font_path} (微軟正黑體)")
                        break
                    except Exception as e:
                        logger.debug(f"無法載入字型 {font_path}: {e}")
                        continue
            
            if not self.zpl_chinese_font_path:
                logger.error("未找到微軟正黑體字型，ZPL 圖形模式可能無法正確顯示文字")
                logger.error("請確認系統中已安裝微軟正黑體 (msjh.ttc 或 msjhbd.ttc)")
                return
            
            # 粗體字型（姓名列使用），找不到時使用一般字型
            bold_path = "C:/Windows/Fonts/msjhbd.ttc"
            if not os.path.exists(bold_path):
                bold_path = "C:/Windows/Fonts/msjhbd.ttf"  # Windows 7 的檔名
            if os.path.exists(bold_path):
                try:
                    ImageFont.truetype(bold_path, self.zpl_chinese_font_size)
                    self.zpl_bold_font_path = bold_path
                except Exception as e:
                    logger.debug(f"無法載入粗體字型 {bold_path}: {e}")
                
        except Exception as e:
            logger.error(f"載入微軟正黑體失敗: {e}")
            logger.error("ZPL 圖形模式可能無法正確顯示文字")
    
    def _zpl_font(self, size, bold=False):
        """取得 ZPL 圖形模式使用的 PIL 字型"""
        font_path = self.zpl_bold_font_path if (bold and self.zpl_bold_font_path) else self.zpl_chinese_font_path
        return ImageFont.truetype(font_path, size)
    
    def _text_to_zpl_graphic(self, text, item_name, font_size=None, bold=False):
        """將文字轉換為 ZPL 圖形格式（~DGR 指令）
        
        Args:
            text: 要轉換的文字
            item_name: ZPL 圖形名稱（最多 8 個英數字，例如 LBLNAME）
            font_size: 字型大小（點數，預設為 self.zpl_chinese_font_size）
            bold: 是否使用粗體
        
        Returns:
            (ZPL ~DGR 定義指令, 圖形寬度點數)，如果失敗則返回 (None, 0)
        """
        if not IMAGE_AVAILABLE or not self.zpl_chinese_font_path:
            return None, 0
        
        try:
            font = self._zpl_font(font_size or self.zpl_chinese_font_size, bold)
            
            # 以字型的上升/下降高度計算圖形高度，讓同一字級的每行基線一致
            ascent, descent = font.getmetrics()
            bbox = font.getbbox(text)
            text_width = bbox[2]
            
            padding = 2
            img_width = text_width + padding * 2
            img_height = ascent + descent
            
            # 建立 1-bit 黑白圖片（1 = 白色）並繪製文字（0 = 黑色）
            img = Image.new('1', (img_width, img_height), 1)
            draw = ImageDraw.Draw(img)
            draw.text((padding, 0), text, font=font, fill=0)
            
            hex_data = self._image_to_zpl_hex(img)
            if not hex_data:
                return None, 0
            
            bytes_per_row = (img_width + 7) // 8  # 每行需要幾個位元組（8位=1位元組）
            total_bytes = bytes_per_row * img_height
            
            # 格式：~DGR:名稱.GRF,總位元組數,每行位元組數,HEX資料
            zpl_command = f"~DGR:{item_name}.GRF,{total_bytes:05d},{bytes_per_row:03d},{hex_data}"
            return zpl_command, img_width
            
        except Exception as e:
            logger.error(f"將文字轉換為 ZPL 圖形失敗: {text}, 錯誤: {e}")
            return None, 0
    
    def _image_to_zpl_hex(self, img):
        """將 PIL 圖片轉換為 ZPL HEX 格式
        
        ZPL ~DGR 指令使用的格式：
        - 每個位元組代表 8 個像素（水平方向，從左到右）
        - 位元 7（最高位）對應最左側的像素
        - 1 = 黑色，0 = 白色
        
        PIL '1' 模式：
        - 0 = 黑色，1 = 白色
        - 需要反轉
        """
        try:
            width, height = img.size
            bytes_per_row = (width + 7) // 8
            
            # 取得圖片的像素數據
            pixels = img.load()
            
            # 轉換為位元組陣列
            hex_chars = []
            for y in range(height):
                for x_byte in range(bytes_per_row):
                    byte_value = 0
                    for bit in range(8):
                        pixel_x = x_byte * 8 + bit
                        if pixel_x < width:
                            # PIL 的 '1' 模式：0=黑色, 1=白色
                            # ZPL 需要：0=白色, 1=黑色
                            # 所以需要反轉：如果 PIL 是黑色(0)，ZPL 設為 1
                            pixel_value = pixels[pixel_x, y]
                            if pixel_value == 0:  # PIL 黑色像素
                                # ZPL 設為 1（黑色）
                                # 位元順序：最高位（bit 7）對應最左側像素
                                byte_value |= (1 << (7 - bit))
                            # 如果 pixel_value == 1（PIL 白色），ZPL 設為 0（白色），不需要操作
                    
                    # 轉換為 HEX（兩位數，大寫）
                    hex_chars.append(f"{byte_value:02X}")
            
            # 合併所有 HEX 字元
            hex_string = ''.join(hex_chars)
            
            return hex_string
            
        except Exception as e:
            logger.error(f"圖片轉換為 ZPL HEX 失敗: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return None

    def _build_label_content(self, patient_data):
        """整理標籤上各行要顯示的文字
        
        排版（由上而下）：
            條碼（單號）
            單號
            姓名  性別  病歷號（放大粗體）
            身分證字號  生日
            採檢管
            管子備註（放大粗體，固定在最下方一列）
        """
        def clean(value):
            value = (value or '').strip()
            return '' if value == 'N/A' else value
        
        order_no = clean(patient_data.get('order_no'))
        chart_no = clean(patient_data.get('chart_no'))
        patient_id = clean(patient_data.get('id'))
        
        # 條碼值：使用單號；舊記錄沒有單號時，改用病歷號或身分證字號
        barcode_value = order_no or chart_no or patient_id
        
        # 生日以 069-04-03 格式顯示
        dob = clean(patient_data.get('dob')).replace('/', '-')
        
        name_parts = [clean(patient_data.get('name')), clean(patient_data.get('sex')), chart_no]
        note = clean(patient_data.get('note'))
        
        return {
            'barcode_value': barcode_value,
            # 條碼下方的文字：顯示條碼內容（沒有單號時為病歷號或身分證字號）
            'order_text': barcode_value if self.use_barcode else order_no,
            'name_line': "   ".join(p for p in name_parts if p),
            'id_line': "    ".join(p for p in [patient_id, dob] if p),
            'tube_line': clean(patient_data.get('tube')),
            # 這一管的備註（如冰浴、37度）固定印在標籤最下方一列，沒填就留白
            'note_line': note,
        }

    def _generate_label_pdf(self, patient_data, filename):
        """生成標籤 PDF (5cm x 3.5cm)"""
        if not REPORTLAB_AVAILABLE:
            raise PrintManagerError("ReportLab 未安裝，無法生成 PDF")
            
        try:
            from reportlab.graphics.barcode.code128 import Code128
            
            logger.info(f"開始生成 PDF 標籤: {filename}")
            c = canvas.Canvas(filename, pagesize=(self.label_width, self.label_height))
            content = self._build_label_content(patient_data)
            
            regular_font = 'ChineseFont' if self.font_registered else 'Helvetica'
            bold_font = self.pdf_bold_font if self.font_registered else 'Helvetica-Bold'
            
            margin_x = 2 * mm
            usable_width = self.label_width - 2 * margin_x
            
            def fit_font_size(text, font_name, size, min_size=6):
                """字太長時自動縮小字級，確保不超出標籤寬度"""
                while size > min_size and pdfmetrics.stringWidth(text, font_name, size) > usable_width:
                    size -= 0.5
                return size
            
            def draw_line(text, baseline_from_top, font_name, size, center=False):
                if not text:
                    return
                size = fit_font_size(text, font_name, size)
                c.setFont(font_name, size)
                y = self.label_height - baseline_from_top
                if center:
                    c.drawCentredString(self.label_width / 2, y, text)
                else:
                    c.drawString(margin_x, y, text)
            
            # 1. 條碼（Code128，置中）
            barcode_top = 1.5 * mm
            barcode_height = 8 * mm
            barcode_value = content['barcode_value']
            if self.use_barcode and barcode_value:
                bar_width = 0.25 * mm
                barcode_obj = Code128(barcode_value, barWidth=bar_width, barHeight=barcode_height, quiet=False)
                if barcode_obj.width > usable_width:
                    bar_width = bar_width * usable_width / barcode_obj.width
                    barcode_obj = Code128(barcode_value, barWidth=bar_width, barHeight=barcode_height, quiet=False)
                barcode_x = (self.label_width - barcode_obj.width) / 2
                barcode_y = self.label_height - barcode_top - barcode_height
                barcode_obj.drawOn(c, barcode_x, barcode_y)
            
            # 2. 單號文字（條碼下方置中）
            draw_line(content['order_text'], 12.3 * mm, regular_font, 8, center=True)
            # 3. 姓名 性別 病歷號（放大粗體）
            draw_line(content['name_line'], 17.4 * mm, bold_font, 12)
            # 4~5. 身分證字號 生日、採檢管
            draw_line(content['id_line'], 21.4 * mm, regular_font, 9)
            draw_line(content['tube_line'], 25.9 * mm, regular_font, 9)
            # 6. 管子備註（放大粗體，固定在最下方一列；10 個中文字剛好一列）
            draw_line(content['note_line'], 31.2 * mm, bold_font, 12)

            c.showPage()
            c.save()
            logger.info(f"生成 PDF 標籤: {filename} ({self.label_width_mm}x{self.label_height_mm}mm)")
            return filename
            
        except Exception as e:
            logger.error(f"生成 PDF 失敗: {e}")
            raise PrintManagerError(f"生成 PDF 失敗: {e}")

    def _generate_label_text(self, patient_data, filename):
        """生成文字標籤 (備用方案)"""
        try:
            content = self._build_label_content(patient_data)
            
            lines = []
            if self.use_barcode and content['barcode_value']:
                lines.append(f"||||||||||||||||||||||||| (條碼-{content['barcode_value']})")
            for key in ('order_text', 'name_line', 'id_line', 'tube_line', 'note_line'):
                if content[key]:
                    lines.append(content[key])
            
            separator = "=========================================="
            text = "\n".join(["", separator] + lines + [separator, ""])
            
            with open(filename, 'w', encoding='utf-8') as f:
                f.write(text)
            
            logger.info(f"生成文字標籤: {filename}")
            return filename
            
        except Exception as e:
            logger.error(f"生成文字標籤失敗: {e}")
            raise PrintManagerError(f"生成文字標籤失敗: {e}")

    def _generate_zpl_content(self, patient_data):
        """生成 ZPL 內容 (不寫入檔案) - 文字統一轉成圖形，條碼使用 ZPL 內建 Code128"""
        try:
            content = self._build_label_content(patient_data)
            
            # 標籤尺寸 (以點為單位，203 DPI，8 點/mm)：50mm = 394點, 35mm = 276點
            label_width_dots = 394
            margin_x = 16
            usable_width = label_width_dots - 2 * margin_x
            
            zpl_content = "^XA\n"  # 開始標籤格式
            zpl_content += f"^PW{label_width_dots}\n"  # 設定標籤寬度
            zpl_content += "^LL276\n"  # 設定標籤長度
            
            # 1. 條碼（Code128，不印下方文字，置中）
            barcode_value = content['barcode_value']
            if self.use_barcode and barcode_value:
                # Code128 寬度估算：起始碼 + 每字元 + 檢查碼各 11 模組，結束碼 13 模組
                modules = 11 * (len(barcode_value) + 2) + 13
                module_width = 2 if modules * 2 <= usable_width else 1
                barcode_x = max(0, (label_width_dots - modules * module_width) // 2)
                zpl_content += f"^FO{barcode_x},12^BY{module_width}^BCN,64,N,N,N^FD{barcode_value}^FS\n"
            
            # 2~6. 文字行（沒有的行留白）：(圖形名稱, 文字, Y 位置, 字級, 粗體, 置中)
            text_lines = [
                ("LBLORD", content['order_text'], 80, 22, False, True),
                ("LBLNAME", content['name_line'], 104, 34, True, False),
                ("LBLID", content['id_line'], 150, 25, False, False),
                ("LBLTUBE", content['tube_line'], 186, 25, False, False),
                # 管子備註固定在最下方一列（沒填就留白），用和姓名一樣大的粗體字
                ("LBLNOTE", content['note_line'], 218, 34, True, False),
            ]
            
            for item_name, text, y_pos, font_size, bold, center in text_lines:
                if not text:
                    continue
                
                # 字太長時自動縮小字級，確保不超出標籤寬度
                if self.zpl_chinese_font_path:
                    while font_size > 16 and self._zpl_font(font_size, bold).getbbox(text)[2] > usable_width:
                        font_size -= 1
                
                graphic, graphic_width = self._text_to_zpl_graphic(text, item_name, font_size, bold)
                x_pos = (label_width_dots - graphic_width) // 2 if center else margin_x
                if graphic:
                    zpl_content += graphic + "\n"
                    zpl_content += f"^FO{x_pos},{y_pos}^XGR:{item_name}.GRF,1,1^FS\n"
                else:
                    # 圖形生成失敗時使用印表機內建字型（不支援中文）
                    zpl_content += f"^FO{margin_x},{y_pos}^A0N,{font_size},{font_size}^FD{text}^FS\n"
            
            zpl_content += "^XZ\n"  # ZPL 指令結束
            return zpl_content
            
        except Exception as e:
            logger.error(f"生成 ZPL 內容失敗: {e}")
            raise PrintManagerError(f"生成 ZPL 內容失敗: {e}")
    def _generate_label_zpl(self, patient_data, filename):
        """生成 ZPL 標籤檔案 (向後相容)"""
        try:
            zpl_content = self._generate_zpl_content(patient_data)
            
            # 寫入 ZPL 檔案
            with open(filename, 'w', encoding='utf-8') as f:
                f.write(zpl_content)
            
            logger.info(f"生成 ZPL 標籤: {filename}")
            return filename
            
        except Exception as e:
            logger.error(f"生成 ZPL 標籤失敗: {e}")
            raise PrintManagerError(f"生成 ZPL 標籤失敗: {e}")

    def list_printers(self):
        """列出這台電腦的印表機: [{'name', 'driver', 'offline', 'network'}]"""
        if platform.system() != "Windows":
            return []
        import win32print
        printers = []
        try:
            for info in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL, None, 2):
                printers.append(self._printer_info(info))
        except Exception as e:
            logger.error(f"取得印表機清單失敗: {e}")
        try:
            known = {p['name'] for p in printers}
            for connection in win32print.EnumPrinters(win32print.PRINTER_ENUM_CONNECTIONS, None, 4):
                name = connection['pPrinterName']
                if name in known:
                    continue
                try:
                    handle = win32print.OpenPrinter(name)
                    try:
                        info = win32print.GetPrinter(handle, 2)
                    finally:
                        win32print.ClosePrinter(handle)
                    printers.append({**self._printer_info(info), 'name': name, 'network': True})
                except Exception as e:
                    logger.warning(f"連不到網路印表機 {name}: {e}")
                    printers.append({'name': name, 'driver': "", 'offline': True, 'network': True})
        except Exception as e:
            logger.error(f"取得網路印表機清單失敗: {e}")
        return printers

    @staticmethod
    def _printer_info(info):
        offline = info['Attributes'] & PRINTER_ATTRIBUTE_WORK_OFFLINE or info['Status'] & PRINTER_STATUS_OFFLINE
        return {'name': info['pPrinterName'], 'driver': info['pDriverName'] or "",
                'offline': bool(offline), 'network': False}

    @staticmethod
    def _is_zebra(printer):
        """名稱或驅動程式看起來是 Zebra 標籤機"""
        text = f"{printer['name']} {printer['driver']}".lower()
        return any(word in text for word in ("zebra", "zdesigner", "zpl", "zd42"))

    def find_label_printer(self):
        """自動尋找 Zebra 標籤機，回傳名稱；找不到時回傳空字串，不會改用其他印表機。

        config.ini 有指定 printer_name 而且存在時優先使用。有多台 Zebra 時依序選：
        連線中的、直接接在這台電腦的、Windows 預設的、名稱排序最前面的。
        """
        printers = self.list_printers()
        names = [p['name'] for p in printers]
        self.printer_name = ""
        if self.fixed_printer_name in names:
            self.printer_name = self.fixed_printer_name
        else:
            if self.fixed_printer_name:
                logger.warning(f"找不到 config.ini 指定的標籤機「{self.fixed_printer_name}」，改為自動尋找")
            zebras = [p for p in printers if self._is_zebra(p)]
            if zebras:
                default = self._default_printer()
                zebras.sort(key=lambda p: (p['offline'], p['network'], p['name'] != default, p['name']))
                self.printer_name = zebras[0]['name']
        logger.info(f"電腦上的印表機: {printers}，使用的標籤機: {self.printer_name or '找不到'}")
        return self.printer_name

    @staticmethod
    def _default_printer():
        try:
            import win32print
            return win32print.GetDefaultPrinter()
        except Exception:  # 沒有設定預設印表機
            return ""

    def _send_zpl_to_printer(self, zpl_content):
        """把 ZPL 原始資料送到標籤機，並等到工作離開 Windows 列印佇列"""
        if platform.system() != "Windows":
            try:
                subprocess.run(['lpr', '-o', 'raw'], input=zpl_content.encode('utf-8'), check=True)
            except Exception as e:
                raise PrintManagerError(f"lpr 列印失敗: {e}")
            logger.info("ZPL 已透過 lpr 發送到印表機")
            return

        name = self.printer_name
        if not name:
            raise PrintManagerError("找不到 Zebra 標籤機")
        try:
            import win32print
            handle = win32print.OpenPrinter(name)
            try:
                job_id = win32print.StartDocPrinter(handle, 1, ("ZPL Label", None, "RAW"))
                win32print.StartPagePrinter(handle)
                win32print.WritePrinter(handle, zpl_content.encode('utf-8'))
                win32print.EndPagePrinter(handle)
                win32print.EndDocPrinter(handle)
                logger.info(f"ZPL 已放入列印佇列: {name}，工作 {job_id}")
                self._wait_for_job(win32print, handle, job_id)
            finally:
                win32print.ClosePrinter(handle)
        except PrintManagerError:
            raise
        except Exception as e:
            logger.error(f"直接列印 ZPL 失敗: {e}")
            raise PrintManagerError(f"無法使用印表機「{name}」: {e}")

    def _wait_for_job(self, win32print, handle, job_id):
        """等列印工作離開佇列。印表機異常或等太久時取消工作並拋出錯誤，避免之後重複印出。

        工作離開佇列只表示資料已交給印表機，無法確認標籤真的有印出來。
        """
        start = time.time()
        problem_since = None
        while True:
            try:
                status = win32print.GetJob(handle, job_id, 1)['Status']
            except Exception as e:
                if getattr(e, 'winerror', None) != ERROR_INVALID_PARAMETER:
                    raise
                logger.info(f"列印工作 {job_id} 已離開佇列")
                return
            if status & JOB_DONE:
                logger.info(f"列印工作 {job_id} 已送完，狀態 0x{status:X}")
                return

            info = win32print.GetPrinter(handle, 2)
            problem = self._describe_problem(status, info['Status'], info['Attributes'])
            now = time.time()
            # 狀態可能只是短暫出現，持續幾秒才當作異常
            problem_since = (problem_since or now) if problem else None
            if (problem and now - problem_since >= PROBLEM_SECONDS) or now - start >= JOB_TIMEOUT_SECONDS:
                break
            time.sleep(0.2)

        problem = problem or "印表機沒有回應"
        logger.error(f"列印工作 {job_id} 未完成: {problem}（工作狀態 0x{status:X}，"
                     f"印表機狀態 0x{info['Status']:X}，屬性 0x{info['Attributes']:X}）")
        try:
            win32print.SetJob(handle, job_id, 0, None, win32print.JOB_CONTROL_DELETE)
        except Exception as e:
            if getattr(e, 'winerror', None) == ERROR_INVALID_PARAMETER:
                return  # 取消前剛好送完
            logger.error(f"取消列印工作失敗: {e}")
            raise PrintManagerError(f"「{self.printer_name}」{problem}。這張標籤仍在 Windows 列印佇列中，"
                                    "請先清除佇列再重印，以免重複")
        raise PrintManagerError(f"「{self.printer_name}」{problem}，這張標籤沒有印出")

    @staticmethod
    def _describe_problem(job_status, printer_status, attributes):
        """把 Windows 的工作與印表機狀態轉成說明，正常時回傳 None"""
        for text, job_flag, printer_flag in STATUS_PROBLEMS:
            if job_status & job_flag or printer_status & printer_flag:
                return text
        if attributes & PRINTER_ATTRIBUTE_WORK_OFFLINE:
            return "離線"
        return None

    def _send_to_printer(self, filename):
        """發送檔案到印表機"""
        try:
            system = platform.system()
            
            if system == "Windows":
                # 直接列印到標籤機，不顯示對話框
                logger.info(f"直接列印到標籤機: {filename}")
                os.startfile(filename, "print")
            elif system == "Darwin":  # macOS
                if self.show_print_dialog:
                    # 開啟檔案讓使用者手動列印
                    subprocess.run(["open", filename], check=True)
                else:
                    # 直接列印
                    subprocess.run(["lpr", filename], check=True)
            elif system == "Linux":
                if self.show_print_dialog:
                    # 開啟檔案讓使用者手動列印
                    subprocess.run(["xdg-open", filename], check=True)
                else:
                    # 直接列印
                    subprocess.run(["lp", filename], check=True)
            else:
                raise PrintManagerError(f"不支援的作業系統: {system}")
                
            logger.info(f"已發送檔案到印表機: {filename}, 顯示對話框: {self.show_print_dialog}")
            
        except Exception as e:
            logger.error(f"發送到印表機失敗: {e}")
            raise PrintManagerError(f"發送到印表機失敗: {e}")


    def print_labels(self, patient_data, count, printer_mode=None):
        """列印多張標籤 - 支援 PDF、ZPL 和文字檔模式"""
        if count <= 0:
            raise PrintManagerError("列印張數必須大於 0")
        
        # 如果沒有指定 printer_mode，使用配置檔案的設定
        if printer_mode is None:
            printer_mode = "pdf" if self.print_mode.lower() == 'pdf' else "text"
            
        logger.info(f"開始列印標籤，病人: {mask_name(patient_data.get('name'))}, 張數: {count}, 模式: {printer_mode}")
        
        sent = 0
        try:
            # 根據模式選擇生成方法
            temp_files = []
            try:
                for i in range(count):
                    # 根據 printer_mode 選擇生成方法
                    if printer_mode == "zpl":
                        # ZPL 模式：直接生成 ZPL 內容並發送到印表機
                        zpl_content = self._generate_zpl_content(patient_data)
                        self._send_zpl_to_printer(zpl_content)
                    elif printer_mode == "pdf":
                        # PDF 模式
                        pdf_failed = False
                        if REPORTLAB_AVAILABLE:
                            try:
                                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
                                temp_file.close()
                                self._generate_label_pdf(patient_data, temp_file.name)
                                logger.info(f"PDF 標籤生成成功: {temp_file.name}")
                            except Exception as e:
                                logger.warning(f"PDF 生成失敗，自動切換到文字模式: {e}")
                                pdf_failed = True
                        else:
                            pdf_failed = True
                        
                        # 如果 PDF 失敗，使用文字模式
                        if pdf_failed:
                            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".txt", mode='w', encoding='utf-8')
                            temp_file.close()
                            self._generate_label_text(patient_data, temp_file.name)
                            logger.info(f"文字標籤生成成功: {temp_file.name}")
                    else:
                        # 文字模式 (備用)
                        temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".txt", mode='w', encoding='utf-8')
                        temp_file.close()
                        self._generate_label_text(patient_data, temp_file.name)
                        logger.info(f"文字標籤生成成功: {temp_file.name}")
                    
                    # 只有非 ZPL 模式才需要處理檔案
                    if printer_mode != "zpl":
                        temp_files.append(temp_file.name)
                        # 發送到印表機
                        self._send_to_printer(temp_file.name)
                    
                    sent += 1
                    # 給印表機一些處理時間
                    if i < count - 1:  # 最後一張不需要等待
                        time.sleep(1)
                
                logger.info(f"已透過 {printer_mode.upper()} 送出 {count} 張標籤")
                return True
                
            finally:
                # 清理臨時檔案
                for temp_file in temp_files:
                    try:
                        time.sleep(2)  # 等待列印完成
                        if os.path.exists(temp_file):
                            os.remove(temp_file)
                    except Exception as e:
                        logger.warning(f"清理臨時檔案失敗 {temp_file}: {e}")
            
        except Exception as e:
            logger.error(f"列印失敗，已送出 {sent}/{count} 張: {e}")
            error = PrintManagerError(str(e))
            error.sent = sent
            raise error

    def test_printer(self, printer_mode="pdf"):
        """測試印表機連線"""
        try:
            test_data = {
                "id": "TEST123456",
                "name": "測試病人",
                "dob": "079/01/01",
                "order_no": "TEST0001",
                "tube": "測試採檢管"
            }
            
            # 根據模式測試
            if printer_mode == "zpl":
                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".zpl")
                temp_file.close()
                self._generate_label_zpl(test_data, temp_file.name)
            elif printer_mode == "pdf" and REPORTLAB_AVAILABLE:
                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
                temp_file.close()
                self._generate_label_pdf(test_data, temp_file.name)
            else:
                temp_file = tempfile.NamedTemporaryFile(delete=False, suffix=".txt")
                temp_file.close()
                self._generate_label_text(test_data, temp_file.name)
            
            logger.info(f"{printer_mode.upper()} 印表機測試完成")
            return True, temp_file.name
            
        except Exception as e:
            logger.error(f"印表機測試失敗: {e}")
            return False, str(e)
