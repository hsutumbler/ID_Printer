# 介面樣式模組：定案1（Sun Valley 淺色主題 + 淺灰立體按鈕）
from tkinter import ttk
from .logger import logger

try:
    import sv_ttk
    SV_TTK_AVAILABLE = True
except ImportError:
    SV_TTK_AVAILABLE = False

try:
    from PIL import Image, ImageDraw, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

BUTTON_STYLE = 'Raised.TButton'


def apply_base_theme(root):
    """套用 Sun Valley 淺色主題（需在建立元件前呼叫）"""
    if not SV_TTK_AVAILABLE:
        logger.warning("sv-ttk 未安裝，使用預設介面主題")
        return False
    try:
        sv_ttk.set_theme("light", root)
        logger.info("已套用 Sun Valley 淺色主題")
        return True
    except Exception as e:
        logger.warning(f"套用 Sun Valley 主題失敗: {e}")
        return False


def _button_image(top, bottom, border, shadow, width=40, height=46, radius=6, shadow_depth=2):
    """畫出按鈕底圖：上下漸層、細邊框、底部陰影、上緣高光"""
    img = Image.new('RGBA', (width, height), (0, 0, 0, 0))
    
    # 底部陰影
    shadow_layer = Image.new('RGBA', (width, height), (0, 0, 0, 0))
    ImageDraw.Draw(shadow_layer).rounded_rectangle([0, shadow_depth, width - 1, height - 1], radius, fill=shadow)
    img.alpha_composite(shadow_layer)
    
    # 漸層本體
    body_height = height - shadow_depth
    body = Image.new('RGBA', (width, body_height))
    draw = ImageDraw.Draw(body)
    for y in range(body_height):
        t = y / (body_height - 1)
        color = tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3)) + (255,)
        draw.line([(0, y), (width, y)], fill=color)
    mask = Image.new('L', (width, body_height), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, width - 1, body_height - 1], radius, fill=255)
    img.paste(body, (0, 0), mask)
    
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([0, 0, width - 1, body_height - 1], radius, outline=border, width=1)
    draw.line([(radius, 1), (width - radius - 1, 1)], fill=(255, 255, 255, 200))
    return img


def apply_raised_buttons(root, font_family):
    """建立淺灰立體按鈕樣式，並套用到所有 ttk 按鈕"""
    if not PIL_AVAILABLE:
        logger.warning("Pillow 未安裝，按鈕使用主題預設樣式")
        return
    try:
        normal = _button_image((255, 255, 255), (222, 226, 231), (150, 156, 164), (0, 0, 0, 60))
        hover = _button_image((255, 255, 255), (236, 239, 243), (120, 126, 134), (0, 0, 0, 70))
        pressed = _button_image((210, 214, 219), (236, 239, 243), (120, 126, 134), (0, 0, 0, 20))
        images = [ImageTk.PhotoImage(img, master=root) for img in (normal, hover, pressed)]
        root._raised_button_images = images  # 保留參考，避免圖片被回收
        
        style = ttk.Style(root)
        style.element_create('Raised.border', 'image', images[0],
                             ('pressed', images[2]), ('active', images[1]),
                             border=(8, 20, 8, 22), padding=(10, 6, 10, 8), sticky='nsew')
        style.layout(BUTTON_STYLE, [('Raised.border', {'sticky': 'nsew', 'children': [
            ('Button.padding', {'sticky': 'nsew', 'children': [
                ('Button.label', {'sticky': 'nsew'})]})]})])
        style.configure(BUTTON_STYLE, padding=(4, 0, 4, 0), foreground='#1f2328', anchor='center',
                        font=(font_family, 11, 'bold'))
        style.map(BUTTON_STYLE, foreground=[('disabled', '#9ca3af')])
        
        def walk(widget):
            for child in widget.winfo_children():
                if child.winfo_class() == 'TButton':
                    child.configure(style=BUTTON_STYLE)
                walk(child)
        walk(root)
        logger.info("已套用淺灰立體按鈕樣式")
    except Exception as e:
        logger.warning(f"套用立體按鈕樣式失敗: {e}")


PRIMARY_BUTTON_STYLE = 'RaisedDark.TButton'


def apply_primary_button(root, font_family, button):
    """主要動作按鈕（列印全部標籤）：深灰立體按鈕"""
    if not PIL_AVAILABLE:
        return
    try:
        normal = _button_image((66, 75, 88), (31, 38, 48), (17, 22, 28), (0, 0, 0, 90))
        hover = _button_image((82, 92, 106), (45, 53, 64), (17, 22, 28), (0, 0, 0, 100))
        pressed = _button_image((31, 38, 48), (55, 63, 74), (17, 22, 28), (0, 0, 0, 30))
        disabled = _button_image((176, 182, 190), (156, 163, 172), (140, 147, 156), (0, 0, 0, 30))
        images = [ImageTk.PhotoImage(img, master=root) for img in (normal, hover, pressed, disabled)]
        root._primary_button_images = images
        
        style = ttk.Style(root)
        style.element_create('RaisedDark.border', 'image', images[0],
                             ('disabled', images[3]), ('pressed', images[2]), ('active', images[1]),
                             border=(8, 20, 8, 22), padding=(10, 6, 10, 8), sticky='nsew')
        style.layout(PRIMARY_BUTTON_STYLE, [('RaisedDark.border', {'sticky': 'nsew', 'children': [
            ('Button.padding', {'sticky': 'nsew', 'children': [
                ('Button.label', {'sticky': 'nsew'})]})]})])
        style.configure(PRIMARY_BUTTON_STYLE, padding=(12, 2, 12, 2), foreground='#ffffff', anchor='center',
                        font=(font_family, 13, 'bold'))
        style.map(PRIMARY_BUTTON_STYLE, foreground=[('disabled', '#f3f4f6')])
        button.configure(style=PRIMARY_BUTTON_STYLE)
    except Exception as e:
        logger.warning(f"套用主要按鈕樣式失敗: {e}")
