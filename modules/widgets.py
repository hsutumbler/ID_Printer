# 自訂介面元件：卡片、步驟標題、切換鈕、狀態標籤、單號清單
import tkinter as tk
from tkinter import ttk

# 配色
COLORS = {
    'app_bg': '#eef1f5',
    'card_bg': '#ffffff',
    'card_border': '#e3e7ec',
    'text': '#1f2937',
    'muted': '#6b7280',
    'faint': '#9ca3af',
    'header_bg': '#ffffff',
    'divider': '#e5e7eb',
    'row_border': '#f0f2f5',
    'row_selected': '#eef2f6',
    'table_head_bg': '#f8fafc',
    'seg_bg': '#f1f3f6',
    'dark': '#1f2630',
}

# 採檢管下拉選單中「不指定採檢管」的選項
NO_TUBE = "不指定"

# 管色名稱對應的圓點顏色（config.ini 採檢管清單中「名稱 | 管色」的管色）
TUBE_COLOR_NAMES = {
    '黃': '#facc15',
    '綠': '#22c55e',
    '紫': '#8b5cf6',
    '紅': '#ef4444',
    '藍': '#3b82f6',
    '淺藍': '#7dd3fc',
    '粉紅': '#ec4899',
    '橘': '#f97316',
    '青': '#14b8a6',
    '灰': '#9ca3af',
    '黑': '#1f2937',
    '白': '#ffffff',
}
DEFAULT_TUBE_COLOR = '#9ca3af'


def resolve_tube_color(name):
    """將管色名稱或色碼轉成顏色，無法辨識時回傳 None"""
    name = (name or '').strip()
    if name in TUBE_COLOR_NAMES:
        return TUBE_COLOR_NAMES[name]
    if len(name) == 7 and name.startswith('#'):
        try:
            int(name[1:], 16)
            return name
        except ValueError:
            return None
    return None


class Card(tk.Frame):
    """白底、細邊框的卡片區塊"""
    def __init__(self, parent, padding=18, **kwargs):
        super().__init__(parent, bg=COLORS['card_bg'], highlightthickness=1,
                         highlightbackground=COLORS['card_border'], highlightcolor=COLORS['card_border'],
                         padx=padding, pady=padding, **kwargs)


class StepHeader(tk.Frame):
    """步驟標題：深色圓形編號 + 標題 + 右側提示"""
    def __init__(self, parent, number, title, font_family, hint=""):
        bg = parent.cget('bg')
        super().__init__(parent, bg=bg)
        circle = tk.Canvas(self, width=26, height=26, bg=bg, highlightthickness=0)
        circle.create_oval(1, 1, 25, 25, fill=COLORS['dark'], outline=COLORS['dark'])
        circle.create_text(13, 13, text=str(number), fill='white', font=(font_family, 10, 'bold'))
        circle.pack(side='left')
        tk.Label(self, text=title, bg=bg, fg=COLORS['text'],
                 font=(font_family, 13, 'bold')).pack(side='left', padx=(10, 0))
        if hint:
            tk.Label(self, text=hint, bg=bg, fg=COLORS['faint'],
                     font=(font_family, 10)).pack(side='right')


class Segmented(tk.Frame):
    """切換鈕（類似分段控制），選項綁定到 tk 變數"""
    def __init__(self, parent, variable, options, font_family, command=None, size=10,
                 container_bg=None, selected_bg='white', padx=14, pady=5):
        self.container_bg = container_bg or COLORS['seg_bg']
        self.selected_bg = selected_bg
        super().__init__(parent, bg=self.container_bg, padx=3, pady=3)
        self.variable = variable
        self.command = command
        self.font_family = font_family
        self.size = size
        self.labels = {}
        self.enabled = True
        for value, text in options:
            label = tk.Label(self, text=text, padx=padx, pady=pady, cursor='hand2')
            label.pack(side='left', padx=(0, 2))
            label.bind('<Button-1>', lambda event, v=value: self._select(v))
            self.labels[value] = label
        self.variable.trace_add('write', lambda *args: self._refresh())
        self._refresh()

    def _select(self, value):
        if not self.enabled:
            return
        if self.variable.get() != value:
            self.variable.set(value)
            if self.command:
                self.command()

    def _refresh(self):
        current = self.variable.get()
        for value, label in self.labels.items():
            if value == current:
                label.configure(bg=self.selected_bg, fg='#111827', font=(self.font_family, self.size, 'bold'))
            else:
                label.configure(bg=self.container_bg, fg='#4b5563', font=(self.font_family, self.size))


class StatusPill(tk.Label):
    """狀態標籤：綠色表示正常，紅色表示失敗，灰色表示處理中"""
    STYLES = {
        'ok': ('#ecfdf3', '#067647'),
        'error': ('#fef3f2', '#b42318'),
        'busy': ('#f2f4f7', '#344054'),
    }

    def __init__(self, parent, textvariable, font_family):
        super().__init__(parent, padx=14, pady=5, font=(font_family, 10, 'bold'))
        self.textvariable = textvariable
        textvariable.trace_add('write', lambda *args: self._refresh())
        self._refresh()

    def _refresh(self):
        text = self.textvariable.get()
        if '失敗' in text or '錯誤' in text or '未找到' in text:
            kind = 'error'
        elif '中...' in text or '請稍候' in text:
            kind = 'busy'
        else:
            kind = 'ok'
        bg, fg = self.STYLES[kind]
        self.configure(text=f"●  {text}", bg=bg, fg=fg)


class OrderList(tk.Frame):
    """單號清單：每列顯示單號、採檢管彩色標籤、張數與刪除鈕

    提供與 ttk.Treeview 類似的介面（insert / delete / get_children / item / selection / see），
    雙擊採檢管或張數可直接修改，修改或刪除後呼叫 on_change。
    """
    COLUMN_WIDTHS = (0.36, 0.10, 0.32, 0.14, 0.08)  # 單號、管色、採檢管、張數、刪除 的寬度比例

    def __init__(self, parent, tube_types, max_copies, font_family, on_change=None, on_error=None,
                 tube_colors=None):
        super().__init__(parent, bg=COLORS['card_bg'])
        self.tube_types = list(tube_types)
        self.tube_colors = dict(tube_colors or {})  # 採檢管名稱 -> 圓點顏色
        self.max_copies = max_copies
        self.font_family = font_family
        self.on_change = on_change
        self.on_error = on_error
        self.rows = {}        # item_id -> {'values': [...], 'frame': ..., 'cells': {...}}
        self.order = []       # item_id 依顯示順序
        self.selected = set()
        self.editor = None
        self._next_id = 0

        # 表頭
        head = tk.Frame(self, bg=COLORS['table_head_bg'], height=36)
        head.pack(fill='x')
        head.pack_propagate(False)
        for index, text in enumerate(("單號", "管色", "採檢管", "張數", "")):
            tk.Label(head, text=text, bg=COLORS['table_head_bg'], fg=COLORS['muted'], anchor='w',
                     font=(font_family, 10, 'bold')).place(relx=self._relx(index), rely=0.5, anchor='w', x=14)
        tk.Frame(self, bg=COLORS['divider'], height=1).pack(fill='x')

        # 可捲動的清單區
        body = tk.Frame(self, bg=COLORS['card_bg'])
        body.pack(fill='both', expand=True)
        self.canvas = tk.Canvas(body, bg=COLORS['card_bg'], highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(body, orient='vertical', command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.scrollbar.pack(side='right', fill='y')
        self.canvas.pack(side='left', fill='both', expand=True)
        self.inner = tk.Frame(self.canvas, bg=COLORS['card_bg'])
        self.inner_id = self.canvas.create_window(0, 0, window=self.inner, anchor='nw')
        self.inner.bind('<Configure>', lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all')))
        self.canvas.bind('<Configure>', lambda e: self.canvas.itemconfigure(self.inner_id, width=e.width))
        self.canvas.bind('<MouseWheel>', self._on_mousewheel)

    def _relx(self, column_index):
        return sum(self.COLUMN_WIDTHS[:column_index])

    def _on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-event.delta / 120) or (-1 if event.delta > 0 else 1), 'units')

    def _dot_color(self, tube):
        return self.tube_colors.get(tube) or DEFAULT_TUBE_COLOR

    # ---- 與 Treeview 相容的介面 ----
    def get_children(self):
        return tuple(self.order)

    def item(self, item_id, option=None, values=None):
        if values is not None:
            self.rows[item_id]['values'] = list(values)
            self._render_row(item_id)
            return None
        if option == 'values':
            return tuple(self.rows[item_id]['values'])
        return {'values': tuple(self.rows[item_id]['values'])}

    def selection(self):
        return tuple(i for i in self.order if i in self.selected)

    def selection_set(self, *item_ids):
        self.selected = set(item_ids)
        for i in self.order:
            self._render_row(i)

    def see(self, item_id):
        self.update_idletasks()
        if self.order and item_id in self.rows:
            fraction = self.order.index(item_id) / max(1, len(self.order))
            self.canvas.yview_moveto(fraction)

    def insert(self, parent, index, values):
        item_id = f"row{self._next_id}"
        self._next_id += 1
        frame = tk.Frame(self.inner, bg=COLORS['card_bg'], height=44)
        frame.pack(fill='x')
        frame.pack_propagate(False)
        self.rows[item_id] = {'values': list(values), 'frame': frame, 'cells': {}}
        self.order.append(item_id)
        self._build_row(item_id)
        return item_id

    def delete(self, *item_ids):
        self.close_editor()
        for item_id in item_ids:
            row = self.rows.pop(item_id, None)
            if row:
                row['frame'].destroy()
                self.order.remove(item_id)
                self.selected.discard(item_id)

    # ---- 列的建立與顯示 ----
    def _build_row(self, item_id):
        row = self.rows[item_id]
        frame = row['frame']
        f = self.font_family
        order_label = tk.Label(frame, font=(f, 11), anchor='w', fg=COLORS['text'])
        dot = tk.Canvas(frame, width=18, height=18, highlightthickness=0)
        dot.create_oval(2, 2, 16, 16, width=1, outline='#4b5563', tags='dot')
        chip = tk.Label(frame, font=(f, 11), anchor='w', fg=COLORS['text'])
        copies_label = tk.Label(frame, font=(f, 11), anchor='w', fg=COLORS['text'])
        remove = tk.Label(frame, text="✕", font=(f, 11), fg=COLORS['faint'], cursor='hand2')
        order_label.place(relx=self._relx(0), rely=0.5, anchor='w', x=14)
        dot.place(relx=self._relx(1), rely=0.5, anchor='w', x=16)
        chip.place(relx=self._relx(2), rely=0.5, anchor='w', x=14)
        copies_label.place(relx=self._relx(3), rely=0.5, anchor='w', x=14)
        remove.place(relx=self._relx(4), rely=0.5, anchor='w', x=14)
        tk.Frame(frame, bg=COLORS['row_border'], height=1).place(relx=0, rely=1.0, relwidth=1.0, anchor='sw')
        row['cells'] = {'order': order_label, 'dot': dot, 'chip': chip, 'copies': copies_label, 'remove': remove}

        for widget in (frame, order_label, dot, chip, copies_label):
            widget.bind('<Button-1>', lambda e, i=item_id: self._on_click(i, e))
            widget.bind('<MouseWheel>', self._on_mousewheel)
        frame.bind('<Double-1>', lambda e, i=item_id: self.start_edit(i, 'tube'))
        order_label.bind('<Double-1>', lambda e, i=item_id: self.start_edit(i, 'tube'))
        chip.bind('<Double-1>', lambda e, i=item_id: self.start_edit(i, 'tube'))
        dot.bind('<Double-1>', lambda e, i=item_id: self.start_edit(i, 'tube'))
        copies_label.bind('<Double-1>', lambda e, i=item_id: self.start_edit(i, 'copies'))
        remove.bind('<Button-1>', lambda e, i=item_id: self._remove_clicked(i))
        remove.bind('<Enter>', lambda e: e.widget.configure(fg='#b42318'))
        remove.bind('<Leave>', lambda e: e.widget.configure(fg=COLORS['faint']))
        self._render_row(item_id)

    def _render_row(self, item_id):
        row = self.rows[item_id]
        order_no, tube, copies = row['values']
        bg = COLORS['row_selected'] if item_id in self.selected else COLORS['card_bg']
        row['frame'].configure(bg=bg)
        row['cells']['order'].configure(text=order_no or "（無單號）", bg=bg,
                                        fg=COLORS['text'] if order_no else COLORS['faint'])
        row['cells']['dot'].configure(bg=bg)
        row['cells']['dot'].itemconfigure('dot', fill=self._dot_color(tube),
                                          state='hidden' if tube == NO_TUBE else 'normal')
        row['cells']['chip'].configure(text=tube, bg=bg)
        row['cells']['copies'].configure(text=str(copies), bg=bg)
        row['cells']['remove'].configure(bg=bg)

    def _on_click(self, item_id, event):
        self.close_editor()
        if event.state & 0x0004:  # Ctrl 多選
            self.selected.symmetric_difference_update({item_id})
        else:
            self.selected = {item_id}
        for i in self.order:
            self._render_row(i)
        self.focus_set()

    def _remove_clicked(self, item_id):
        self.delete(item_id)
        if self.on_change:
            self.on_change()

    # ---- 原地修改 ----
    def close_editor(self):
        if self.editor is not None:
            self.editor.destroy()
            self.editor = None

    def start_edit(self, item_id, field):
        """雙擊採檢管顯示下拉選單，雙擊張數顯示數字欄位"""
        self.close_editor()
        row = self.rows.get(item_id)
        if not row:
            return
        values = row['values']
        frame = row['frame']
        if field == 'tube':
            editor = ttk.Combobox(frame, values=self.tube_types, state='readonly', width=14)
            editor.set(values[1])
            editor.place(relx=self._relx(2), rely=0.5, anchor='w', x=8)
        else:
            editor = ttk.Spinbox(frame, from_=1, to=self.max_copies, width=4)
            editor.set(values[2])
            editor.place(relx=self._relx(3), rely=0.5, anchor='w', x=8)
        self.editor = editor
        editor.focus_set()

        def commit(event=None):
            if self.editor is not editor:
                return
            new_value = editor.get()
            if field == 'tube':
                values[1] = new_value
            else:
                try:
                    copies = int(str(new_value).strip())
                except ValueError:
                    copies = 0
                if not 1 <= copies <= self.max_copies:
                    self.close_editor()
                    if self.on_error:
                        self.on_error(f"張數必須為 1-{self.max_copies} 之間的整數")
                    return
                values[2] = copies
            self.close_editor()
            self._render_row(item_id)
            if self.on_change:
                self.on_change(edited=(item_id, values))

        def on_focus_out(event):
            # 下拉選單展開時焦點會移到選單上，這時不要關閉
            def check():
                focus = str(self.tk.call('focus'))
                if self.editor is editor and not focus.startswith(str(editor)):
                    commit()
            self.after(100, check)

        editor.bind('<Return>', commit)
        editor.bind('<Escape>', lambda event: self.close_editor())
        editor.bind('<FocusOut>', on_focus_out)
        if field == 'tube':
            editor.bind('<<ComboboxSelected>>', commit)

            def post_dropdown():
                try:
                    editor.tk.call('ttk::combobox::Post', editor)  # 直接展開選單
                except tk.TclError:
                    pass
            editor.after(10, post_dropdown)
        else:
            editor.selection_range(0, tk.END)
