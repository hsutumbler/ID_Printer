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

# 備註下拉選單中「沒有備註」的選項
NO_NOTE = "（無）"

# 管子備註的字數上限（標籤一列放得下的字數）
MAX_NOTE_LENGTH = 10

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


class NoteCombobox(ttk.Combobox):
    """管子備註欄位：可從下拉選單選常用備註，也可自行輸入（限 10 字）"""
    def __init__(self, parent, note_options, **kwargs):
        self.variable = tk.StringVar(parent)
        super().__init__(parent, textvariable=self.variable, values=[NO_NOTE] + list(note_options), **kwargs)
        self.variable.trace_add('write', self._limit_length)
        self.bind('<<ComboboxSelected>>', self._on_selected)

    def _limit_length(self, *args):
        text = self.variable.get()
        if len(text) > MAX_NOTE_LENGTH:
            self.variable.set(text[:MAX_NOTE_LENGTH])

    def _on_selected(self, event):
        if self.variable.get() == NO_NOTE:
            self.variable.set("")
        self.selection_clear()

    def value(self):
        return self.variable.get().strip()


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
    """單號清單：每列顯示單號、管色、採檢管、備註、張數與刪除鈕

    提供與 ttk.Treeview 類似的介面（insert / delete / get_children / item / selection / see）。
    點一下任一列，該列的單號、採檢管、備註、張數會直接變成可修改的欄位；
    按 Enter、選好下拉選單或點到別處即儲存，按 Esc 取消。
    """
    COLUMNS = ("單號", "管色", "採檢管", "備註", "張數", "")
    COLUMN_WIDTHS = (0.21, 0.065, 0.22, 0.295, 0.155, 0.055)  # 各欄的寬度比例
    # 可修改的欄位 -> 所在欄；values 的順序也相同
    FIELDS = {'order': 0, 'tube': 2, 'note': 3, 'copies': 4}

    def __init__(self, parent, tube_types, note_options, max_copies, font_family, on_change=None,
                 on_error=None, on_edit_done=None, validate_order=None, tube_colors=None):
        """
        on_change(edited=None): 清單內容改變；修改時 edited 為 (item_id, values)，刪除或修改中為 None
        on_error(title, message): 修改的內容不正確
        on_edit_done(): 按 Enter 或選好下拉選單而結束修改（讓游標回到掃描欄位）
        validate_order(order_no, item_id): 檢查單號，正確時回傳 None，錯誤時回傳 (title, message)
        """
        super().__init__(parent, bg=COLORS['card_bg'])
        self.tube_types = list(tube_types)
        self.note_options = list(note_options)
        self.tube_colors = dict(tube_colors or {})  # 採檢管名稱 -> 圓點顏色
        self.max_copies = max_copies
        self.font_family = font_family
        self.on_change = on_change
        self.on_error = on_error
        self.on_edit_done = on_edit_done
        self.validate_order = validate_order
        self.rows = {}        # item_id -> {'values': [單號, 採檢管, 備註, 張數], 'frame': ..., 'cells': {...}}
        self.order = []       # item_id 依顯示順序
        self.selected = set()
        self.editing = None   # 正在修改的 item_id
        self.editors = {}     # 欄位名稱 -> 編輯元件
        self._showing_error = False
        self._next_id = 0

        # 表頭
        head = tk.Frame(self, bg=COLORS['table_head_bg'], height=36)
        head.pack(fill='x')
        head.pack_propagate(False)
        # 右側留出捲軸的寬度，讓表頭與下方各欄對齊
        head_columns = tk.Frame(head, bg=COLORS['table_head_bg'])
        for index, text in enumerate(self.COLUMNS):
            tk.Label(head_columns, text=text, bg=COLORS['table_head_bg'], fg=COLORS['muted'], anchor='w',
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
        head_columns.pack(fill='both', expand=True, padx=(0, self.scrollbar.winfo_reqwidth()))
        self.inner = tk.Frame(self.canvas, bg=COLORS['card_bg'])
        self.inner_id = self.canvas.create_window(0, 0, window=self.inner, anchor='nw')
        self.inner.bind('<Configure>', lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all')))
        self.canvas.bind('<Configure>', lambda e: self.canvas.itemconfigure(self.inner_id, width=e.width))
        self.canvas.bind('<MouseWheel>', self._on_mousewheel)
        self.canvas.bind('<Button-1>', lambda e: self.commit_edit())  # 點清單空白處即儲存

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
        if self.editing in item_ids:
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
        dot = tk.Canvas(frame, width=18, height=18, highlightthickness=0)
        dot.create_oval(2, 2, 16, 16, width=1, outline='#4b5563', tags='dot')
        dot.place(relx=self._relx(1), rely=0.5, anchor='w', x=16)
        cells = {'dot': dot}
        for field, column in self.FIELDS.items():
            weight = 'bold' if field == 'note' else 'normal'
            label = tk.Label(frame, font=(f, 11, weight), anchor='w', fg=COLORS['text'])
            label.place(relx=self._relx(column), rely=0.5, anchor='w', x=14)
            cells[field] = label
        remove = tk.Label(frame, text="✕", font=(f, 11), fg=COLORS['faint'], cursor='hand2')
        remove.place(relx=self._relx(5), rely=0.5, anchor='w', x=14)
        cells['remove'] = remove
        tk.Frame(frame, bg=COLORS['row_border'], height=1).place(relx=0, rely=1.0, relwidth=1.0, anchor='sw')
        row['cells'] = cells

        for widget in (frame, dot, *(cells[field] for field in self.FIELDS)):
            widget.bind('<Button-1>', lambda e, i=item_id: self._on_click(i, e))
            widget.bind('<MouseWheel>', self._on_mousewheel)
        remove.bind('<Button-1>', lambda e, i=item_id: self._remove_clicked(i))
        remove.bind('<Enter>', lambda e: e.widget.configure(fg='#b42318'))
        remove.bind('<Leave>', lambda e: e.widget.configure(fg=COLORS['faint']))
        self._render_row(item_id)

    def _render_row(self, item_id):
        row = self.rows[item_id]
        order_no, tube, note, copies = row['values']
        cells = row['cells']
        bg = COLORS['row_selected'] if item_id in self.selected else COLORS['card_bg']
        row['frame'].configure(bg=bg)
        cells['order'].configure(text=order_no or "（無單號）", fg=COLORS['text'] if order_no else COLORS['faint'])
        cells['tube'].configure(text=tube)
        cells['note'].configure(text=note)
        cells['copies'].configure(text=str(copies))
        for widget in cells.values():
            widget.configure(bg=bg)
        self._show_dot(item_id, tube)

    def _show_dot(self, item_id, tube):
        self.rows[item_id]['cells']['dot'].itemconfigure(
            'dot', fill=self._dot_color(tube), state='hidden' if tube == NO_TUBE else 'normal')

    def _field_at(self, item_id, event):
        """點擊位置所在的欄位；點在管色上視為採檢管，點在最右邊視為張數"""
        frame = self.rows[item_id]['frame']
        x = (event.x_root - frame.winfo_rootx()) / max(1, frame.winfo_width())
        if x < self._relx(1):
            return 'order'
        if x < self._relx(3):
            return 'tube'
        return 'note' if x < self._relx(4) else 'copies'

    def _on_click(self, item_id, event):
        field = self._field_at(item_id, event)
        if not self.commit_edit():
            return
        if event.state & 0x0004:  # Ctrl 多選
            self.selection_set(*(self.selected ^ {item_id}))
            self.focus_set()
        else:
            self.start_edit(item_id, field)

    def _remove_clicked(self, item_id):
        # 刪除別列時，先儲存正在修改的那一列
        if self.editing != item_id and not self.commit_edit():
            return
        self.delete(item_id)
        if self.on_change:
            self.on_change()

    # ---- 原地修改 ----
    def total_copies(self):
        """清單的總張數（修改中的張數正確時，以修改中的為準）"""
        total = 0
        for item_id in self.order:
            copies = self.rows[item_id]['values'][3]
            if item_id == self.editing:
                copies = self._edited_copies() or copies
            total += int(copies)
        return total

    def _edited_copies(self):
        """修改中的張數，不正確時回傳 None"""
        try:
            copies = int(self.editors['copies'].get().strip())
        except ValueError:
            return None
        return copies if 1 <= copies <= self.max_copies else None

    def close_editor(self):
        """結束修改，不儲存"""
        item_id, self.editing = self.editing, None
        editors, self.editors = self.editors, {}
        for editor in editors.values():
            editor.destroy()
        if item_id in self.rows:
            self._render_row(item_id)

    def cancel_edit(self):
        """按 Esc：放棄修改，恢復原本的內容"""
        self.close_editor()
        if self.on_change:
            self.on_change()
        if self.on_edit_done:
            self.on_edit_done()

    def start_edit(self, item_id, field='order'):
        """將整列變成可修改的欄位，游標放在 field 欄"""
        if not self.commit_edit():
            return
        row = self.rows.get(item_id)
        if not row:
            return
        self.selection_set(item_id)
        frame = row['frame']
        order_no, tube, note, copies = row['values']
        entry_font = (self.font_family, 11)

        order_entry = ttk.Entry(frame, font=entry_font, width=1)
        order_entry.insert(0, order_no)
        tube_combo = ttk.Combobox(frame, values=self.tube_types, state='readonly', font=entry_font, width=1)
        tube_combo.set(tube)
        note_combo = NoteCombobox(frame, self.note_options, font=entry_font, width=1)
        note_combo.variable.set(note)
        copies_var = tk.StringVar(frame, value=str(copies))
        copies_spin = ttk.Spinbox(frame, from_=1, to=self.max_copies, textvariable=copies_var,
                                  font=entry_font, width=1)
        copies_spin.variable = copies_var  # 保留參考，避免變數被回收

        self.editing = item_id
        self.editors = {'order': order_entry, 'tube': tube_combo, 'note': note_combo, 'copies': copies_spin}
        for name, editor in self.editors.items():
            column = self.FIELDS[name]
            editor.place(relx=self._relx(column), rely=0.5, anchor='w', x=5,
                         relwidth=self.COLUMN_WIDTHS[column], width=-10)
            editor.bind('<Return>', lambda e: self._finish_edit())
            editor.bind('<KP_Enter>', lambda e: self._finish_edit())
            editor.bind('<Escape>', lambda e: self.cancel_edit())
            editor.bind('<FocusOut>', lambda e, i=item_id: self.after(100, self._commit_if_left, i))
        # 選好下拉選單就儲存，游標回到掃描欄位，避免下一張條碼掃進清單的欄位
        for combo in (tube_combo, note_combo):
            combo.bind('<<ComboboxSelected>>', lambda e: self.after_idle(self._finish_edit), add='+')
        copies_var.trace_add('write', lambda *args: self.on_change and self.on_change())

        self._focus_editor(field)
        if field == 'tube':
            self.after(10, self._post_tube_dropdown, tube_combo)

    def _focus_editor(self, field):
        editor = self.editors[field]
        editor.focus_set()
        if field != 'tube':
            editor.selection_range(0, tk.END)
            editor.icursor(tk.END)

    def _post_tube_dropdown(self, combo):
        if self.editors.get('tube') is combo:
            try:
                self.tk.call('ttk::combobox::Post', combo)  # 直接展開選單
            except tk.TclError:
                pass

    def _finish_edit(self):
        if self.editing is not None and self.commit_edit() and self.on_edit_done:
            self.on_edit_done()

    def _commit_if_left(self, item_id):
        """游標離開正在修改的那一列時儲存（在同一列的欄位間移動、展開選單或切換視窗時不算離開）"""
        if self.editing != item_id or self._showing_error:
            return
        focus = str(self.tk.call('focus'))
        if focus and not any(focus.startswith(str(editor)) for editor in self.editors.values()):
            self.commit_edit()

    def commit_edit(self):
        """儲存正在修改的列。沒有在修改或儲存成功回傳 True；內容不正確時顯示訊息、留在原欄位並回傳 False"""
        if self.editing is None:
            return True
        if self._showing_error:
            return False
        item_id = self.editing
        order_no = self.editors['order'].get().strip().upper()
        copies = self._edited_copies()

        field, error = 'order', self.validate_order(order_no, item_id) if self.validate_order else None
        if not error and copies is None:
            field, error = 'copies', ("張數錯誤", f"張數必須為 1-{self.max_copies} 之間的整數")
        if error:
            self._showing_error = True
            try:
                if self.on_error:
                    self.on_error(*error)
            finally:
                self._showing_error = False
            if self.editing == item_id:
                self._focus_editor(field)
            return False

        values = [order_no, self.editors['tube'].get(), self.editors['note'].value(), copies]
        changed = values != self.rows[item_id]['values']
        self.rows[item_id]['values'] = values
        self.close_editor()
        if changed and self.on_change:
            self.on_change(edited=(item_id, values))
        return True
