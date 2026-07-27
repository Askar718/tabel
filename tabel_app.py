# -*- coding: utf-8 -*-
"""
Окно программы «Табель». Вся обработка — в tabel_convert.py, здесь только вид.

Скруглённые панели и кнопки рисуются через PIL со сглаживанием: у tkinter нет
антиалиасинга, и родные фигуры на канве выглядят ступенчато.

Запуск:  pythonw tabel_app.py [файл.xlsx]
"""

import os
import sys
import queue
import subprocess
import threading
import traceback
import tkinter as tk
from tkinter import filedialog, font as tkfont

from PIL import Image, ImageDraw, ImageFilter, ImageTk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import tabel_convert as core


# ------------------------------------------------------------------ палитра

BG = '#EDF1F7'
CARD = '#FFFFFF'
INK = '#1B2432'
BODY = '#43506A'
MUTED = '#6D7A8C'
LINE = '#DCE3ED'
NAVY = '#1F3864'
NAVY2 = '#2C5185'
ACCENT = '#2F5597'
ACCENT_HOT = '#3C69B4'
GREEN = '#217346'
GREEN_HOT = '#2A8A55'
AMBER = '#B7791F'
RED = '#C0392B'
SOFT = '#E4EBF6'
SOFT_HOT = '#D5E0F1'

LEVEL_STYLE = {1: ('Важное', RED, '#FDECEA'),
               2: ('Среднее', AMBER, '#FDF4E3'),
               3: ('Мелочь', ACCENT, '#EAF0FA')}

DIR = os.path.dirname(os.path.abspath(__file__))
ICON = os.path.join(DIR, 'tabel.ico')
SS = 4          # кратность суперсэмплинга при отрисовке фигур


def spaced(n):
    return f'{n:,.0f}'.replace(',', ' ')


# ------------------------------------------------------- отрисовка фигур

_cache = {}


def panel(w, h, r, fill, outline=None, shadow=0, pad=0):
    """Скруглённый прямоугольник как картинка. pad — поле вокруг под тень."""
    key = (w, h, r, fill, outline, shadow, pad)
    if key in _cache:
        return _cache[key]

    W, H = w + pad * 2, h + pad * 2
    img = Image.new('RGBA', (W * SS, H * SS), (0, 0, 0, 0))
    box = [pad * SS, pad * SS, (pad + w) * SS - 1, (pad + h) * SS - 1]

    if shadow and pad:
        sh = Image.new('RGBA', img.size, (0, 0, 0, 0))
        ImageDraw.Draw(sh).rounded_rectangle(
            [box[0], box[1] + shadow * SS, box[2], box[3] + shadow * SS],
            radius=r * SS, fill=(31, 45, 70, 38))
        sh = sh.filter(ImageFilter.GaussianBlur(pad * SS * 0.45))
        img = Image.alpha_composite(img, sh)

    ImageDraw.Draw(img).rounded_rectangle(
        box, radius=r * SS, fill=fill,
        outline=outline, width=SS if outline else 0)

    photo = ImageTk.PhotoImage(img.resize((W, H), Image.LANCZOS))
    _cache[key] = photo
    return photo


def gradient(w, h, c1, c2):
    """Горизонтальный градиент для шапки."""
    key = ('grad', w, h, c1, c2)
    if key in _cache:
        return _cache[key]
    img = Image.new('RGB', (w, h))
    d = ImageDraw.Draw(img)
    r1, g1, b1 = Image.new('RGB', (1, 1), c1).getpixel((0, 0))
    r2, g2, b2 = Image.new('RGB', (1, 1), c2).getpixel((0, 0))
    for x in range(w):
        t = x / max(w - 1, 1)
        d.line([(x, 0), (x, h)], fill=(int(r1 + (r2 - r1) * t),
                                       int(g1 + (g2 - g1) * t),
                                       int(b1 + (b2 - b1) * t)))
    photo = ImageTk.PhotoImage(img)
    _cache[key] = photo
    return photo


# ------------------------------------------------------------------ виджеты

class Button(tk.Canvas):
    """Кнопка-пилюля с подсветкой под курсором."""

    KINDS = {
        'primary':   (GREEN, GREEN_HOT, '#FFFFFF', None),
        'accent':    (ACCENT, ACCENT_HOT, '#FFFFFF', None),
        'secondary': (SOFT, SOFT_HOT, ACCENT, None),
        'ghost':     (CARD, '#F2F6FC', MUTED, LINE),
    }

    def __init__(self, parent, text, command, kind='accent',
                 width=190, height=44, bg=None, size=11):
        face, hot, fg, edge = self.KINDS[kind]
        super().__init__(parent, width=width, height=height, highlightthickness=0,
                         bd=0, bg=bg or parent['bg'], cursor='hand2')
        self.command = command
        r = height // 2
        self._face = panel(width, height, r, face, outline=edge)
        self._hot = panel(width, height, r, hot, outline=edge)
        self._bg_item = self.create_image(0, 0, anchor='nw', image=self._face)
        self._label = self.create_text(width / 2, height / 2, text=text, fill=fg,
                                       font=('Segoe UI Semibold', size))
        self.bind('<Enter>', lambda e: self.itemconfig(self._bg_item, image=self._hot))
        self.bind('<Leave>', lambda e: self.itemconfig(self._bg_item, image=self._face))
        self.bind('<Button-1>', lambda e: self.move(self._label, 0, 1))
        self.bind('<ButtonRelease-1>', self._release)

    def _release(self, _):
        self.move(self._label, 0, -1)
        if self.command:
            self.command()


class Card(tk.Canvas):
    """Плитка со значением: подпись, крупное число, уточнение."""

    def __init__(self, parent, title, value, note='', accent=INK,
                 width=216, height=104):
        pad = 12
        super().__init__(parent, width=width + pad * 2, height=height + pad * 2,
                         highlightthickness=0, bd=0, bg=parent['bg'])
        self._img = panel(width, height, 14, CARD, outline=LINE, shadow=3, pad=pad)
        self.create_image(0, 0, anchor='nw', image=self._img)
        x = pad + 20
        self.create_text(x, pad + 26, text=title.upper(), anchor='w', fill=MUTED,
                         font=('Segoe UI Semibold', 8))
        self.create_text(x, pad + 58, text=value, anchor='w', fill=accent,
                         font=('Segoe UI Semibold', 23))
        if note:
            self.create_text(x, pad + 86, text=note, anchor='w', fill=MUTED,
                             font=('Segoe UI', 9))


class Segmented(tk.Canvas):
    """Переключатель фильтра: Все / Важные / Средние / Мелочи."""

    def __init__(self, parent, options, command, width=320, height=34):
        super().__init__(parent, width=width, height=height, highlightthickness=0,
                         bd=0, bg=parent['bg'], cursor='hand2')
        self.options, self.command, self.active = options, command, 0
        self._track = panel(width, height, height // 2, SOFT)
        self.create_image(0, 0, anchor='nw', image=self._track)

        self.seg_w = width / len(options)
        pw, ph = int(self.seg_w) - 6, height - 6
        self._pill_img = panel(pw, ph, ph // 2, CARD, shadow=1, pad=4)
        self._pill = self.create_image(3 - 4, 3 - 4, anchor='nw', image=self._pill_img)

        self._texts = [
            self.create_text(self.seg_w * (i + .5), height / 2, text=label,
                             fill=ACCENT if i == 0 else MUTED,
                             font=('Segoe UI Semibold', 9))
            for i, (label, _) in enumerate(options)]
        self.bind('<Button-1>', self._click)

    def _click(self, ev):
        i = min(int(ev.x // self.seg_w), len(self.options) - 1)
        if i == self.active:
            return
        self.active = i
        self.coords(self._pill, self.seg_w * i + 3 - 4, 3 - 4)
        for j, t in enumerate(self._texts):
            self.itemconfig(t, fill=ACCENT if j == i else MUTED)
        self.command(self.options[i][1])


class Scroller(tk.Frame):
    """Прокручиваемая колонкой область; полоса появляется только при нужде."""

    def __init__(self, parent, bg=CARD):
        super().__init__(parent, bg=bg, highlightthickness=0)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.bar = tk.Scrollbar(self, orient='vertical', command=self.canvas.yview,
                                width=12, troughcolor=bg, bd=0, relief='flat',
                                activebackground=MUTED, bg=LINE)
        self.canvas.configure(yscrollcommand=self._sync)
        self.body = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.body, anchor='nw')

        self.canvas.pack(side='left', fill='both', expand=True)
        self.body.bind('<Configure>', lambda e: self.canvas.configure(
            scrollregion=self.canvas.bbox('all')))
        self.canvas.bind('<Configure>',
                         lambda e: self.canvas.itemconfig(self._win, width=e.width))
        self.canvas.bind('<Enter>', lambda e: self._wheel_on(True))
        self.canvas.bind('<Leave>', lambda e: self._wheel_on(False))

    def _wheel_on(self, on):
        if on:
            self.bind_all('<MouseWheel>', self._wheel)
        else:
            self.unbind_all('<MouseWheel>')

    def _sync(self, lo, hi):
        if float(lo) <= 0.0 and float(hi) >= 1.0:
            self.bar.pack_forget()
        else:
            self.bar.pack(side='right', fill='y')
        self.bar.set(lo, hi)

    def _wheel(self, ev):
        try:
            self.canvas.yview_scroll(int(-ev.delta / 120), 'units')
        except tk.TclError:
            pass

    def clear(self):
        self.canvas.yview_moveto(0)
        for w in self.body.winfo_children():
            w.destroy()

    def refresh(self):
        """Пересчитать область прокрутки — иначе полоса не появится после наполнения."""
        self.canvas.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))
        self._sync(*self.canvas.yview())


# ------------------------------------------------------------------ окно

class App(tk.Tk):

    def __init__(self, start_file=None):
        super().__init__()
        self.title('Табель')
        self.configure(bg=BG)
        self.minsize(900, 640)
        self._center(1020, 730)
        if os.path.exists(ICON):
            try:
                self.iconbitmap(ICON)
            except tk.TclError:
                pass
        for name in ('TkDefaultFont', 'TkTextFont', 'TkMenuFont'):
            tkfont.nametofont(name).configure(family='Segoe UI', size=10)

        self.result = None
        self._queue = queue.Queue()
        self._dots = None
        self._build_header()
        self.body = tk.Frame(self, bg=BG)
        self.body.pack(fill='both', expand=True)

        if start_file:
            self.after(60, lambda: self.process(start_file))
        else:
            self.show_start()

    def _center(self, w, h):
        x = (self.winfo_screenwidth() - w) // 2
        y = max(0, (self.winfo_screenheight() - h) // 2 - 30)
        self.geometry(f'{w}x{h}+{x}+{y}')

    def _build_header(self):
        self.head = tk.Canvas(self, height=94, bg=NAVY, highlightthickness=0, bd=0)
        self.head.pack(fill='x')
        self._grad = self.head.create_image(0, 0, anchor='nw')
        self.head.create_text(36, 36, text='Табель', anchor='w', fill='#FFFFFF',
                              font=('Segoe UI Semibold', 21))
        self.head.create_text(37, 66, anchor='w', fill='#9FB2D4', font=('Segoe UI', 10),
                              text='Присланный файл — в единый формат, '
                                   'с проверкой и сводкой')
        self.head.bind('<Configure>', self._paint_header)

    def _paint_header(self, ev):
        img = gradient(max(ev.width, 1), 94, NAVY, NAVY2)
        self._grad_img = img
        self.head.itemconfig(self._grad, image=img)
        self.head.tag_lower(self._grad)

    def _clear(self):
        self._dots = None
        for w in self.body.winfo_children():
            w.destroy()

    # ---------------------------------------------------------- экран старта

    def show_start(self):
        self._clear()
        wrap = tk.Frame(self.body, bg=BG)
        wrap.pack(expand=True)

        W, H, pad = 580, 318, 16
        cv = tk.Canvas(wrap, width=W + pad * 2, height=H + pad * 2, bg=BG,
                       highlightthickness=0, bd=0)
        cv.pack()
        cv._img = panel(W, H, 18, CARD, outline=LINE, shadow=4, pad=pad)
        cv.create_image(0, 0, anchor='nw', image=cv._img)

        cx = pad + W // 2
        cv._sheet = panel(96, 116, 12, '#F2F6FC', outline='#E1E8F3')
        cv.create_image(cx - 48, pad + 40, anchor='nw', image=cv._sheet)
        cv._bar = panel(60, 11, 5, NAVY)
        cv.create_image(cx - 30, pad + 58, anchor='nw', image=cv._bar)
        cv._cell = panel(12, 12, 3, '#CBD6E8')
        for r in range(3):
            for c in range(4):
                cv.create_image(cx - 30 + c * 16, pad + 82 + r * 17,
                                anchor='nw', image=cv._cell)

        cv.create_text(cx, pad + 190, text='Выберите присланный табель', fill=INK,
                       font=('Segoe UI Semibold', 14))
        cv.create_text(cx, pad + 216, fill=MUTED, font=('Segoe UI', 10),
                       text='Файл Excel в любом виде — программа разберётся сама')

        btn = Button(cv, 'Выбрать файл', self.pick_file, kind='primary',
                     width=212, height=46, bg=CARD)
        cv.create_window(cx, pad + 262, window=btn)

        tk.Label(wrap, bg=BG, fg=MUTED, font=('Segoe UI', 9),
                 text='Файл можно перетащить прямо на ярлык программы').pack(pady=(14, 0))

    # ------------------------------------------------------ экран обработки

    def show_busy(self, filename):
        self._clear()
        wrap = tk.Frame(self.body, bg=BG)
        wrap.pack(expand=True)
        tk.Label(wrap, text='Обрабатываю', bg=BG, fg=INK,
                 font=('Segoe UI Semibold', 15)).pack()
        tk.Label(wrap, text=filename, bg=BG, fg=MUTED,
                 font=('Segoe UI', 10)).pack(pady=(6, 24))

        self._dots = tk.Canvas(wrap, width=118, height=14, bg=BG,
                               highlightthickness=0, bd=0)
        self._dots.pack()
        self._dot_items = [self._dots.create_oval(24 * i + 3, 3, 24 * i + 12, 12,
                                                  fill=LINE, outline='')
                           for i in range(5)]
        self._dot_step = 0
        self._animate()

    def _animate(self):
        if self._dots is None:
            return
        try:
            for i, item in enumerate(self._dot_items):
                self._dots.itemconfig(
                    item, fill=ACCENT if i == self._dot_step % 5 else LINE)
        except tk.TclError:
            return
        self._dot_step += 1
        self.after(170, self._animate)

    # ------------------------------------------------------- экран результата

    def show_result(self, res):
        self.result = res
        self._clear()
        problems = res['problems']
        high = sum(1 for p in problems if p[0] == 1)
        dev = res['hours'] - res['norm_total']

        # нижнюю панель кладём первой, иначе растянутый список съедает её место
        foot = tk.Frame(self.body, bg=BG)
        foot.pack(side='bottom', fill='x', padx=32, pady=(4, 16))

        page = tk.Frame(self.body, bg=BG)
        page.pack(fill='both', expand=True, padx=30, pady=(16, 0))

        top = tk.Frame(page, bg=BG)
        top.pack(fill='x', padx=12)
        tk.Label(top, bg=BG, fg=INK, font=('Segoe UI Semibold', 17),
                 text=f'{core.MONTH_NAME[res["month"]].capitalize()} {res["year"]}'
                 ).pack(side='left')
        tk.Label(top, bg=BG, fg=MUTED, font=('Segoe UI', 10),
                 text='   ·   ' + os.path.basename(res['source'])).pack(side='left')

        cards = tk.Frame(page, bg=BG)
        cards.pack(fill='x', pady=(8, 0))
        tiles = [
            ('Сотрудников', str(res['employees']), 'строк с ФИО в файле', INK),
            ('Отработано', spaced(res['hours']) + ' ч',
             f'{spaced(res["days"])} человеко-дней', INK),
            ('К норме месяца', ('+' if dev > 0 else '') + spaced(dev) + ' ч',
             f'норма {spaced(res["norm_total"])} ч',
             GREEN if dev > 0 else RED if dev < 0 else INK),
            ('Замечаний', str(len(problems)),
             f'важных — {high}' if high else 'важных нет',
             RED if high else GREEN),
        ]
        for t, v, n, c in tiles:
            Card(cards, t, v, n, accent=c).pack(side='left', expand=True)

        block = tk.Frame(page, bg=BG)
        block.pack(fill='both', expand=True, pady=(10, 0))

        bar = tk.Frame(block, bg=BG)
        bar.pack(fill='x', padx=12)
        tk.Label(bar, text='Что проверить в исходнике', bg=BG, fg=INK,
                 font=('Segoe UI Semibold', 12)).pack(side='left')
        Segmented(bar, [('Все', None), ('Важные', 1), ('Средние', 2), ('Мелочи', 3)],
                  self.set_filter, width=300).pack(side='right')

        shell = tk.Frame(block, bg=LINE)
        shell.pack(fill='both', expand=True, pady=(10, 0), padx=12)
        self.scroller = Scroller(shell)
        self.scroller.pack(fill='both', expand=True, padx=1, pady=1)
        self.render_problems(None)

        Button(foot, 'Открыть табель', self.open_result, kind='primary',
               width=186, bg=BG).pack(side='left')
        Button(foot, 'Показать в папке', self.reveal, kind='secondary',
               width=178, bg=BG).pack(side='left', padx=10)
        Button(foot, 'Другой файл', self.pick_file, kind='ghost',
               width=148, bg=BG).pack(side='left')
        tk.Label(foot, bg=BG, fg=MUTED, font=('Segoe UI', 9),
                 text=os.path.basename(res['out'])).pack(side='right')

    def set_filter(self, level):
        self.render_problems(level)

    def render_problems(self, level):
        self.scroller.clear()
        items = [p for p in self.result['problems'] if level is None or p[0] == level]
        body = self.scroller.body

        if not items:
            tk.Label(body, bg=CARD, fg=MUTED, font=('Segoe UI', 10), pady=44,
                     text='Здесь пусто' if level else
                          'Замечаний нет — файл пришёл чистым').pack(fill='x')
            return

        for i, (lvl, who, where, what) in enumerate(items):
            label, color, tint = LEVEL_STYLE[lvl]
            row = tk.Frame(body, bg=CARD)
            row.pack(fill='x')
            tk.Frame(row, bg=color, width=4).pack(side='left', fill='y')

            pad = tk.Frame(row, bg=CARD)
            pad.pack(side='left', fill='both', expand=True, padx=16, pady=11)

            line = tk.Frame(pad, bg=CARD)
            line.pack(fill='x')
            tk.Label(line, text=label, bg=tint, fg=color, padx=8, pady=1,
                     font=('Segoe UI Semibold', 8)).pack(side='left')
            tk.Label(line, text=who, bg=CARD, fg=INK,
                     font=('Segoe UI Semibold', 10)).pack(side='left', padx=(10, 0))
            tk.Label(line, text='·  ' + where, bg=CARD, fg=MUTED,
                     font=('Segoe UI', 9)).pack(side='left', padx=(8, 0))

            text = tk.Label(pad, text=what, bg=CARD, fg=BODY, justify='left',
                            anchor='w', font=('Segoe UI', 9))
            text.pack(fill='x', pady=(3, 0))
            pad.bind('<Configure>',
                     lambda e, t=text: t.configure(wraplength=max(240, e.width - 8)))

            if i < len(items) - 1:
                tk.Frame(body, bg='#EFF3F9', height=1).pack(fill='x')

        self.scroller.refresh()

    # ------------------------------------------------------------- действия

    def pick_file(self):
        start = os.path.join(os.path.expanduser('~'), 'Downloads')
        path = filedialog.askopenfilename(
            title='Выберите присланный табель', parent=self,
            initialdir=start if os.path.isdir(start) else None,
            filetypes=[('Книга Excel', '*.xlsx *.xlsm'), ('Все файлы', '*.*')])
        if path:
            self.process(path)

    def process(self, path):
        if not os.path.isfile(path):
            self.show_error('Файл не найден', path)
            return
        self.show_busy(os.path.basename(path))

        def work():
            try:
                self._queue.put(('ok', core.convert(path), None))
            except SystemExit as e:
                self._queue.put(('err', str(e), None))
            except Exception as e:
                self._queue.put(('err', f'{type(e).__name__}: {e}',
                                 traceback.format_exc()))

        threading.Thread(target=work, daemon=True).start()
        self.after(90, self._poll)

    def _poll(self):
        """Забираем итог рабочего потока в главном — трогать tkinter можно только здесь."""
        try:
            kind, payload, details = self._queue.get_nowait()
        except queue.Empty:
            self.after(90, self._poll)
            return
        if kind == 'ok':
            self.show_result(payload)
        else:
            self.show_error('Не получилось', payload, details)

    def show_error(self, title, message, details=None):
        self._clear()
        wrap = tk.Frame(self.body, bg=BG)
        wrap.pack(expand=True, padx=40)

        cv = tk.Canvas(wrap, width=64, height=64, bg=BG, highlightthickness=0, bd=0)
        cv.pack()
        cv._img = panel(60, 60, 30, '#FDECEA')
        cv.create_image(2, 2, anchor='nw', image=cv._img)
        cv.create_text(32, 33, text='!', fill=RED, font=('Segoe UI Semibold', 26))

        tk.Label(wrap, text=title, bg=BG, fg=INK,
                 font=('Segoe UI Semibold', 15)).pack(pady=(14, 8))
        tk.Label(wrap, text=message, bg=BG, fg=MUTED, font=('Segoe UI', 10),
                 wraplength=620, justify='center').pack()

        if details:
            box = tk.Text(wrap, height=8, width=86, bg='#F6F8FC', fg=MUTED, bd=0,
                          font=('Consolas', 8), wrap='word', padx=10, pady=8)
            box.insert('1.0', details)
            box.configure(state='disabled')
            box.pack(pady=(16, 0))

        Button(wrap, 'Выбрать другой файл', self.pick_file, kind='accent',
               width=220, bg=BG).pack(pady=22)

    def open_result(self):
        if self.result:
            try:
                os.startfile(self.result['out'])
            except OSError as e:
                self.show_error('Не удалось открыть файл', str(e))

    def reveal(self):
        if self.result:
            subprocess.Popen(['explorer', '/select,',
                              os.path.normpath(self.result['out'])])


def run(start_file=None):
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App(start_file).mainloop()


if __name__ == '__main__':
    run(sys.argv[1] if len(sys.argv) > 1 else None)
