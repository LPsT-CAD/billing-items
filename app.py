# -*- coding: utf-8 -*-
"""請款項次計算：CAD 單線圖 PDF（＋手寫掃描檔）→ 項次數量 → Excel"""
import ctypes
import os
import shutil
import sys
import threading
import tkinter as tk
import tkinter.font as tkfont
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

import cv2
import numpy as np
import pymupdf
from PIL import Image, ImageDraw, ImageFont, ImageTk
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import reader
import rules
import scan
from updater import UpdateMixin
from version import VERSION_TEXT

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _Tk = TkinterDnD.Tk
except ImportError:
    DND_FILES, _Tk = None, tk.Tk

HERE = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent
BUNDLE = Path(getattr(sys, '_MEIPASS', HERE))
FONT = ('Microsoft JhengHei UI', 11)
NEED = ('盤前', '盤後', 'NG', 'BA', 'SG')
BLUE, GREEN, ORANGE, RED, GREY, BG = '#1F6FEB', '#1A7F37', '#E8710A', '#D32F2F', '#6B7280', '#F5F7FA'
CODE_BG = '#DCE9FF'       # 程式算的項次加淺藍底，和手寫的藍字分開


MINE = Path(os.environ.get('APPDATA', Path.home())) / 'billing-items' / '對照表.xlsx'


def default_book():
    """對照表是內部資料，不包在 exe 裡。先找程式旁邊的，再找這台電腦上次選過的。"""
    beside = [HERE / '對照表.xlsx'] + ([] if getattr(sys, 'frozen', False) else [HERE.parent / '對照表.xlsx'])   # 原始碼放在「程式」裡，表在上一層
    return next((p for p in beside + [MINE] if p.exists()), None)


def book_name():
    """上次選的檔名。存的時候一律叫 對照表.xlsx，所以另外記原本的名字（兩份合約才分得出來）。"""
    p = default_book()
    try:
        name, stamp = MINE.with_name('目前對照表.txt').read_text(encoding='utf-8').split('\n')[:2]
        if p and str(p.stat().st_size) == stamp:      # 檔案被換掉就不能再用舊名字
            return name
    except (OSError, ValueError):
        pass
    return p.stem if p else ''


def remember_book(src):
    """記住選過的對照表。旁邊已經有一份就換掉它（舊的留成 對照表_舊.xlsx），不然下次還是會讀到舊的。"""
    src, beside = Path(src).resolve(), HERE / '對照表.xlsx'
    to = beside if beside.exists() else MINE
    MINE.parent.mkdir(parents=True, exist_ok=True)
    if src != to.resolve():
        if to.exists():
            shutil.copyfile(to, to.with_name('對照表_舊.xlsx'))
        shutil.copyfile(src, to)
    MINE.with_name('目前對照表.txt').write_text(f'{src.stem}\n{to.stat().st_size}', encoding='utf-8')


def kind_text(r):
    return ('手動 ' if r.get('manual') else '') + ('' if r['kind'] == '自訂' else r.get('valve', r['kind']))


def code_label(b, c):
    """NG、BA、SG 的項次會和 BG 同號，前面要標出來。"""
    return c if b == 'BG' else f'{b} {c}'


def codes_text(items):
    return '、'.join(code_label(b, c) + (f'×{n}' if n != 1 else '') for b, c, n in items)


def length_text(s):
    """25880 → '25880（25M）'，讓人看得到捨去後用幾 M 算。"""
    try:
        n = rules.billed(s)
    except ValueError:
        return s
    return '—' if n is None else s if s.upper().rstrip('M') == str(n) else f'{s}（{n}M）'


def page_count(path):
    if not str(path).lower().endswith('.pdf'):
        return 1
    try:
        with pymupdf.open(path) as d:
            return len(d)
    except Exception:
        return 0


def fade(im):
    """印刷的黑線黑字調淡，手寫的彩色筆跡保持原色，數字格才明顯。整張黑白的只調淡一點，不然黑筆會看不清楚。"""
    sat = cv2.GaussianBlur(cv2.cvtColor(im, cv2.COLOR_BGR2HSV)[..., 1], (3, 3), 0).astype(np.float32)
    ink = np.clip((sat - 45) / 45, 0, 1)
    light = 0.55 if (ink > 0.5).mean() > 0.0004 else 0.35
    w = (light * (1 - ink))[..., None]
    return (im * (1 - w) + 255 * w).astype(np.uint8)


def is_scan(path):
    if not str(path).lower().endswith('.pdf'):
        return True
    with pymupdf.open(path) as d:
        return not any(p.get_text().strip() for p in d)


def page_label(p):
    if p.get('scan'):
        return f'{Path(p["path"]).stem} p{p["no"]}'
    return f'{p["title"]} {"SG" if p["sg"] else "BG"} p{p["no"]}'


def export(path, pages, book, opt, book_file=''):
    wb = Workbook()
    ws, wd = wb.active, wb.create_sheet('明細')
    ws.title = '統整'
    wb.properties.description = f'對照表：{book_file}' if book_file else ''
    head, fill = Font(bold=True), PatternFill('solid', fgColor='DDEBF7')
    ws.append(['項次', '個數'] + [page_label(p) for p in pages])
    per = [rules.totals(p['rows'], book, opt) for p in pages]
    last = get_column_letter(len(pages) + 2)
    for key in rules.totals([r for p in pages for r in p['rows']], book, opt):
        n = ws.max_row + 1
        ws.append([code_label(*key), f'=SUM(C{n}:{last}{n})'] + [t.get(key) for t in per])
        ws.cell(n, 1).number_format = '@'
    if book_file:                            # 兩份合約項次不同，寫清楚用哪一份
        ws.cell(1, len(pages) + 4, f'對照表：{book_file}').font = Font(color='808080')
    wd.append(['圖面', '氣源點', '氣體', '終點', '項目', '管徑', '米數', '數量', '項次', '提醒'])
    for p in pages:
        for r in p['rows']:
            if r['kind'] in ('門型架', '調壓閥') and not r['qty']:
                continue
            items, note = rules.price(r, book, opt)
            if not items and not note:           # 例如 NG 的閥件，不另計
                continue
            wd.append([page_label(p), r['src'], r['gas'], r['ep'], kind_text(r), r['size'], length_text(str(r['length'])) if r['kind'] in NEED else '',
                       r['qty'], codes_text(items), note])
    for s, w in ((ws, [12, 10] + [24] * len(pages)), (wd, [24, 26, 10, 24, 8, 8, 22, 6, 20, 34])):
        for i, x in enumerate(w, 1):
            s.column_dimensions[get_column_letter(i)].width = x
            s.cell(1, i).font, s.cell(1, i).fill = head, fill
            s.cell(1, i).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        s.freeze_panes = 'A2'
    wb.save(path)


class Pill(tk.Label):
    """圓角按鈕（自己畫，四倍大再縮小，邊緣才平滑）。look：主要 / 一般 / 選中 / 未選。"""
    LOOKS = {'main': ('#1F6FEB', '#1A5FCC', 'white'), 'plain': ('#E3E9F1', '#D3DCE8', '#1F2937'),
             'on': ('#1F6FEB', '#1F6FEB', 'white'), 'off': ('#E3E9F1', '#D3DCE8', '#4B5563')}

    def __init__(self, parent, text, cmd, look='plain', size=12, z=1.0, pad=18, high=8):
        super().__init__(parent, bg=parent['bg'], bd=0, cursor='hand2', takefocus=1, highlightthickness=0)
        self.text, self.cmd, self.look, self.on = text, cmd, look, True
        self.font = ImageFont.truetype('msjhbd.ttc' if look in ('main', 'on') else 'msjh.ttc', round(size * z * 1.34) * 4)
        self.pad, self.high = pad * z, high * z
        self.draw()
        self.bind('<Enter>', lambda e: self.draw(1))
        self.bind('<Leave>', lambda e: self.draw())
        self.bind('<Button-1>', self.fire)
        self.bind('<Return>', self.fire)
        self.bind('<space>', self.fire)
        self.bind('<FocusIn>', lambda e: self.draw(1))
        self.bind('<FocusOut>', lambda e: self.draw())

    def fire(self, _):
        if self.on:
            self.cmd()
        return 'break'

    def draw(self, hot=0):
        fill, over, ink = self.LOOKS[self.look]
        if not self.on:
            fill, over, ink = '#EEF1F5', '#EEF1F5', '#B6BDC8'
        w = int(self.font.getlength(self.text) / 4 + 2 * self.pad)
        h = int(self.font.size / 4 * 1.3 + 2 * self.high)
        im = Image.new('RGB', (w * 4, h * 4), self['bg'])
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((0, 0, w * 4 - 1, h * 4 - 1), h * 4 * 0.32, fill=over if hot else fill)
        d.text((w * 2, h * 2), self.text, font=self.font, fill=ink, anchor='mm')
        self.img = ImageTk.PhotoImage(im.resize((w, h), Image.LANCZOS), master=self)
        super().config(image=self.img)

    def config(self, text=None, state=None, **kw):
        if text is not None:
            self.text = text
        if state is not None:
            self.on = state != 'disabled'
            super().config(cursor='hand2' if self.on else 'arrow')
        if kw:
            super().config(**kw)
        if text is not None or state is not None:
            self.draw()


GASES = ('CDA', 'GN2', 'GO2', 'PN2', 'AN2', 'PO2', 'AO2', 'PHe', 'AHe', 'PAr', 'AAr', 'XCDA', 'PCDA', '內連EP')
SIZES = ('1/4"', '3/8"', '1/2"', '3/4"', '1"', '15A', '20A', '25A', '32A', '40A', '50A', '65A')
SG_PIPES = {'一般 EP': 'EP', 'Coil tube': 'COIL', '一般雙套管': '雙套管', 'CT 雙套管': 'CT雙套管'}
KINDS = ('盤前', '盤後', '軟管', '盤面', 'D.V', 'B.V', 'C.V', '調壓閥', '15A 主管', 'NG', 'BA', 'SG', '直接打項次')


class AddDialog(tk.Toplevel):
    """手動新增一筆：選項目、氣體、管徑、米數，下面即時顯示會算成什麼項次。"""

    def __init__(self, app, page, done):
        super().__init__(app, bg='white', padx=int(24 * app.z), pady=int(18 * app.z))
        self.app, self.done = app, done
        self.title('手動新增')
        self.transient(app)
        self.resizable(False, False)
        old = getattr(app, 'last_add', {})
        near = next((r['gas'] for r in page['rows'] if r['gas'] in GASES), 'GN2')
        self.kind = 'SG' if page['sg'] else old.get('kind', '盤前')
        self.v = {'gas': tk.StringVar(value=old.get('gas') or near), 'size': tk.StringVar(value=old.get('size') or '1/2"'),
                  'pipe': tk.StringVar(value='一般 EP'), 'length': tk.StringVar(), 'qty': tk.StringVar(value='1'), 'code': tk.StringVar()}
        app.label(self, '沒讀到的是什麼？', 13, bold=True).pack(anchor='w')
        self.kinds = tk.Frame(self, bg='white')
        self.kinds.pack(anchor='w', pady=(6, 12))
        self.form = tk.Frame(self, bg='white')
        self.form.pack(anchor='w', fill='x')
        self.show = app.label(self, '', 15, BLUE, True)
        self.show.pack(anchor='w', pady=(14, 10))
        foot = tk.Frame(self, bg='white')
        foot.pack(fill='x')
        app.button(foot, '加進去', self.ok, True).pack(side='right')
        app.button(foot, '取消', self.destroy).pack(side='right', padx=8)
        for v in self.v.values():
            v.trace_add('write', lambda *a: self.preview())
        self.bind('<Return>', lambda e: self.ok())
        self.bind('<Escape>', lambda e: self.destroy())
        self.pick(self.kind)
        self.update_idletasks()
        self.geometry(f'+{app.winfo_rootx() + (app.winfo_width() - self.winfo_reqwidth()) // 2}+{app.winfo_rooty() + int(120 * app.z)}')
        self.grab_set()

    def pick(self, kind):
        self.kind = kind
        for w in (*self.kinds.winfo_children(), *self.form.winfo_children()):
            w.destroy()
        for part in (KINDS[:7], KINDS[7:]):
            line = tk.Frame(self.kinds, bg='white')
            line.pack(anchor='w', pady=3)
            for k in part:
                Pill(line, k, lambda k=k: self.pick(k), 'on' if k == kind else 'off', 11, self.app.z, 11, 5).pack(side='left', padx=(0, 6))
        fields = [('code', '項次', None)] if kind == '直接打項次' else \
            [('pipe', '管種', tuple(SG_PIPES))] * (kind == 'SG') + [('gas', '氣體', GASES)] * (kind in ('盤前', '盤後', '盤面', '15A 主管')) + \
            [('size', '管徑', SIZES)] * (kind != 'NG') + [('length', '米數', None)] * (kind in NEED)
        for i, (key, name, choices) in enumerate(fields + [('qty', '數量', None)]):
            self.app.label(self.form, name, 12).grid(row=i, column=0, sticky='w', pady=5, padx=(0, 14))
            if choices:
                e = ttk.Combobox(self.form, textvariable=self.v[key], values=choices, state='readonly', width=14, font=(FONT[0], 13))
            else:
                e = tk.Entry(self.form, textvariable=self.v[key], width=16, font=(FONT[0], 13), relief='solid', bd=1)
            e.grid(row=i, column=1, sticky='w')
            if key in ('length', 'code'):
                e.focus_set()
        hint = '例如 3-13、50；NG、BA、SG 的前面要寫，例如 NG 1-4' if kind == '直接打項次' else '可填 14 或 14085；兩段相加填 51+3' if kind in NEED else ''
        self.app.label(self.form, hint, 10, GREY).grid(row=9, column=0, columnspan=2, sticky='w')
        self.preview()

    def row(self):
        g = {k: v.get().strip() for k, v in self.v.items()}
        k = self.kind
        r = dict(kind={'15A 主管': '主管', '直接打項次': '自訂'}.get(k, k), gas=g['gas'], size=g['size'], src='', ep='手動新增', epi=None, manual=True,
                 length=g['length'] if k in NEED else '', qty=int(g['qty']) if g['qty'].isdigit() else 0)
        if k in ('D.V', 'B.V', 'C.V'):
            r.update(kind='閥件', valve=k.replace('.', ''), gas='')
        elif k in ('NG', 'BA', 'SG'):
            r.update(gas=k)
            if k == 'NG':
                r['size'] = ''
            if k == 'SG':
                r['pipe'] = SG_PIPES[g['pipe']]
        elif k == '直接打項次':
            r.update(code=g['code'], gas='', size='')
        elif k in ('軟管', '調壓閥'):
            r['gas'] = ''
        return r

    def preview(self):
        try:
            items, note = rules.price(self.row(), self.app.book, self.app.opt)
        except ValueError as e:
            items, note = [], str(e)
        wait = note == '未填米數' or (self.kind == '直接打項次' and not self.v['code'].get().strip())
        self.good = bool(items)
        self.show.config(text='會算成　' + codes_text(items) if items else '請填米數' if wait and self.kind in NEED else '請填項次' if wait else note or '數量要是 1 以上',
                         fg=BLUE if items else GREY if wait else RED)

    def ok(self):
        if self.good:
            self.app.last_add = dict(kind=self.kind, gas=self.v['gas'].get(), size=self.v['size'].get())
            r = self.row()
            self.destroy()
            self.done(r)


class App(UpdateMixin, _Tk):
    """三個畫面：1 放檔案 → 2 核對米數 → 3 結果"""

    def __init__(self):
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('LPsT.Billing')   # 工作列用自己的圖示
        except (AttributeError, OSError):
            pass
        super().__init__()
        z = self.z = self.winfo_fpixels('1i') / 96
        self.title(f'請款項次統整 v{VERSION_TEXT}')
        if (BUNDLE / 'icon.ico').exists():
            self.iconbitmap(default=str(BUNDLE / 'icon.ico'))
        self.geometry(f'{min(int(1120 * z), self.winfo_screenwidth() - 40)}x{min(int(760 * z), self.winfo_screenheight() - 100)}+20+10')
        self.minsize(int(900 * z), int(560 * z))
        self.configure(bg=BG)
        st = ttk.Style(self)
        st.configure('Treeview', rowheight=int(32 * z), font=(FONT[0], 13))
        st.configure('Treeview.Heading', font=(FONT[0], 12))
        self.pages, self.warns, self.busy, self.step = [], [], False, 1
        self.queue, self.reading, self.done, self.total, self.clash = [], set(), 0, 0, False
        self.book, self.opt = None, rules.Options()
        self.steps = tk.Frame(self, bg='white')
        self.steps.pack(fill='x')
        self.main = tk.Frame(self, bg=BG)
        self.main.pack(fill='both', expand=True)
        if DND_FILES:
            self.drop_target_register(DND_FILES)
            self.dnd_bind('<<Drop>>', lambda e: self.add(self.tk.splitlist(e.data)))
        p = default_book()
        if p and self.load_book(p):
            self.book_file = book_name()
        self.go(1)
        self.init_updates()

    # ── 共用 ──
    def label(self, parent, text, size=11, color='#1F2937', bold=False, **kw):
        kw.setdefault('bg', parent['bg'])
        return tk.Label(parent, text=text, font=(FONT[0], size, 'bold' if bold else 'normal'), fg=color, **kw)

    def button(self, parent, text, cmd, main=False, size=12):
        return Pill(parent, text, cmd, 'main' if main else 'plain', size, self.z)

    def go(self, step):
        self.step = step
        for w in (*self.steps.winfo_children(), *self.main.winfo_children()):
            w.destroy()
        self.unbind_all('<MouseWheel>')
        for i, t in enumerate(('放掃描檔', '核對米數', '看結果'), 1):
            on = i == step
            dot = Pill(self.steps, '✓' if i < step else str(i), lambda: None, 'on' if on else 'off', 12, self.z, 9, 4)
            dot.config(cursor='arrow', takefocus=0)
            if i < step:
                dot.LOOKS = dict(Pill.LOOKS, off=('#D5F0DE', '#D5F0DE', GREEN))
                dot.font = ImageFont.truetype('seguisym.ttf', dot.font.size)
                dot.draw()
            dot.pack(side='left', padx=(int((24 if i == 1 else 6) * self.z), 6), pady=int(10 * self.z))
            self.label(self.steps, t, 14, '#1F2937' if on else GREY, on, bg='white').pack(side='left')
            if i < 3:
                self.label(self.steps, '———', 9, '#CBD3DE', bg='white').pack(side='left', padx=8)
        name = getattr(self, 'book_file', '') if self.book else ''
        self.button(self.steps, f'對照表：{name[:16]}　換' if name else '選對照表', self.pick_book, size=10).pack(side='right', padx=12, pady=8)
        self.b_update = self.button(self.steps, '檢查更新', self.update_clicked, size=10)
        self.b_update.pack(side='right', pady=8)
        if getattr(self, 'up_info', None):
            self.draw_update()
        (self.page_drop, self.page_check, self.page_result)[step - 1]()

    # ── 1 放檔案 ──
    def page_drop(self):
        z = self.z
        box = tk.Frame(self.main, bg='white', highlightbackground=BLUE, highlightthickness=2)
        box.pack(fill='both', expand=True, padx=int(60 * z), pady=int(45 * z))
        c = tk.Frame(box, bg='white')
        c.place(relx=0.5, rely=0.5, anchor='center')
        self.big = self.label(c, '把手寫米數的掃描檔拖到這裡', 22, bold=True)
        self.big.pack()
        self.small = self.label(c, '可以一次拖好幾份（PDF 或圖片）', 12, GREY)
        self.small.pack(pady=int(12 * z))
        self.b_pick = self.button(c, '或按這裡選檔案' if self.book else '選對照表', self.pick if self.book else self.pick_book, True, 14)
        self.b_pick.pack(pady=int(10 * z))
        if not self.book:                # 第一次用
            self.big.config(text='第一次使用，請先選對照表')
            self.small.config(text='向同事拿「對照表.xlsx」，選一次就會記住，之後更新程式也不用再選')

    def pick(self):
        self.add(filedialog.askopenfilenames(filetypes=[('掃描檔', '*.pdf *.jpg *.jpeg *.png')]))

    def add(self, paths):
        if not self.book:
            return messagebox.showwarning('對照表', '請先選對照表.xlsx，才能算項次。')
        paths = [str(p) for p in paths if str(p).lower().endswith(('.pdf', '.jpg', '.jpeg', '.png'))]
        have = {p['path'] for p in self.pages} | self.reading | set(self.queue)
        paths = [p for p in dict.fromkeys(paths) if p not in have]
        if not paths:
            return
        if self.busy:                    # 還在讀就先排隊
            self.queue += paths
            return self.progress()
        self.busy, self.reading = True, set(paths)
        self.done, self.total = 0, sum(map(page_count, paths))
        if not self.pages:
            self.go(1)
            self.big.config(text='讀取中，請稍等…')
            self.small.config(text='第一頁讀好就可以開始核對，後面的會繼續讀')
            self.b_pick.pack_forget()
        elif self.step != 2:
            self.go(2)
        self.progress()
        old = list(self.pages)

        def work():
            every, warns, err = list(old), [], None
            try:
                scans = [p for p in paths if is_scan(p)]
                for p in paths:
                    if p not in scans:           # CAD 直接輸出的 PDF 也收，米數就自己填
                        got, w = reader.read_pdf(p)
                        for q in got:
                            scan.attach_cad(q)
                        every += got
                        warns += [f'{Path(p).name} {x}' for x in w]
                if scans:
                    # 有 CAD 圖時掃描檔會填進 CAD 那頁，要整批讀完才能給人看；只有掃描檔就讀好一頁送一頁
                    live = all(p.get('scan') for p in every)
                    warns += scan.fill(every, scans, ready=(lambda q: self.after(0, lambda: self.got_page(q))) if live else lambda q: None)
            except Exception as e:
                err = f'{type(e).__name__}：{e}'
            self.after(0, lambda: self.added(every, warns, err))
        threading.Thread(target=work, daemon=True).start()

    def got_page(self, p):
        """背景讀好一頁。第一頁直接進核對；之後只更新提示，不換頁、不動正在打的字。"""
        if any(q is p for q in self.pages):
            return
        self.pages.append(p)
        self.done += 1
        self.check_site(p)
        if self.step == 2:
            self.add_vars(p)
        elif self.step == 1:
            self.at = len(self.pages) - 1
            self.go(2)
        self.progress()

    def check_site(self, p):
        if p['site'] and not self.opt.site and not self.clash:
            self.opt.site = p['site']
            if self.step == 2:
                self.draw_site()
        if not self.clash and len({q['site'] for q in self.pages} - {''}) > 1:
            self.clash = True
            messagebox.showwarning('有兩個廠', '這批同時有銅鑼和后里的圖，盤後算法不一樣，請分開算。')

    def progress(self):
        """核對畫面上的讀取進度、頁數和「下一頁」按鈕。只改文字，不重畫圖。"""
        if self.step != 2 or not self.pages:
            return
        left = self.total - self.done
        more = f'（另有 {len(self.queue)} 份檔案排隊）' if self.queue else ''
        self.prog.config(text=f'還在讀：已讀好 {self.done} / {self.total} 頁，剩 {left} 頁{more}' if self.busy else '全部讀完了', fg=BLUE if self.busy else GREEN)
        total = f'{len(self.pages)} 頁' + ('（還在讀）' if self.busy else '')
        self.head.config(text=f'第 {self.at + 1} / {total}　{page_label(self.pages[self.at])}')
        last = self.at == len(self.pages) - 1
        if last and self.busy:
            self.b_next.config(text='下一頁還在讀…', state='disabled')
        else:
            self.b_next.config(text='看結果 →' if last else '這頁對了，下一頁 →', state='normal')

    def added(self, every, warns, err):
        """這批全部讀完。"""
        self.busy, self.reading = False, set()
        self.warns += warns
        for p in every:
            if not any(q is p for q in self.pages):
                self.pages.append(p)
                self.check_site(p)
                if self.step == 2:
                    self.add_vars(p)
        if err:
            messagebox.showerror('讀取失敗', err)
        elif not self.pages:
            messagebox.showwarning('讀不到', '這份檔案看不出是單線圖。')
        if self.queue:
            nxt, self.queue = self.queue, []
            self.add(nxt)
            if self.busy:
                return
        if self.step == 1:
            self.go(2 if self.pages else 1)
        elif self.step == 2:
            self.progress()

    # ── 2 核對米數：整張圖，數字格疊在手寫上方 ──
    def page_check(self):
        z = self.z
        if not getattr(self, 'grown', False):
            self.grown = True
            self.state('zoomed')
        self.vals, self.nums = {}, {}
        for p in self.pages:
            self.add_vars(p)
        self.at = min(getattr(self, 'at', 0), len(self.pages) - 1)
        self.zoom = None

        bar = tk.Frame(self.main, bg=BG)
        bar.pack(fill='x', padx=int(16 * z), pady=int(6 * z))
        self.head = self.label(bar, '', 15, bold=True)
        self.head.pack(side='left')
        self.site = tk.Frame(bar, bg=BG)
        self.site.pack(side='left', padx=int(28 * z))
        self.draw_site()
        self.side = tk.Frame(bar, bg=BG)
        self.side.pack(side='left')
        Pill(bar, '＋', lambda: self.set_zoom(1.25), 'plain', 12, z, 12, 5).pack(side='right', padx=2)
        Pill(bar, '－', lambda: self.set_zoom(0.8), 'plain', 12, z, 12, 5).pack(side='right', padx=2)
        self.label(bar, '放大縮小', 11, GREY).pack(side='right', padx=6)

        foot = tk.Frame(self.main, bg='white')
        foot.pack(side='bottom', fill='x')
        self.b_next = self.button(foot, '', self.next_page, True, 14)
        self.b_next.pack(side='right', padx=int(24 * z), pady=int(8 * z))
        self.b_prev = self.button(foot, '← 上一頁', lambda: self.show_page(self.at - 1))
        self.b_prev.pack(side='right')
        self.button(foot, '再加掃描檔', self.pick).pack(side='left', padx=(int(24 * z), 8), pady=int(8 * z))
        self.b_add = self.button(foot, '＋ 手動新增', self.start_add)
        self.b_add.pack(side='left', padx=(0, int(20 * z)))
        self.label(foot, '不一樣就直接改，擋到可以拖開　｜　', 12, bg='white').pack(side='left')
        self.label(foot, '橘色＝可能讀錯', 12, ORANGE, True, bg='white').pack(side='left')
        self.label(foot, '　｜　', 12, bg='white').pack(side='left')
        self.label(foot, '紅色＝沒讀到，要填', 12, RED, True, bg='white').pack(side='left')

        self.prog = self.label(foot, '', 12, BLUE, True, bg='white')
        self.prog.pack(side='left', padx=int(24 * z))
        wrap = tk.Frame(self.main, bg=BG)
        wrap.pack(fill='both', expand=True)
        cv = self.cv = tk.Canvas(wrap, bg='#C9D0DA', highlightthickness=0)
        sy, sx = ttk.Scrollbar(wrap, command=cv.yview), ttk.Scrollbar(wrap, command=cv.xview, orient='horizontal')
        cv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side='right', fill='y')
        sx.pack(side='bottom', fill='x')
        cv.pack(fill='both', expand=True)
        self.bind_all('<MouseWheel>', self.wheel)
        self.adding = False
        cv.bind('<ButtonPress-1>', self.canvas_click)
        cv.bind('<B1-Motion>', self.canvas_move)
        cv.bind('<ButtonRelease-1>', self.drop)
        self.update_idletasks()
        self.show_page(self.at)

    def text(self, r):
        """畫面上這條管線的米數；NG、gun 的幾格用 + 接起來，空的不算。"""
        return '+'.join(v.get().strip() for v in self.vals[id(r)] if v.get().strip())

    def add_vars(self, p):
        for r in p['rows']:
            if r['kind'] in NEED:
                texts = [q['text'] for q in r.get('parts', [])]
                self.vals[id(r)] = [tk.StringVar(value=t) for t in texts] or [tk.StringVar(value=r['length'])]
            elif r['kind'] == '門型架':
                self.nums[id(r)] = tk.StringVar(value=r['qty'])

    def start_add(self):
        """按一下按鈕 → 在圖上點位置 → 填內容。再按一次取消。"""
        self.adding = not self.adding
        self.cv.config(cursor='crosshair' if self.adding else '')
        self.b_add.config(text='請在圖上點沒讀到的位置（再按一次取消）' if self.adding else '＋ 手動新增')

    # ── 拖動：數字格（項次跟著走）、項次、軟管標籤；拖空白處是移動整張圖 ──
    def grab(self, e, what):
        self.held = dict(what=what, x=e.x_root, y=e.y_root, on=False)
        if what[0] == 'box':
            self.held['at'] = self.cv.coords(self.boxes[what[1]][5])
        elif what[0] == 'code':
            b = self.cv.bbox(self.boxes[what[1]][3])
            self.held['at'] = (b[0], (b[1] + b[3]) / 2)
        else:
            self.held['at'] = self.cv.coords(what[1]['mark'])

    def drag(self, e):
        h = self.held
        if not h:
            return
        dx, dy = e.x_root - h['x'], e.y_root - h['y']
        if not h['on'] and abs(dx) + abs(dy) < 6:    # 只是點一下，不算拖
            return 'break'
        h['on'] = True
        W, H = [float(q) for q in self.cv.cget('scrollregion').split()[2:]]
        x, y, k = min(max(0, h['at'][0] + dx), W - 30), min(max(0, h['at'][1] + dy), H - 20), self.zoom
        kind, i = h['what']
        if kind == 'tag':
            i['tag'] = (x / k, y / k)
            self.cv.coords(i['mark'], x, y)
            self.cv.coords(i['under'], *self.cv.bbox(i['mark']))
        else:
            r, win, n = self.boxes[i][0], self.boxes[i][5], self.boxes[i][8]
            if kind == 'box':
                r['parts'][n].update(pos=(x / k, y / k), beside=self.boxes[i][7])
                self.cv.coords(win, x, y)
            else:
                a = self.cv.coords(win)
                r['parts'][n]['code'] = ((x - a[0]) / k, (y - a[1]) / k)
        self.show_codes()
        return 'break'

    def drop(self, e):
        moved = self.held and self.held['on']
        self.held = None
        return 'break' if moved else None

    def canvas_move(self, e):
        return self.drag(e) if self.held else self.cv.scan_dragto(e.x, e.y, 1)

    def canvas_click(self, e):
        if not self.adding:
            x, y = self.cv.canvasx(e.x), self.cv.canvasy(e.y)
            what = next((self.movable[q] for q in reversed(self.cv.find_overlapping(x - 1, y - 1, x + 1, y + 1)) if q in self.movable), None)
            return self.grab(e, what) if what else self.cv.scan_mark(e.x, e.y)
        x, y, p = self.cv.canvasx(e.x) / self.zoom, self.cv.canvasy(e.y) / self.zoom, self.pages[self.at]
        self.start_add()

        def done(r):
            if r['kind'] in NEED:
                box = (int(x - 45), int(y - 22), int(x + 45), int(y + 22))
                r['boxes'], r['parts'] = [box], [dict(box=box, text=r['length'])]
                self.vals[id(r)] = [tk.StringVar(value=r['length'])]
            else:
                r['tag'] = (x, y)
            p['rows'].append(r)
            self.show_page(self.at, keep=True)
        AddDialog(self, p, done)

    def remove_manual(self, r):
        p = self.pages[self.at]
        p['rows'] = [q for q in p['rows'] if q is not r]
        self.vals.pop(id(r), None)
        self.show_page(self.at, keep=True)

    def wheel(self, e):
        if self.step != 2:
            return
        if e.state & 4:                              # Ctrl＋滾輪
            self.set_zoom(1.15 if e.delta > 0 else 1 / 1.15)
        else:
            (self.cv.xview_scroll if e.state & 1 else self.cv.yview_scroll)(-e.delta // 60, 'units')

    def draw_site(self):
        for w in self.site.winfo_children():
            w.destroy()
        self.label(self.site, '哪個廠的圖' if self.opt.site else '請選哪個廠', 12, '#1F2937' if self.opt.site else RED, not self.opt.site).pack(
            side='left', padx=(0, 8))
        for t in ('銅鑼', '后里'):
            Pill(self.site, t, lambda t=t: self.set_site(t), 'on' if self.opt.site == t else 'off', 12, self.z, 16, 5).pack(side='left', padx=2)

    def set_site(self, t):
        self.opt.site = t
        self.draw_site()
        self.show_codes()

    def step_gantry(self, v, n):
        old = int(v.get()) if v.get().strip().isdigit() else 0
        v.set(max(0, old + n))

    def set_zoom(self, k):
        self.zoom = min(2.0, max(0.25, self.zoom * k))
        self.show_page(self.at, keep=True)

    def show_page(self, n, keep=False):
        z = self.z
        self.keep()
        self.at = n
        p = self.pages[n]
        for w in self.side.winfo_children():
            w.destroy()
        self.b_prev.config(state='normal' if n else 'disabled')
        self.progress()
        g = next((r for r in p['rows'] if r['kind'] == '門型架'), None)
        if g and not p['sg']:
            hot, v = g.get('doubt'), self.nums[id(g)]
            self.label(self.side, '這頁有幾座門型架', 12).pack(side='left', padx=(0, 8))
            Pill(self.side, '－', lambda v=v: self.step_gantry(v, -1), 'plain', 12, z, 9, 5).pack(side='left')
            tk.Label(self.side, textvariable=v, font=(FONT[0], 15, 'bold'), width=3, bg=BG, fg=ORANGE if hot else '#1F2937').pack(side='left')
            Pill(self.side, '＋', lambda v=v: self.step_gantry(v, 1), 'plain', 12, z, 9, 5).pack(side='left')
            if hot:
                self.label(self.side, '圖上有寫，請核對', 11, ORANGE, True).pack(side='left', padx=8)

        im = cv2.imdecode(np.frombuffer(p['jpg'], np.uint8), 1)
        if self.zoom is None:
            self.zoom = max(300, self.cv.winfo_width() - 8) / 2338      # 橫的圖剛好滿版
        k, cv = self.zoom, self.cv
        view = (cv.xview()[0], cv.yview()[0])
        small = cv2.resize(im, None, fx=k, fy=k, interpolation=cv2.INTER_AREA if k < 1 else cv2.INTER_CUBIC)
        self.photo = tk.PhotoImage(data=cv2.imencode('.ppm', fade(small))[1].tobytes())
        for w in getattr(self, 'boxes', []) + getattr(self, 'regs', []) + getattr(self, 'dels', []):
            w[1].destroy()
        cv.delete('all')
        cv.create_image(0, 0, image=self.photo, anchor='nw')
        cv.configure(scrollregion=(0, 0, small.shape[1], small.shape[0]))
        self.boxes, self.links, self.movable, self.held = [], {}, {}, None
        busy = [[c * k for c in q['box']] for r in p['rows'] if r['kind'] in NEED for q in r.get('parts', []) if q.get('hand')]
        size = max(10, min(18, round(19 * k / z * 1.25)))
        # 圖上哪裡有字（印的、手寫的都算），擺數字格時盡量不要蓋到
        ink = cv2.integral((cv2.cvtColor(small, cv2.COLOR_BGR2GRAY) < 170).astype(np.uint8))
        IH, IW = small.shape[:2]
        bold = tkfont.Font(family=FONT[0], size=size, weight='bold')

        def covered(x0, y0, x1, y1):
            if x0 < 0 or y0 < 0 or x1 > IW or y1 > IH:
                return 9
            a = [int(q) for q in (x0, y0, x1, y1)]
            return float(ink[a[3], a[2]] - ink[a[1], a[2]] - ink[a[3], a[0]] + ink[a[1], a[0]]) / max(1, (a[2] - a[0]) * (a[3] - a[1])) * 12

        def hits(x0, y0, x1, y1):
            return sum(x0 < q[2] and x1 > q[0] and y0 < q[3] and y1 > q[1] for q in busy)
        for r in p['rows']:
            if r.get('tag'):
                w = bold.measure(codes_text(rules.price(r, self.book, self.opt)[0])) / 2 + 4
                busy.append((r['tag'][0] * k - w, r['tag'][1] * k - size * z, r['tag'][0] * k + w, r['tag'][1] * k + size * z))
        cells = [(r, n) for r in p['rows'] if r['kind'] in NEED for n in range(len(r.get('boxes', [])))]
        for r, n in sorted(cells, key=lambda c: (c[0]['boxes'][c[1]][1] // 40, c[0]['boxes'][c[1]][0])):
            v = self.vals[id(r)][n]
            color = RED if not v.get().strip() else ORANGE if r.get('doubt') else GREEN
            b = [c * k for c in r['boxes'][n]]
            read = bool(r['parts'][n].get('hand'))           # 圖上有手寫才框起來
            mark = cv.create_rectangle(*b, outline=color, width=2, state='normal' if read else 'hidden')
            e = tk.Entry(cv, textvariable=v, font=(FONT[0], size, 'bold'), width=max(6, len(v.get()) + 1), justify='center', bd=0,
                         highlightthickness=2, highlightbackground=color, highlightcolor=BLUE, bg='#FFFDE7')
            # 自動挑蓋到最少東西的位置；自己拖過的就照拖的
            part, ew, eh = r['parts'][n], e.winfo_reqwidth(), e.winfo_reqheight()
            code = codes_text(rules.price(dict(r, length=self.text(r)), self.book, self.opt)[0]) if n == 0 else ''
            if code and r['kind'] == '盤前' and r.get('tees') and self.opt.site == '后里':
                code += '（含 Tee 9 個）'
            tw = bold.measure(code) + 8 if code else 0
            if part.get('pos'):
                pos, beside = (part['pos'][0] * k, part['pos'][1] * k), part.get('beside', False)
            else:
                up = b[1] - 2 - eh if read else b[3] - eh
                spots = [(b[0], up), (b[0] - ew - 4, b[1]), (b[2] + 4, b[1]), (b[0], b[3] + 2), (b[0] - ew * 0.7, up), (b[0] + ew * 0.7, up), (b[0], up - eh)]

                def cost(c):
                    (x, y), left = spots[c[0]], c[1]
                    me = (x, y, x + ew, y + eh)
                    t = (x - 5 - tw, y, x - 5, y + eh) if left else (x + ew + 5, y, x + ew + 5 + tw, y + eh)
                    return 4 * hits(*me) + covered(*me) + (3 * hits(*t) + covered(*t) if tw else 0) + 0.25 * c[0] + 0.1 * left
                # 在手寫左邊時項次往左放、右邊時往右放，才不會蓋到手寫
                best = min(((q, left) for q in range(len(spots)) for left in (False, True) if not (q == 1 and not left) and not (q == 2 and left)), key=cost)
                pos, beside = spots[best[0]], best[1]
            busy.append((*pos, pos[0] + ew, pos[1] + eh))
            if tw:
                busy.append((pos[0] - 5 - tw, pos[1], pos[0] - 5, pos[1] + eh) if beside else (pos[0] + ew + 5, pos[1], pos[0] + ew + 5 + tw, pos[1] + eh))
            link = cv.create_line(0, 0, 0, 0, fill='#8A94A6', width=1, dash=(3, 3), state='hidden')
            win = cv.create_window(*pos, window=e, anchor='nw')
            tag = cv.create_text(0, 0, text='', anchor='w', font=(FONT[0], size, 'bold'), fill=BLUE)
            back = cv.create_rectangle(0, 0, 0, 0, fill=CODE_BG, outline='')
            cv.tag_raise(tag, back)
            i = len(self.boxes)
            self.boxes.append((r, e, v, tag, back, win, mark, beside, n))
            self.links[win] = link
            self.movable[tag] = self.movable[back] = ('code', i)
            e.bind('<ButtonPress-1>', lambda ev, i=i: self.grab(ev, ('box', i)))
            e.bind('<B1-Motion>', self.drag)
            e.bind('<ButtonRelease-1>', self.drop)
            e.bind('<Return>', lambda ev, i=i: self.next_box(i))
            e.bind('<FocusIn>', lambda ev, e=e, r=r, n=n: (e.selection_range(0, 'end'), self.see(r, n)))
            e.bind('<KeyRelease>', lambda ev, i=i: self.typed(i))
        for r in p['rows']:                  # 軟管、15A 不用填米數，只標出預計項次
            if r.get('tag'):
                t = cv.create_text(r['tag'][0] * k, r['tag'][1] * k, text=codes_text(rules.price(r, self.book, self.opt)[0]) or '?',
                                   font=(FONT[0], size, 'bold'), fill=BLUE)
                w = cv.create_rectangle(*cv.bbox(t), fill=CODE_BG, outline='')
                cv.tag_raise(t, w)
                r['mark'], r['under'] = t, w
                self.movable[t] = self.movable[w] = ('tag', r)
        self.regs = []
        self.dels = []
        for r in p['rows']:                  # 手動新增的可以刪
            if r.get('manual'):
                c = Pill(cv, '✕', lambda r=r: self.remove_manual(r), 'off', size * 0.8, z, 6, 2)
                c.font = ImageFont.truetype('seguisym.ttf', c.font.size)
                c.config(bg='white')
                c.draw()
                self.dels.append((r, c, cv.create_window(0, 0, window=c, anchor='w')))
        for r in p['rows']:
            if r['kind'] == '調壓閥' and r.get('boxes'):
                c = Pill(cv, '', lambda: None, 'off', size * 0.85, z, 9, 3)
                c.cmd = lambda r=r, c=c: (r.update(qty=0 if r['qty'] else 1), self.draw_reg(r, c))
                self.draw_reg(r, c)
                self.regs.append((r, c, cv.create_window(0, 0, window=c, anchor='w')))
        self.update_idletasks()
        self.show_codes()
        if keep:
            cv.xview_moveto(view[0]), cv.yview_moveto(view[1])
        else:
            cv.xview_moveto(0), cv.yview_moveto(0)
            first = next((w for w in self.boxes if (not w[2].get().strip() or w[0].get('doubt'))), None)
            (first or self.boxes[0])[1].focus_set() if self.boxes else None

    def draw_reg(self, r, c):
        """調壓閥小按鈕：沒有＝淺灰「＋ 調壓閥」；有＝藍底加項次。"""
        items, note = rules.price(r, self.book, self.opt)
        c.look = 'on' if r['qty'] else 'off'
        c.config(bg='white')
        c.config(text=f'調壓閥 {codes_text(items) or "沒有項次"}' if r['qty'] else '＋ 調壓閥')

    def show_codes(self):
        for i in range(len(self.boxes)):
            self.show_code(i)
        for r, c, win in getattr(self, 'dels', []):
            w = next((w for w in self.boxes if w[0] is r), None)
            a = [q for q in ((self.cv.bbox(w[5]), self.cv.bbox(w[3])) if w else (self.cv.bbox(r['mark']),)) if q]
            self.cv.coords(win, max(q[2] for q in a) + 6, (a[0][1] + a[0][3]) / 2)
        for r, c, win in self.regs:                # 接在同一條管線的項次右邊
            w = next((w for w in self.boxes if w[0]['epi'] == r['epi']), None)
            if w:
                b = self.cv.bbox(w[3]) or self.cv.bbox(w[5])
                self.cv.coords(win, max(b[2], self.cv.bbox(w[5])[2]) + 8, (b[1] + b[3]) / 2)
            else:
                self.cv.coords(win, r['boxes'][0][0] * self.zoom, r['boxes'][0][1] * self.zoom)

    def show_code(self, i):
        """數字格右邊即時顯示算出來的項次。"""
        r, e, v, tag, back, win, _, beside, n = self.boxes[i]
        x0, y0, x1, y1 = self.cv.bbox(win)
        text, many = self.text(r), len(self.vals[id(r)]) > 1
        items, note = rules.price(dict(r, length=text), self.book, self.opt)
        show = codes_text(items) or ('' if note == '未填米數' else '?')
        if items and r['kind'] == '盤前' and r.get('tees') and self.opt.site == '后里':
            show += f'（含 Tee {r["tees"]} 個）'
        if many and n == 0:                          # 幾段加起來算一條，合計寫在第一格
            last = max(self.cv.bbox(w[5])[2] for w in self.boxes if w[0] is r)
            show = f'合計 {rules.billed(text)}M → {show}' if items else show
            x1, beside = (last, False) if last - x1 < 400 * self.z else (x1, beside)
        elif many:
            show = ''
        off = r['parts'][n].get('code')              # 自己拖過的位置（相對於數字格）
        if off:
            self.cv.coords(tag, x0 + off[0] * self.zoom, y0 + off[1] * self.zoom)
        else:
            self.cv.coords(tag, x0 - 5 if beside else x1 + 5, (y0 + y1) / 2)
        self.cv.itemconfigure(tag, anchor='w' if off else 'e' if beside else 'w', text=show)
        m = [c * self.zoom for c in r['boxes'][n]]   # 拖遠了就拉一條虛線連回手寫的位置
        ax, ay, bx, by = min(max((m[0] + m[2]) / 2, x0), x1), min(max((m[1] + m[3]) / 2, y0), y1), (m[0] + m[2]) / 2, (m[1] + m[3]) / 2
        far = bool(r['parts'][n].get('pos')) and (abs(ax - bx) + abs(ay - by) > (y1 - y0) * 1.5)
        self.cv.coords(self.links[win], ax, ay, bx, by)
        self.cv.itemconfigure(self.links[win], state='normal' if far else 'hidden')
        b = self.cv.bbox(tag)
        self.cv.coords(back, *(b if b else (0, 0, 0, 0)))

    def typed(self, i):
        r, e, v, tag, back, win, mark, _, n = self.boxes[i]
        e.config(fg='#1F2937' if self.valid(v.get()) else RED, width=max(6, len(v.get()) + 1))
        if self.text(r) != r['length']:
            self.cv.itemconfigure(mark, outline=GREEN)
            e.config(highlightbackground=GREEN)
        self.update_idletasks()
        for q in range(len(self.boxes)):
            if self.boxes[q][0] is r:
                self.show_code(q)

    @staticmethod
    def valid(s):
        try:
            rules.parse_length(s)
            return True
        except ValueError:
            return False

    def see(self, r, n=0):
        """把正在看的位置捲進畫面。"""
        cv, k = self.cv, self.zoom
        x0, y0, x1, y1 = [c * k for c in r['boxes'][n]]
        W, H = [max(1, float(q)) for q in cv.cget('scrollregion').split()[2:]]
        if y0 - 60 < cv.canvasy(0) or y1 + 40 > cv.canvasy(cv.winfo_height()):
            cv.yview_moveto(max(0, (y0 - cv.winfo_height() / 2) / H))
        if x0 < cv.canvasx(0) or x1 > cv.canvasx(cv.winfo_width()):
            cv.xview_moveto(max(0, (x0 - cv.winfo_width() / 2) / W))

    def next_box(self, i):
        if i + 1 < len(self.boxes):
            self.boxes[i + 1][1].focus_set()
        else:
            self.b_next.focus_set()

    def next_page(self):
        if self.at < len(self.pages) - 1:
            self.show_page(self.at + 1)
        else:
            self.finish()

    def goto(self, r):
        """跳到某個米數所在的頁。"""
        self.show_page(next(i for i, p in enumerate(self.pages) if any(x is r for x in p['rows'])))
        next((w[1].focus_set() for w in self.boxes if w[0] is r), None)

    def keep(self):
        """把畫面上的數字存回去。"""
        if self.step != 2 or not hasattr(self, 'vals'):
            return
        for p in self.pages:
            for r in p['rows']:
                if id(r) in self.vals and self.text(r) != r['length']:
                    r['length'], r['doubt'] = self.text(r), False
                    for q, v in zip(r.get('parts', []), self.vals[id(r)]):
                        q['text'] = v.get().strip()
                n = self.nums.get(id(r))
                if n is not None and n.get().strip().isdigit():
                    r['qty'] = int(n.get())

    def finish(self):
        if self.busy:
            return messagebox.showinfo('還在讀', '還有頁面在背景讀取，讀完才能看結果。')
        rows = [r for p in self.pages for r in p['rows']]
        for r in rows:
            bad = next((v.get() for v in self.vals.get(id(r), []) if not self.valid(v.get())), None)
            if bad is not None:
                messagebox.showwarning('數字看不懂', f'「{bad}」不是米數，請改成像 14 或 14085。')
                return self.goto(r)
            if id(r) in self.nums and not self.nums[id(r)].get().strip().isdigit():
                messagebox.showwarning('門型架', f'門型架「{self.nums[id(r)].get()}」不是數字，沒有的話請填 0。')
                return self.goto(r)
        if not self.opt.site and any(not p['sg'] for p in self.pages):
            return messagebox.showwarning('還沒選廠別', '請先在上面選這批圖是銅鑼還是后里。')
        blank = [r for r in rows for v in self.vals.get(id(r), []) if not v.get().strip()]
        if blank and not messagebox.askyesno('還有空白', f'有 {len(blank)} 個沒填米數，這些不會算進去。\n要直接看結果嗎？'):
            return self.goto(blank[0])
        self.keep()
        self.go(3)

    # ── 3 結果 ──
    def page_result(self):
        z = self.z
        foot = tk.Frame(self.main, bg='white')
        foot.pack(side='bottom', fill='x')
        self.button(foot, '輸出 Excel', self.save, True, 14).pack(side='right', padx=int(24 * z), pady=int(10 * z))
        self.b_copy = self.button(foot, '複製', self.copy)
        self.b_copy.pack(side='right')
        self.button(foot, '← 回去改米數', lambda: self.go(2)).pack(side='left', padx=int(24 * z), pady=int(10 * z))
        self.button(foot, '清除，做下一份', self.clear).pack(side='left')
        self.note = self.label(self.main, '', 11, ORANGE, justify='left', wraplength=int(1050 * z))
        self.note.pack(side='bottom', anchor='w', padx=int(24 * z), pady=(0, 6))
        left, right = tk.Frame(self.main, bg=BG), tk.Frame(self.main, bg=BG)
        left.pack(side='left', fill='y', padx=(int(24 * z), 12), pady=int(14 * z))
        right.pack(side='left', fill='both', expand=True, padx=(12, int(24 * z)), pady=int(14 * z))
        self.label(left, '每個項次有幾個' + (f'（{self.opt.site}）' if self.opt.site else ''), 16, bold=True).pack(anchor='w', pady=(0, 6))
        self.sum = self.table(left, (('code', '項次', 150), ('n', '個數', 130)))
        self.sum.tag_configure('one', foreground=GREY)
        self.why = self.label(right, '', 13, GREY)
        self.why.pack(anchor='w', pady=(4, 6))
        self.det = self.table(right, (('page', '圖面', 150), ('gas', '氣體', 60), ('what', '哪一段', 90), ('size', '管徑', 55),
                                      ('len', '米數', 130), ('n', '個數', 50)))
        self.sum.bind('<<TreeviewSelect>>', lambda e: self.explain())
        self.det.bind('<Double-1>', lambda e: self.edit_qty())
        self.refresh()

    def table(self, parent, cols):
        f = tk.Frame(parent, bg=BG)
        f.pack(fill='both', expand=True)
        t = ttk.Treeview(f, columns=[c[0] for c in cols], show='headings', selectmode='browse')
        for c, name, w in cols:
            t.heading(c, text=name)
            t.column(c, width=int(w * self.z), anchor='center')
        sb = ttk.Scrollbar(f, command=t.yview)
        t.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        t.pack(side='left', fill='both', expand=True)
        return t

    def refresh(self, pick=None):
        self.sum.delete(*self.sum.get_children())
        rows = [r for p in self.pages for r in p['rows']]
        self.keys = {}
        for key, n in rules.totals(rows, self.book, self.opt).items():
            i = self.sum.insert('', 'end', values=(code_label(*key), n), tags=('one',) if '-' not in key[1] and key[0] == 'BG' else ())
            self.keys[i] = key
        bad = [f'{r["gas"]} {r["size"]} {r.get("valve", r["kind"])}：{note}' for r in rows
               for note in [rules.price(r, self.book, self.opt)[1]] if note and note != '未填米數']
        blank = sum(r['kind'] in NEED and not str(r['length']).strip() for r in rows)
        msg = ([f'有 {blank} 個沒填米數，沒有算進去'] if blank else []) + bad + self.warns
        self.note.config(text='請留意：' + '；'.join(dict.fromkeys(msg)) if msg else '')
        ids = list(self.keys)
        if ids:
            self.sum.selection_set(next((i for i in ids if self.keys[i] == pick), ids[0]))
        self.explain()

    def explain(self):
        s = self.sum.selection()
        self.det.delete(*self.det.get_children())
        self.drow = {}
        if not s:
            return
        key = self.keys[s[0]]
        self.why.config(text=f'{code_label(*key)} 是從這些算出來的（個數不對，點兩下可以改）')
        for p in self.pages:
            for r in p['rows']:
                n = sum(q for b, c, q in rules.price(r, self.book, self.opt)[0] if (b, c) == key)
                if n:
                    i = self.det.insert('', 'end', values=(page_label(p), r['gas'], kind_text(r), r['size'],
                                                           length_text(str(r['length'])), n))
                    self.drow[i] = r

    def edit_qty(self):
        s = self.det.selection()
        if s:
            r = self.drow[s[0]]
            n = simpledialog.askinteger('改數量', '這一段圖上有幾支／幾個？\n（填 0 就是不算；超長會跟著一起乘）', parent=self,
                                        initialvalue=r['qty'], minvalue=0, maxvalue=999)
            if n is not None:
                r['qty'] = n
                self.refresh(self.keys[self.sum.selection()[0]])

    def copy(self):
        self.clipboard_clear()
        self.clipboard_append('\n'.join('\t'.join(map(str, self.sum.item(i, 'values'))) for i in self.sum.get_children()))
        self.b_copy.config(text='已複製')

    def clear(self):
        if messagebox.askyesno('做下一份', '目前的資料會清掉，確定嗎？'):
            self.pages, self.warns, self.opt.site, self.at, self.clash = [], [], '', 0, False
            self.go(1)

    def save(self):
        first = Path(self.pages[0]['path'])
        p = filedialog.asksaveasfilename(defaultextension='.xlsx', initialdir=first.parent,
                                         initialfile=f'{first.stem}_項次統整.xlsx', filetypes=[('Excel', '*.xlsx')])
        if not p:
            return
        try:
            export(p, self.pages, self.book, self.opt, self.book_file)
        except PermissionError:
            messagebox.showerror('輸出失敗', '檔案開著，請先關掉 Excel 再輸出。')
            return
        os.startfile(p)

    # ── 設定 ──
    def load_book(self, p):
        try:
            self.book = rules.Book(p)
            return True
        except PermissionError:
            messagebox.showerror('對照表', '這個檔案打不開，請先在 Excel 關掉它再試一次。')
            return False
        except Exception as e:
            messagebox.showerror('對照表', f'這份檔案不能當對照表，沒有換。\n\n{e}')
            return False

    def pick_book(self):
        if self.busy:
            return
        p = filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx *.xlsm')])
        if p and self.load_book(p):
            self.book_file = Path(p).stem
            try:
                remember_book(p)
            except OSError as e:
                messagebox.showwarning('對照表', f'這次可以用，但沒辦法記住，下次要再選一次：{e}')
            self.keep()
            view = self.at if self.step == 2 else None
            self.go(self.step)                       # 重畫，項次馬上照新表算
            if view is not None and self.pages:
                self.show_page(view)
            messagebox.showinfo('對照表', f'已換成：{self.book_file}')


def selftest(out, paths):
    """打包後檢查用：請款項次統整.exe --selftest 結果.txt 掃描檔.pdf"""
    try:
        pages = []
        warns = scan.fill(pages, paths)
        book, opt = rules.Book(default_book()), rules.Options()
        opt.site = next((p['site'] for p in pages if p['site']), '')
        text = [f'{page_label(p)}\t' + ' '.join(f'{code_label(*k)}x{n}' for k, n in rules.totals(p['rows'], book, opt).items()) for p in pages]
        text += warns + ['DONE']
    except Exception:
        text = [traceback.format_exc()]
    Path(out).write_text('\n'.join(text), encoding='utf-8')


if __name__ == '__main__':
    try:                                 # 公司網路常會換憑證，用 Windows 的憑證清單
        import truststore
        truststore.inject_into_ssl()
    except Exception:
        pass
    if sys.argv[1:2] == ['--selftest']:
        selftest(sys.argv[2], sys.argv[3:])
        sys.exit()
    app = App()
    if sys.argv[1:]:
        app.after(200, lambda: app.add(sys.argv[1:]))
    app.mainloop()
