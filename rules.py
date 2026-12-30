# -*- coding: utf-8 -*-
"""請款項次規則：項次全部從對照表 Excel 讀，改表格不用改程式。"""
import math
import re
import unicodedata
from dataclasses import dataclass

import openpyxl


def norm_size(s):
    """1/4” → 1/4"；6mm 軟管手寫都算 1/4"。"""
    s = str(s or '').strip().replace('”', '"').replace('“', '"').replace("''", '"').replace(' ', '')
    return {'6.35mm': '1/4"', '9.52mm': '3/8"', '9.53mm': '3/8"', '12.7mm': '1/2"', '19.05mm': '3/4"'}.get(s, s)


def norm_gas(g):
    g = str(g or '').upper().replace('【P】', 'P').replace(' ', '').replace('VANT', 'VENT')
    return g.split('/')[0]


def _code(v):
    """空白、NA、-、0 都代表表格沒有這一項。"""
    if v is None:
        return None
    s = str(v).strip()
    if isinstance(v, float) and v == int(v):
        s = str(int(v))
    return None if s in ('', '-', 'NA', '0') else s


@dataclass
class Options:
    max_len: int = 20      # 盤前超過 20M 算超長
    site: str = ''         # '銅鑼' / '后里'，只影響盤後超長


POST_LIMIT = {'銅鑼': 6, '后里': 10}      # 盤後超過幾 M 開始算超長（2026-12 確認）


def _text(v):
    return unicodedata.normalize('NFKC', str(v if v is not None else '')).replace(' ', '').strip()


def _is_size(v):
    return bool(re.fullmatch(r'\d+/\d+"|\d+"|\d+A', norm_size(v)))


def split_code(code):
    """'68x2' → ('68', 2)：一個要請兩份。一般的 → (項次, 1)。"""
    m = re.fullmatch(r'(\d+(?:-\d+)?)[xX*×](\d+)', _text(code))
    return (m[1], int(m[2])) if m else (code, 1)


class Book:
    """對照表。不看工作表名稱和格子位置，找標題文字（氣體點數、盤前、超長、DV、NG、BA…）來讀。"""

    def __init__(self, path):
        wb = openpyxl.load_workbook(path, data_only=True)
        self.cells = [(ws, c.row, c.column, _text(c.value)) for ws in wb for row in ws.iter_rows() for c in row if c.value is not None]
        self.pre, self.post, self.post2, self.hose, self.over, self.points, self.panel = {}, {}, {}, {}, {}, {}, {}
        self.sg, self.ng, self.ng_over, self.ba, self.ba_over, self.ba_bv, self.valve, self.gantry = {}, [], None, {}, {}, {}, {}, None
        missing = [name for name, read in (('氣體點數', self._points), ('盤前／盤後／超長', self._bg), ('盤面（panel）', self._panel),
                                           ('SG', self._sg), ('NG', self._ng), ('BA', self._ba), ('材料（DV／BV／CV）', self._material)) if not read()]
        del self.cells
        if missing:
            raise ValueError('這份表裡找不到：' + '、'.join(missing))

    # ── 找標題 ──
    def _find(self, pattern):
        return [(ws, r, c, t) for ws, r, c, t in self.cells if re.search(pattern, t, re.I)]

    @staticmethod
    def _size_rows(ws, row, col):
        """標題列下面連續的管徑 → [(列, 管徑)]"""
        out = []
        for r in range(row + 1, ws.max_row + 1):
            if not _is_size(ws.cell(r, col).value):
                if out:
                    break
                continue
            out.append((r, norm_size(ws.cell(r, col).value)))
        return out

    @staticmethod
    def _gas_columns(ws, row, col):
        """標題右邊的氣體欄 → {氣體: 欄}。一格可能寫好幾種（AN2、PN2/INC、…）。"""
        out = {}
        for c in range(col + 1, ws.max_column + 1):
            t = _text(ws.cell(row, c).value)
            if not t:
                continue
            for g in re.split('[、,，/]', t):
                if g:
                    out.setdefault(norm_gas(g), c)
        # 舊表的「【P】CDA、AN2…」和 CDA 欄都有 CDA，norm_gas 已經把【P】CDA 分開
        return out

    def _points(self):
        for ws, r, c, _ in self._find('^氣體點數'):
            for q in range(r + 1, ws.max_row + 1):
                g, v = _text(ws.cell(q, c - 1).value), _code(ws.cell(q, c).value)
                if not g or not v:
                    break
                for one in g.split('/'):
                    self.points[norm_gas(one)] = v
        return bool(self.points)

    def _bg(self):
        for ws, r, c, _ in self._find('^盤前/?1'):
            head = {_text(ws.cell(r, q).value): q for q in range(1, ws.max_column + 1)}
            sizes = [q for t, q in head.items() if t == '尺寸' and q < c]
            rows = self._size_rows(ws, r, max(sizes) if sizes else c - 1)
            for t, q in head.items():
                into = self.pre if t.startswith('盤前1') else self.post if re.match('盤後1[~-]', t) else self.post2 if re.match('盤後1[1-9]', t) \
                    else self.hose if '軟管' in t else None
                if into is not None:
                    into.update((size, _code(ws.cell(k, q).value)) for k, size in rows)
        for ws, r, c, _ in self._find('^盤前/?後?超長|^盤前/後超長|^超長$'):
            gases = self._gas_columns(ws, r, c)
            if 'GN2' in gases:
                for k, size in self._size_rows(ws, r, c):
                    self.over[size] = {g: _code(ws.cell(k, q).value) for g, q in gases.items()}
        return bool(self.pre and self.post and self.over)

    def _panel(self):
        for ws, r, c, _ in self._find('^panel$|^盤面$'):
            gases = self._gas_columns(ws, r, c)
            for k, size in self._size_rows(ws, r, c):
                self.panel[size] = {g: _code(ws.cell(k, q).value) for g, q in gases.items()}
        return bool(self.panel)

    def _sg(self):
        for name, pattern in (('EP', '^一般EP$'), ('COIL', 'CoilTube'), ('CT雙套管', '^CT雙套管'), ('雙套管', '^一般雙套管')):
            for ws, r, c, _ in self._find(pattern):
                sizes = [q for q in range(1, c) if _text(ws.cell(r + 1, q).value) == '尺寸']
                if sizes:
                    for k, size in self._size_rows(ws, r + 1, max(sizes)):
                        self.sg[name, size] = [_code(ws.cell(k, c + i).value) for i in range(3)]
        return bool(self.sg)

    def _ng(self):
        for ws, r, c, _ in self._find('^NG$'):
            rows = []
            for q in range(r + 1, ws.max_row + 1):
                t, v = _text(ws.cell(q, c).value), _code(ws.cell(q, c + 1).value)
                m = re.match(r'(\d+)[-~](\d+)M?$', t, re.I)
                if m and v:
                    rows.append((int(m[2]), v))
                elif '超長' in t and v:
                    self.ng_over = v
                elif rows:
                    break
            if rows:
                self.ng = sorted(rows)
        return bool(self.ng)

    def _ba(self):
        for ws, r, c, _ in self._find('^BA$'):
            h = next((q for q in range(r, r + 4) if _text(ws.cell(q, c).value) == '尺寸'), None)
            if h is None:
                continue
            for k, size in self._size_rows(ws, h, c):
                steps = []
                for q in range(c + 1, ws.max_column + 1):
                    t, v = _text(ws.cell(h, q).value), _code(ws.cell(k, q).value)
                    m = re.match(r'(\d+)[-~](\d+)M?$', t, re.I)
                    if m and v:
                        steps.append((int(m[2]), v))
                    elif '超長' in t:
                        self.ba_over[size] = v
                    elif 'BV' in t.upper():
                        self.ba_bv[size] = v
                self.ba[size] = sorted(steps)
        return bool(self.ba)

    def _material(self):
        for ws, r, c, _ in self._find('^D\\.?V$'):
            head = {_text(ws.cell(r, q).value).replace('.', '').upper(): q for q in range(1, ws.max_column + 1)}
            if 'BV' not in head or '尺寸' not in head:
                continue
            for k, size in self._size_rows(ws, r, head['尺寸']):
                for name in ('DV', 'BV', 'CV', '調壓閥'):
                    if name in head:
                        self.valve[name, size] = _code(ws.cell(k, head[name]).value)
        for *_, t in self.cells:              # 「門型架70*3」= 一座請 3 個項次 70
            m = re.search(r'門型架(\d+)[*xX×](\d+)', t)
            if m:
                self.gantry = (m[1], int(m[2]))
        return bool(self.valve)

    # ── 氣體 ──
    def column(self, table, gas, size):
        """某個表（盤面 / 超長）裡，這個氣體、管徑的項次。內連（VENT）沒有自己那欄時照 INC。"""
        row, g = table.get(size, {}), norm_gas(gas)
        if g == '內連EP':
            return row.get('VENT-EP') or row.get('INC') or row.get('PN2')
        return row.get(g)

    def point(self, gas):
        g = norm_gas(gas)
        return self.points.get('VENT-EP' if g == '內連EP' else g)


def parse_length(text):
    """回傳公尺。'14M'、'14'、'49055'（mm，1000 以上）都收；空白回傳 None。"""
    if '+' in str(text):         # NG 盤前＋各分支盤後，例如 51+3+5
        v = [parse_length(x) for x in str(text).split('+')]
        if None in v:
            raise ValueError(f'米數看不懂：{text}')
        return round(sum(v), 3)
    s = str(text or '').strip().upper().replace(',', '').rstrip('M').strip()
    if not s:
        return None
    if not re.fullmatch(r'\d+(\.\d+)?', s):
        raise ValueError(f'米數看不懂：{text}')
    v = float(s)
    return round(v / 1000, 3) if v >= 100 else v      # 沒有 100M 以上的管，三位數也是 mm


def billed(text):
    """請款用的米數：無條件捨去到整數 M（51+3+5 這種先加總再捨去）。空白回傳 None。"""
    v = parse_length(text)
    return None if v is None else math.floor(v + 1e-6)


def _extra(length, limit):
    """超過 limit 的整公尺數，不足 1M 捨去（圖上 25880 → 5、21035 → 1）。"""
    return max(0, math.floor(length - limit + 1e-6))


def price(row, book, opt):
    """row: dict(kind, gas, size, length, qty) → ([(冊, 項次, 數量)], 說明)。說明不空白 = 要人看。"""
    kind, gas, size, qty = row['kind'], row.get('gas'), norm_size(row.get('size')), row.get('qty', 1)
    pt = book.point(gas)

    def need(code, what):
        if not code:
            raise ValueError(f'對照表沒有 {what}')
        return code

    try:
        if kind == '自訂':                 # 手動新增直接打項次：3-13、50、NG 1-4、SG 21
            m = re.fullmatch(r'\s*(?:(BG|NG|BA|SG)\s*)?(\d+(?:-\d+)?)\s*', str(row.get('code', '')).upper())
            if not m:
                raise ValueError(f'項次看不懂：{row.get("code", "")}')
            return ([(m[1] or 'BG', m[2], qty)] if qty else []), ''
        if kind == '門型架':
            code, n = need(book.gantry, '門型架')
            return ([('BG', code, n * qty)] if qty else []), ''
        if kind == '調壓閥':               # 沒有盤面的管線才看；qty 0 = 沒有
            code, n = split_code(need(book.valve.get((kind, size)), f'{size} 調壓閥'))
            return ([('BG', code, n * qty)] if qty else []), ''
        if kind == '閥件':
            g = norm_gas(gas)
            if g in ('NG', 'BA'):          # NG 的閥件不另計；BA 的 B.V 看合約有沒有「BV材料」那欄
                code = book.ba_bv.get(size) if g == 'BA' and row['valve'] == 'BV' else None
                return ([('BA', code, qty)] if code else []), ''
            code, n = split_code(need(book.valve.get((row['valve'], size)), f'{size} {row["valve"]}'))
            return [('BG', code, n * qty)], ''
        if kind == '盤面':
            return [('BG', need(book.column(book.panel, gas, size), f'{gas} {size} 盤面'), qty)], ''
        if kind == '軟管':
            # 用末端尺寸；表格沒有的（6mm、8mm）照盤前的尺寸（進盤面前有變徑就用變小後的）
            code = book.hose.get(size) or book.hose.get(norm_size(row.get('pre_size')))
            return [('BG', need(code, f'{size} 軟管'), qty)], ''
        if kind == '主管':
            need(pt, f'氣體 {gas}')
            return [('BG', f'{pt}-{need(book.pre.get(size), size)}', qty)], ''
        L = billed(row.get('length'))
        if L is None:
            return [], '未填米數'
        if L <= 0:
            return [], '不到 1M，捨去後是 0，沒有算進去'
        if kind in ('盤前', '盤後'):
            need(pt, f'氣體 {gas}')
            base, limit = book.pre, opt.max_len
            if kind == '盤後':
                if L >= 16:                                   # 16~20M 有自己的項次，超過 20M 再加超長
                    base = book.post2
                elif opt.site:
                    base, limit = book.post, POST_LIMIT[opt.site]
                elif L < 7:
                    base = book.post
                else:
                    return [], '還沒選廠別（銅鑼／后里），盤後沒有算進去'
            # 后里盤前每開一個 Tee 再算一次基本項次（用主管尺寸），超長只算主管一次
            tees = row.get('tees', 0) if kind == '盤前' and opt.site == '后里' else 0
            out = [('BG', f'{pt}-{need(base.get(size), size)}', qty * (1 + tees))]
            n = _extra(L, limit)
            if n:
                out.append(('BG', need(book.column(book.over, gas, size), f'{gas} {size} 超長'), n * qty))
            return out, ''
        if kind == 'NG':
            for hi, code in book.ng:                     # 級距照表格寫的
                if L <= hi:
                    return [('NG', code, qty)], ''
            hi, code = book.ng[-1]
            out, n = [('NG', code, qty)], _extra(L, hi)
            if n:
                out.append(('NG', need(book.ng_over, 'NG 超長'), n * qty))
            return out, ''
        if kind == 'BA':
            steps = book.ba.get(size)
            if not steps:
                raise ValueError(f'對照表沒有 BA {size}')
            for hi, code in steps:
                if L <= hi:
                    return [('BA', code, qty)], ''
            out, n = [('BA', steps[-1][1], qty)], _extra(L, steps[-1][0])
            if n:
                out.append(('BA', need(book.ba_over.get(size), f'BA {size} 超長'), n * qty))
            return out, ''
        if kind == 'SG':
            a, b, over = book.sg.get((row['pipe'], size), (None, None, None))
            if L <= 45:
                return [('SG', need(a, f'SG {row["pipe"]} {size} 1-45M'), qty)], ''
            out = [('SG', need(b, f'SG {row["pipe"]} {size} 45-80M'), qty)]
            n = _extra(L, 80)
            if n:
                out.append(('SG', need(over, f'SG {row["pipe"]} {size} 超長'), n * qty))
            return out, ''
    except ValueError as e:
        return [], str(e)
    return [], f'不認得的種類 {kind}'


def code_key(c):
    return [int(x) for x in re.findall(r'\d+', c)]


def totals(rows, book, opt):
    t = {}
    for r in rows:
        for b, c, n in price(r, book, opt)[0]:
            t[b, c] = t.get((b, c), 0) + n
    order = {'BG': 0, 'NG': 1, 'BA': 2, 'SG': 3}
    return dict(sorted(t.items(), key=lambda kv: (order[kv[0][0]], '-' not in kv[0][1], code_key(kv[0][1]))))
