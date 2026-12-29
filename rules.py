# -*- coding: utf-8 -*-
"""請款項次規則：項次全部從對照表 Excel 讀，改表格不用改程式。"""
import math
import re
from dataclasses import dataclass

import openpyxl

P_GASES = ('PCDA', 'AN2', 'PN2', 'INC', 'AO2', 'PO2', 'AHE', 'PHE', 'AAR', 'PAR', 'XCDA')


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


class Book:
    def __init__(self, path):
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            bg, sg, ng, mt = wb['BG'], wb['SG'], wb['NG、SG'], wb['材料']
        except KeyError as e:
            raise ValueError(f'對照表缺少工作表：{e}')
        self.pre, self.post, self.post2, self.hose, self.over = {}, {}, {}, {}, {}
        for r in range(3, 15):
            size = norm_size(bg.cell(r, 5).value)
            self.pre[size] = _code(bg.cell(r, 6).value)
            self.post[size] = _code(bg.cell(r, 7).value)      # 1~10M
            self.post2[size] = _code(bg.cell(r, 8).value)     # 16~20M
            self.hose[size] = _code(bg.cell(r, 9).value)
            self.over[size] = {'CDA': _code(bg.cell(r, 12).value), 'GN2': _code(bg.cell(r, 13).value),
                               'GO2': _code(bg.cell(r, 14).value), 'P': _code(bg.cell(r, 15).value)}
        for o in self.over.values():      # 內連的超長表格沒列；盤面項次和 P 類一樣，超長也照 P 類
            o['內連EP'] = o['P']
        self.points = {}
        for r in range(3, 17):
            if bg.cell(r, 2).value:
                self.points[norm_gas(bg.cell(r, 2).value)] = bg.cell(r, 3).value
        self.panel = {}
        for r in range(22, 27):
            self.panel[norm_size(bg.cell(r, 2).value)] = {
                'CDA': _code(bg.cell(r, 3).value), 'GN2': _code(bg.cell(r, 4).value),
                'GO2': _code(bg.cell(r, 5).value), 'P': _code(bg.cell(r, 6).value),
                '內連EP': _code(bg.cell(r, 13).value)}
        self.sg = {}
        for name, c in (('EP', 3), ('COIL', 6), ('CT雙套管', 9), ('雙套管', 12)):
            for r in range(4, 9):
                self.sg[name, norm_size(sg.cell(r, 2).value)] = [_code(sg.cell(r, c + k).value) for k in range(3)]
        self.ng = [_code(ng.cell(r, 4).value) for r in range(3, 7)]
        self.ba = {norm_size(ng.cell(r, 3).value): [_code(ng.cell(r, c).value) for c in range(4, 8)] for r in (12, 13)}
        self.valve = {}
        for r in range(3, 15):
            size = norm_size(mt.cell(r, 2).value)
            for c, k in ((3, 'DV'), (4, 'BV'), (5, 'CV'), (6, '調壓閥')):
                self.valve[k, size] = _code(mt.cell(r, c).value)
        self.gantry = None                # 「門型架70*3」= 一座請 3 個項次 70
        for row in mt.iter_rows(values_only=True):
            for v in row:
                m = re.search(r'門型架\s*(\d+)\s*[*xX×]\s*(\d+)', str(v or ''))
                if m:
                    self.gantry = (m[1], int(m[2]))

    # ── 氣體 ──
    def family(self, gas):
        g = norm_gas(gas)
        if g in ('CDA', 'GN2', 'GO2', '內連EP'):
            return g
        return 'P' if g in P_GASES else None

    def point(self, gas):
        g = norm_gas(gas)
        if g == '內連EP':
            return self.points.get('VENT-EP')
        return self.points.get(g) or (3 if g in P_GASES else None)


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
    fam, pt = book.family(gas), book.point(gas)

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
            return ([('BG', need(book.valve.get((kind, size)), f'{size} 調壓閥'), qty)] if qty else []), ''
        if kind == '閥件':
            return [('BG', need(book.valve.get((row['valve'], size)), f'{size} {row["valve"]}'), qty)], ''
        if kind == '盤面':
            return [('BG', need(book.panel.get(size, {}).get(fam), f'{gas} {size} 盤面'), qty)], ''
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
                out.append(('BG', need(book.over.get(size, {}).get(fam), f'{gas} {size} 超長'), n * qty))
            return out, ''
        if kind == 'NG':
            if L <= 50:
                # 表格寫 1-15 / 15-29 / 30-50，中間的小數照整公尺歸類
                i = 0 if L <= 15 else 1 if L < 30 else 2
                return [('NG', need(book.ng[i], 'NG'), qty)], ''
            out = [('NG', need(book.ng[2], 'NG'), qty)]
            n = _extra(L, 50)
            if n:
                out.append(('NG', need(book.ng[3], 'NG 超長'), n * qty))
            return out, ''
        if kind == 'BA':
            c7, c10, c20, over = book.ba.get(size, [None] * 4)
            steps = [(m, c) for m, c in ((7, c7), (10, c10), (20, c20)) if c]
            if not steps:
                raise ValueError(f'對照表沒有 BA {size}')
            for m, c in steps:
                if L <= m:
                    return [('BA', c, qty)], ''
            out, n = [('BA', steps[-1][1], qty)], _extra(L, steps[-1][0])
            if n:
                out.append(('BA', need(over, f'BA {size} 超長'), n * qty))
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
