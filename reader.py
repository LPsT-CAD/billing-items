# -*- coding: utf-8 -*-
"""讀 CAD 直接輸出的 PDF → 請款明細列（米數留空給人填或由掃描檔帶入）。"""
import re
import unicodedata

import pymupdf

SIZE = r'(?:\d/\d"|\d+"|\d+A|\d+(?:\.\d+)?mm)'
# 內連 = VENT（對照表寫 VANT）：Local Supply 區，或來源直接寫 EXH / VENT
RE_VENT = re.compile(r'^(EXH|VENT|VANT|內連)', re.I)
RE_VALVE = re.compile(rf'({SIZE})\s*([DBC])\.?V(?:\s*\*\s*(\d+))?(\s*SPARE)?')
RE_RED = re.compile(rf'({SIZE})\s*x\s*({SIZE})(?:\s*\*\s*\d+)?')
RE_SLEEVE = re.compile(rf'內套\s*({SIZE}).*?外套\s*({SIZE})')
RE_PIPE = re.compile(rf'({SIZE})\s*SUS\d+L\.?\s*(EP|BA|AP)(\s+Coil\s*tube)?', re.I)
RE_POST = re.compile(rf'({SIZE})\s*(EP|BA|AP|軟管)(?=\s|$)')
RE_EP = re.compile(rf'({SIZE})(?:\s+(\S.*))?$')
RE_SRC = re.compile(rf'^(\S.*?)\s+({SIZE})$')
RE_GAS = re.compile(rf'^(NG|BA|[XP]?CDA|GN2|GO2|[AP](?:N2|O2|He|Ar)|EXH\w*|VENT)\W?(?:\s+{SIZE})?$', re.I)


class Line:
    def __init__(self, words):
        self.words = words
        self.text, self.pos = '', []
        for w in words:
            if self.text:
                self.text += ' '
            self.pos.append(len(self.text))
            self.text += unicodedata.normalize('NFKC', w[4]).replace('”', '"').replace('×', 'x')
        self.y = min(w[1] for w in words)
        self.y1 = max(w[3] for w in words)

    def x_at(self, i):
        """文字第 i 個字的大約 x。"""
        for k in range(len(self.words) - 1, -1, -1):
            if self.pos[k] <= i:
                w = self.words[k]
                return w[0] + (w[2] - w[0]) * min(1, (i - self.pos[k]) / max(1, len(w[4])))
        return self.words[0][0]


def get_lines(page):
    d = {}
    for w in page.get_text('words'):
        if w[3] - w[1] > 3 * (w[2] - w[0]) and len(w[4]) > 2:   # 直書
            continue
        d.setdefault((w[5], w[6]), []).append(w)
    return sorted((Line(sorted(v, key=lambda w: w[0])) for v in d.values()), key=lambda l: (l.y, l.words[0][0]))


def machine_id(lines):
    """圖上最大的那行字，例如 機台編號-1-V2。"""
    best = max((l for l in lines if re.search(r'[A-Z]{3,}\w*\d{3,}', l.text) and 'SUS' not in l.text), key=lambda l: l.y1 - l.y, default=None)
    return best.text if best else ''


def _nearest_above(items, y, slack):
    c = [i for i in items if i['y'] <= y + slack]
    return max(c, key=lambda i: i['y']) if c else None


def vector_marks(page):
    """CAD 線條 → (盤面框 [(x0, y0, x1, y1)], 軟管線圈每一圈的中心 y)"""
    W, H = page.rect.width, page.rect.height
    k = W / 1191 if W > H else W / 842           # 直式 BG 的符號比較小
    panels, coils = [], []
    for g in page.get_drawings():
        r, it = g['rect'], g['items']
        if it and it[0][0] in ('qu', 're'):
            panels.append((r.x0, r.y0, r.x1, r.y1))
        elif it and all(i[0] == 'c' for i in it) and 5 * k < r.width < 16 * k and r.x0 > 0.45 * W:
            coils.append((r.y0 + r.y1) / 2)
    return panels, coils


def parse_page(page, warn):
    lines = get_lines(page)
    if '點料表' in ''.join(l.text for l in lines):
        return None
    W, H = page.rect.width, page.rect.height
    panels, coils = vector_marks(page)
    return parse_layout(lines, W, H, panels, coils, warn)


def parse_layout(lines, W, H, panels, coils, warn, regs=()):
    """lines / 盤面框 / 線圈 / 框外調壓閥 (x, y, 左邊開關閥的 x 或 None) → 明細列。CAD 和掃描檔共用。"""
    text = '\n'.join(l.text for l in lines)
    if not RE_PIPE.search(text):
        return None
    sg = W < H and not re.search(r'\d\s?LPM', text)      # BG 也有直式的，要看內容：BG 每條都寫流量 LPM
    k = W / 595 if sg else W / 1191 if W > H else W / 842
    pipes, eps, reds, valves, posts, srcs, bare, caps = [], [], [], [], [], [], [], []
    local_y = next((l.y for l in lines if 'Local Supply' in l.text), None)
    ep_l, ep_r = (0.36 * W, 0.86 * W) if not sg else (0.72 * W, 0.9 * W)
    for l in lines:
        if sg and l.y > 0.85 * H:
            continue
        t = l.text
        if '盤後CAP' in t.replace(' ', ''):
            caps.append(l.y)

        def cut(rx, fn):
            nonlocal t
            for m in rx.finditer(t):
                fn(m, l.x_at(m.start()), l.x_at(m.end()))
            t = rx.sub(lambda m: '\0' * len(m.group()), t)

        cut(RE_SLEEVE, lambda m, a, b: pipes.append(dict(x=a, x1=b, y=l.y, size=m[2], mat='EP', pipe='雙套管')))
        cut(RE_PIPE, lambda m, a, b: pipes.append(dict(x=a, x1=b, y=l.y, size=m[1], mat=m[2].upper(),
                                                       pipe='COIL' if m[3] else 'EP')))
        cut(RE_RED, lambda m, a, b: reds.append(dict(x=(a + b) / 2, y=l.y, a=m[1], b=m[2])))
        cut(RE_VALVE, lambda m, a, b: valves.append(dict(x=a, y=l.y, size=m[1], valve=m[2] + 'V',
                                                         qty=int(m[3] or 1), spare=bool(m[4]))))
        cut(RE_POST, lambda m, a, b: posts.append(dict(x=a, y=l.y, size=m[1], hose=m[2] == '軟管')))
        rest = t.replace('\0', ' ')
        m = RE_EP.search(rest)
        if m and ep_l < l.x_at(m.start()) < ep_r:
            name = (m[2] or '').strip()
            eps.append(dict(x=l.x_at(m.start()), y=l.y, h=l.y1 - l.y, size=m[1], name=name))
            if name or l.x_at(m.start()) > 0.6 * W:
                continue
        s = t.strip()
        # 圖面緊湊時氣源點會偏右，認得出氣體名稱的放寬到 0.42
        if l.words[-1][2] < (0.3 if sg else 0.42 if RE_GAS.match(s) else 0.23) * W:
            m = RE_SRC.match(s)
            if m and '\0' not in s:
                srcs.append(dict(y=l.y, gas=m[1], size=m[2]))
            elif local_y and l.y > local_y and re.match(rf'^{SIZE}\s+\S', s):
                srcs.append(dict(y=l.y, gas='INC', size=s.split()[0]))
            elif re.fullmatch(r'(NG|BA|CDA|GN2|GO2|[AP](?:N2|O2|He|Ar)|XCDA)\W?', s, re.I):
                srcs.append(dict(y=l.y, gas=re.sub(r'\W', '', s), size=''))      # 沒寫管徑的氣源點
        elif re.fullmatch(SIZE, s) and not sg and l.x_at(0) < 0.6 * W:
            bare.append(dict(x=l.words[0][0], y=l.y, size=s))
    if not eps or not pipes:
        warn('找不到管線或終點')
        return None
    # 終點左緣是同一欄，但每種版面位置不同：挑「有寫編號」最多的那一欄，都沒寫就挑最多、最右邊的
    near = lambda x: [e for e in eps if abs(e['x'] - x) < 25 * k]
    named = lambda e: bool(re.match(r'[A-Za-z]{2,}\w*-|Main', e['name']))
    col = max((e['x'] for e in eps), key=lambda x: (sum(map(named, near(x))), len(near(x)), x))
    eps = sorted(near(col), key=lambda e: e['y'])
    bare = [b for b in bare if abs(b['x'] - col) > 25 * k]
    pipes.sort(key=lambda p: p['y'])
    # 氣體那行認不出來時，從正下方的點位編號判斷（A3-2-GO2-L10-…），不然會默默歸到上一個氣體
    for l in lines:
        m = re.match(r'^\S*?-([A-Z][A-Za-z0-9]*)-?L\d+-\S', l.text)
        if m and not sg and l.words[-1][2] < 0.42 * W and not (local_y and l.y > local_y) \
                and not any(0 < l.y - s['y'] < 32 * k for s in srcs):
            g = {'DA': 'CDA', 'N2': 'GN2', 'O2': 'GO2', 'N2LP': 'PN2'}.get(m[1], m[1])
            srcs.append(dict(y=l.y - 23 * k, gas=g, size=''))
            warn(f'{l.text} 上面的氣體看不清楚，先照點位當作 {g}，請確認氣體和管徑')
    srcs.sort(key=lambda s: s['y'])
    for e in eps:
        e.update(reg=None, reg_dv=False, panel=None, hose=False, cap=False, reds=[], post=None)
    for i, e in enumerate(eps):         # CDA Gun / Air Gun / N2 Gun：寫在終點編號下面那行
        end = eps[i + 1]['y'] if i + 1 < len(eps) else e['y'] + 60 * k
        e['gun'] = any(re.search(r'(?<![a-z])gun(?![a-z])', l.text, re.I) and e['y'] - 5 * k < l.y < end - 5 * k
                       and l.words[-1][2] > e['x'] for l in lines)
    # 來源的點位編號 = 氣體那行正下方
    for s in srcs:
        below = [l for l in lines if 0 < l.y - s['y'] < 32 * k and l.words[-1][2] < (0.32 if sg else 0.42) * W]
        s['id'] = below[0].text if below else ''

    slack = 14 * k
    if not sg:
        for x0, y0, x1, y1 in panels:
            if 38 * k < x1 - x0 < 110 * k and 15 * k < y1 - y0 < 50 * k and 0.28 * W < x0 < 0.6 * W:
                e = _nearest_above(eps, (y0 + y1) / 2, 0)
                if e:
                    e['panel'] = (x0, x1)
        for x, y, dv in regs:
            e = _nearest_above(eps, y, 0)
            if e and not e['panel']:
                e['reg'] = (x - 20 * k, x + 20 * k)
                # 左邊的開關閥另請 D.V；旁邊已經寫了 D.V 字樣的由文字那邊算，不重複
                e['reg_dv'] = dv is not None and not any(v['valve'] == 'DV' and abs(v['x'] - dv) < 40 * k and abs(v['y'] - y) < 28 * k for v in valves)
        loops = {}
        for y in [] if callable(coils) else coils:
            e = _nearest_above(eps, y, 0)
            if e and y - e['y'] < 40 * k:
                loops[id(e)] = loops.get(id(e), 0) + 1
        for e in eps:
            i = eps.index(e)
            e['hose'] = coils(e, eps[i + 1]['y'] if i + 1 < len(eps) else 1e9) if callable(coils) else loops.get(id(e), 0) >= 12
        for c in caps:
            e = _nearest_above(eps, c, slack)
            if e:
                e['cap'] = True
        for q in posts:
            e = _nearest_above(eps, q['y'], slack)
            if e and q['x'] > 0.36 * W:
                e['post'] = q['size']
                e['hose'] = e['hose'] or q['hose']
    for r in reds:
        e = _nearest_above(eps, r['y'], slack)
        if e:
            e['reds'].append(r)

    rows = []
    owner = lambda y: _nearest_above(srcs, y, 16 * k)

    def add(kind, e, **kw):
        rows.append(dict(kind=kind, length='', qty=1, ep=e['name'] if e else '', epi=eps.index(e) if e else None, **kw))

    done_src = set()
    for n, p in enumerate(pipes):
        nxt = pipes[n + 1]['y'] if n + 1 < len(pipes) else 1e9
        mine = [e for e in eps if p['y'] - slack <= e['y'] < nxt - slack]
        s = owner(p['y'])
        is_local = local_y is not None and p['y'] > local_y
        if is_local and s and s['y'] < local_y:
            s = None
        gas = s['gas'] if s else ''
        if is_local or RE_VENT.match(gas):
            gas = '內連' if sg else '內連EP'         # VENT 一律算 EP
        base = dict(gas=gas, src=s['id'] if s else '')
        if not s and not sg and not is_local:
            warn(f'{p["size"]} 管線找不到氣源點')
        if not mine:
            warn(f'{gas} {p["size"]} 管線找不到終點')
            continue
        first = mine[0]
        if sg:
            if len(mine) > 1:
                warn(f'{gas} 有 {len(mine)} 個終點共用一條管，請確認數量')
            add('SG', first, size=p['size'], pipe=p['pipe'], **base)
            continue
        g = gas.upper()
        if s and id(s) not in done_src:
            done_src.add(id(s))
            same = [q for q in pipes if owner(q['y']) is s and q['size'] == s['size']]
            if s['size'].endswith('A') and not same and g not in ('NG', 'BA'):
                add('主管', None, size=s['size'], at=(0.085 * W, s['y'] + 8 * k), **base)
                # 分歧那段算 1 個；前面另外標「15A BA」的那段管子再算 1 個
                if any(q['size'] == s['size'] and q['x'] < 0.35 * W and abs(q['y'] - s['y']) < slack for q in posts):
                    rows[-1]['qty'] = 2
        if g in ('NG', 'BA'):
            add(g, first, size=p['size'], **base)
            rows[-1]['branches'] = [eps.index(e) for e in mine if (e['panel'] or e['reg']) and not e['cap']] if g == 'NG' else []
            continue
        add('盤前', first, size=p['size'], **base)
        # 盤前開 Tee：一條管接 n 個盤面（或沒外框的調壓閥）= 開 n-1 個。后里每個 Tee 再算一次，銅鑼不算
        rows[-1]['tees'] = max(0, sum(bool(e['panel'] or e['reg']) for e in mine) - 1)
        gun = len(mine) == 1 and first['gun']           # gun 整條算一次，不分盤前盤後
        if gun:
            rows[-1].update(gun=True, branches=[eps.index(first)] if (first['panel'] or first['reg']) and not first['cap'] else [])
        shared = None
        for e in mine:
            div = e['panel'] or e['reg']         # 沒有外框的調壓閥和盤面一樣，是盤前、盤後的分界
            if div:
                size = p['size']
                for r in e['reds']:
                    if p['x'] + 40 * k < r['x'] < div[0] + 5 * k and r['a'] == size:
                        size = r['b']
                add('盤面' if e['panel'] else '調壓閥', e, size=size, **base)
                if not e['panel']:
                    rows[-1]['doubt'] = True
                    if e['reg_dv']:
                        add('閥件', None, size=size, valve='DV', **base)
                shared = (size, div[1])
            if shared and not e['cap'] and not (gun and not e['hose']):
                size = shared[0]
                mid = (shared[1] + e['x']) / 2 + 20 * k
                for r in e['reds']:
                    if shared[1] - 5 * k < r['x'] < mid and r['a'] == size:
                        size = r['b']
                size = e['post'] or size
                if e['hose']:
                    add('軟管', e, size=e['size'], pre_size=shared[0], at=(e['x'] - 0.05 * W, e['y'] + 20 * k), **base)
                else:
                    add('盤後', e, size=size, **base)
            elif e['hose']:
                add('軟管', e, size=e['size'], pre_size=p['size'], at=(e['x'] - 0.05 * W, e['y'] + 20 * k), **base)
        # 沒找到盤面也沒找到調壓閥的大管，留一列 0，讓人自己勾
        if not shared and p['size'] not in ('1/4"', '3/8"', '1/2"'):
            add('調壓閥', first, size=p['size'], **base)
            rows[-1].update(qty=0, doubt=False)
        if not shared and len(mine) > 1:
            warn(f'{gas} 一條管接 {len(mine)} 個終點但沒有盤面，請確認米數')

    if not sg:
        for b in bare:       # 管線中間只寫尺寸的閥（沒有 D.V 字樣）
            s = owner(b['y'])
            if any(abs(x - b['x']) < 35 * k and abs(y - b['y']) < 35 * k for x0, y, dv in regs for x in (x0, dv) if x):
                continue     # 這個尺寸標的是調壓閥，不是 D.V
            if s and 0.35 * W < b['x'] < 0.6 * W:
                v = 'BV' if s['gas'].upper() == 'CDA' else 'DV'
                valves.append(dict(x=b['x'], y=b['y'], size=b['size'], valve=v, qty=1, spare=False))
                warn(f'{s["gas"]} 管線中間只標 {b["size"]}，當作 {v}，請確認')
        for v in valves:
            s = owner(v['y'])
            if s and s['gas'].upper() in ('NG', 'BA'):
                continue     # NG、BA 的閥件手寫都沒有另計
            rows.append(dict(kind='閥件', gas=s['gas'] if s else '', src=s['id'] if s else '', size=v['size'],
                             valve=v['valve'], qty=v['qty'], length='', ep='SPARE' if v['spare'] else '', epi=None))
    marks = re.findall(r'門型架(?:\s*[xX*×]\s*(\d+))?', text)
    rows.append(dict(kind='門型架', gas='', src='', size='', qty=max([int(m or 1) for m in marks], default=0), length='',
                     ep='', epi=None, doubt=bool(marks)))
    # 銅鑼圖號有 F16N；后里的點位是 R1- / A1- / A3-2- 這類開頭
    site = '銅鑼' if 'F16N' in text or re.search(r'\bMB-P\d', text) else '后里' if re.search(r'\b[RA]\d-(?:\d-)?[A-Z0-9]+-L\d', text) else ''
    return dict(title=machine_id(lines), sg=sg, rows=rows, site=site,
                eps=[dict(name=e['name'], y=e['y'], x=e['x'], size=e['size'], panel=bool(e['panel'] or e['reg'])) for e in eps],
                div_x=[sum(e['panel'] or e['reg']) / 2 for e in eps if e['panel'] or e['reg']], size=(W, H))


def read_pdf(path):
    """→ (pages, warnings)"""
    pages, warns = [], []
    with pymupdf.open(path) as d:
        if not any(p.get_text().strip() for p in d):
            raise ValueError('這份 PDF 沒有文字（可能是掃描檔），請放 CAD 直接輸出的 PDF')
        for i, p in enumerate(d):
            r = parse_page(p, lambda m, n=i + 1: warns.append(f'第 {n} 頁：{m}'))
            if r:
                r['no'] = i + 1
                r['path'] = str(path)
                pages.append(r)
    return pages, warns
