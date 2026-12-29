# -*- coding: utf-8 -*-
"""手寫掃描檔 → 把紅筆米數帶進 CAD 讀到的明細列。帶入的值一律要人核對，所以同時留下手寫截圖。"""
import difflib
import logging
import re
import sys
from pathlib import Path

import cv2
import numpy as np
import pymupdf

import reader

TUBE = r'(?:1/4|3/8|1/2|3/4|5/8)'

_engine = None


def _ocr():
    global _engine
    if _engine is None:
        logging.disable(logging.WARNING)
        from rapidocr import RapidOCR
        _engine = RapidOCR()
    return _engine


def load_images(path):
    """每頁轉成長邊 2338 的 BGR 圖（A4 200 DPI）。"""
    if str(path).lower().endswith('.pdf'):
        with pymupdf.open(path) as d:
            for p in d:
                z = 2338 / max(p.rect.width, p.rect.height)
                px = p.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False)
                yield cv2.cvtColor(np.frombuffer(px.samples, np.uint8).reshape(px.h, px.w, 3), cv2.COLOR_RGB2BGR)
    else:
        im = cv2.imdecode(np.fromfile(str(path), np.uint8), 1)
        if im is None:
            raise ValueError('圖片打不開')
        z = 2338 / max(im.shape[:2])
        yield cv2.resize(im, None, fx=z, fy=z, interpolation=cv2.INTER_AREA if z < 1 else cv2.INTER_CUBIC)


def _key(name):
    s = re.sub(r'[^A-Z0-9]', '', name.upper())
    return s.translate(str.maketrans('OILQSZB', '0110528'))


def printed(im):
    """黑字（去掉彩色筆跡）→ [(文字, x0, y0, x1, y1)]"""
    hsv = cv2.cvtColor(im, cv2.COLOR_BGR2HSV)
    clean = im.copy()
    clean[cv2.dilate(((hsv[..., 1] > 70) & (hsv[..., 2] > 60)).astype(np.uint8), np.ones((3, 3))) > 0] = 255
    res = _ocr()(clean, use_det=True, use_cls=False, use_rec=True)
    if res.txts is None:
        return []
    return [(t, b[:, 0].min(), b[:, 1].min(), b[:, 0].max(), b[:, 1].max()) for t, b in zip(res.txts, res.boxes)]


def upright(im):
    """掃描時放橫、放反的自動轉正。回傳 (轉正的圖, 印刷字)。"""
    good = lambda ws: sum(bool(re.search(r'SUS\s?\d{3}|\d\s?LPM|TOOL ID|MICAP|DRAWING', w[0])) for w in ws)
    words = printed(im)
    long = [w for w in words if len(w[0]) >= 4]
    tall = sum(w[4] - w[2] > 1.5 * (w[3] - w[1]) for w in long)
    if tall > 0.5 * len(long):
        turns = (cv2.ROTATE_90_COUNTERCLOCKWISE, cv2.ROTATE_90_CLOCKWISE)
    elif good(words) < 2:
        turns = (cv2.ROTATE_180,)
    else:
        return im, words
    best = (0 if tall > 0.5 * len(long) else good(words), im, words)
    for t in turns:
        q = cv2.rotate(im, t)
        ws = printed(q)
        # 轉錯方向時字是倒的，雖然也是橫的但讀不出這些字
        if good(ws) > best[0]:
            best = (good(ws), q, ws)
        if good(ws) >= 3:
            break
    return best[1], best[2]


def read_number(text, score, post):
    """OCR 文字 → (米數字串, 是否存疑)；不是米數回傳 None。"""
    t = text.upper().replace(' ', '')
    if '-' in t or len(re.findall('[PAREHKTFU]', t)) >= 2:
        return None                      # 紅字項次（1-4）、SPARE
    m = re.match(r'[\dSOILZ>|]+', t)
    if not m:
        return '', True
    d = m[0].translate(str.maketrans('SOILZ>|', '5011221'))
    if len(d) >= 4:
        return d[:5], score < 0.95
    doubt = score < 0.9 or m[0] != d
    if len(d) == 3 or (post and len(d) == 2):
        if d.endswith('1'):              # M 的第一筆被當成 1：161M → 16M
            return d[:-1] + 'M', True
        doubt = True
    if d.endswith('1'):                  # 27 常被認成 21
        doubt = True
    return d + 'M', doubt


def ink_mask(im, color):
    """某個顏色的筆跡。紅筆用原本的門檻；其他顏色看色相，並去掉長橫線（掃描後的管線常偏藍）。"""
    b, g, r = [im[..., k].astype(int) for k in range(3)]
    red = (r - g > 45) & (r - b > 25)
    if color == '紅':
        return red.astype(np.uint8)
    h, s, v = cv2.split(cv2.cvtColor(im, cv2.COLOR_BGR2HSV))
    lo, hi = {'藍': (90, 135), '綠': (36, 90), '紫': (135, 165), '橘': (8, 36)}[color]
    m = ((h >= lo) & (h < hi) & (s > 60) & (v < 245) & ~red).astype(np.uint8)
    line = cv2.morphologyEx(m, cv2.MORPH_OPEN, np.ones((1, 60), np.uint8))
    return m & ~cv2.dilate(line, np.ones((3, 3), np.uint8))


def ink_marks(im, color):
    """筆跡 → [dict(x, y, text, score, box)]"""
    m = cv2.morphologyEx(ink_mask(im, color), cv2.MORPH_CLOSE, np.ones((2, 2), np.uint8))
    n, lab, st, _ = cv2.connectedComponentsWithStats(cv2.dilate(m, np.ones((9, 31), np.uint8)))
    out = []
    for k in range(1, n):
        x, y, w, h = st[k][:4]
        sub = m[y:y + h, x:x + w] * (lab[y:y + h, x:x + w] == k)
        if sub.sum() < 120 or h < 22 or w < 55 or x + w / 2 < 0.2 * im.shape[1]:
            continue
        c = cv2.copyMakeBorder(cv2.dilate(sub.astype(np.uint8), np.ones((2, 2), np.uint8)) * 255, 14, 14, 14, 14,
                               cv2.BORDER_CONSTANT)
        c = cv2.cvtColor(255 - cv2.GaussianBlur(c, (3, 3), 0), cv2.COLOR_GRAY2BGR)
        res = _ocr()(c, use_det=False, use_cls=False)
        out.append(dict(x=x + w / 2, y=y + h / 2, box=(x, y, x + w, y + h),
                        text=res.txts[0] if res.txts else '', score=float(res.scores[0]) if res.txts else 0.0))
    return out


def black_marks(words):
    """黑筆和印刷字同色，只能從整頁辨識的字裡挑出像米數的。沒有信心值，一律存疑。"""
    return [dict(x=(x0 + x1) / 2, y=(y0 + y1) / 2, box=(int(x0), int(y0), int(x1), int(y1)), text=t, score=0.5)
            for t, x0, y0, x1, y1 in words if y1 - y0 < 90]


def find_gantry(page, im):
    """手寫的「門型架×1」「70×3」。字跡常認成「阿型某」，所以只看其中一個字；讀到一律標存疑。"""
    row = next((r for r in page['rows'] if r['kind'] == '門型架'), None)
    if page['sg'] or row is None or row['qty']:
        return
    for color in ('藍', '紅'):
        for m in ink_marks(im, color):
            t = m['text'].replace(' ', '')
            a, b = re.search(r'[型架].{0,2}?[xX×*](\d)', t), re.match(r'70[xX×*](\d+)', t)
            n = int(a[1]) if a else int(b[1]) // 3 if b else 0
            if n:
                row.update(qty=n, doubt=True)
                return


def locate(page, im, ys, px, got=(), z=None):
    """記下整張圖和每個米數在圖上的位置（boxes），給核對畫面用；沒讀到的放在應該出現的地方。"""
    W = im.shape[1]
    page['jpg'] = cv2.imencode('.jpg', im, [cv2.IMWRITE_JPEG_QUALITY, 88])[1].tobytes()
    z = z or (1 if page.get('scan_read') else None)      # 讀圖座標 → 這張圖；掃描檔配 CAD 時版面可能不同，不標
    for r in page['rows']:
        r['tag'] = (r['at'][0] * z, r['at'][1] * z) if z and r.get('at') else None
        # parts：一格一個米數。NG、gun 是盤前＋後面每一段，其他只有一格
        r['parts'] = []
        for where, n in [(None, 0)] + [('branch', b) for b in r.get('branches', [])]:
            m = next((m for m, t in got if t[0] is r and ((t[1] == 'branch' and t[2] == n) if where else t[1] != 'branch')), None)
            if m:
                r['parts'].append(dict(box=tuple(int(v) for v in m['box']), text=m['val'][0], hand=True))
            elif r['epi'] is not None:
                e = page['eps'][n if where else r['epi']]
                y = ys[n if where else r['epi']] - 12
                x = 0.62 * W if page['sg'] else px + 0.07 * W if where or r['kind'] == '盤後' else \
                    px - 0.07 * W if e['panel'] and r['kind'] != '調壓閥' else px
                r['parts'].append(dict(box=(int(x - 45), int(y - 22), int(x + 45), int(y + 22)), text=''))
        r['boxes'] = [q['box'] for q in r['parts']]


def attach_cad(page):
    """CAD 直接輸出的 PDF：畫成圖，位置照文字座標換算。"""
    with pymupdf.open(page['path']) as d:
        p = d[page['no'] - 1]
        z = 2338 / max(p.rect.width, p.rect.height)
        q = p.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False)
        im = cv2.cvtColor(np.frombuffer(q.samples, np.uint8).reshape(q.h, q.w, 3), cv2.COLOR_RGB2BGR)
    px = float(np.median(page['div_x'])) * z if page['div_x'] else 0.47 * im.shape[1]
    locate(page, im, [e['y'] * z for e in page['eps']], px, z=z)


def like_length(text):
    """看起來確實是米數（14M、49055）才回傳那一段；項次（3-13、50×4、27）不算。"""
    m = re.match(r'([\dSOILZ|]{1,2}M|\d{4,5}(?!\d))(?![A-Z])', text.upper().replace(' ', ''))
    return m[1] if m and re.search(r'\d', m[1]) else None


def assign(marks, slots, skip=110):
    """依高度由上到下配對（不交叉）。slots: [(y, 目標)]，手寫通常在線上方一點。"""
    marks, slots = sorted(marks, key=lambda m: m['y']), sorted(slots, key=lambda s: s[0])
    a, b = len(marks), len(slots)
    D = np.zeros((a + 1, b + 1))
    D[:, 0] = np.arange(a + 1) * skip
    for i in range(1, a + 1):
        for j in range(1, b + 1):
            D[i, j] = min(D[i, j - 1], D[i - 1, j] + skip, D[i - 1, j - 1] + abs(marks[i - 1]['y'] - slots[j - 1][0]))
    out, i, j = [], a, b
    while i and j:
        if D[i, j] == D[i, j - 1]:
            j -= 1
        elif D[i, j] == D[i - 1, j] + skip:
            i -= 1
        else:
            out.append((marks[i - 1], slots[j - 1][1]))
            i, j = i - 1, j - 1
    return out[::-1]


def match_eps(page, words, shape):
    """CAD 終點 ↔ 掃描頁終點。回傳 (相符數, 每個終點在掃描頁的 y)。"""
    found = []
    for t, x0, y0, x1, y1 in words:
        m = re.search(r'([A-Za-z]{2,}\d*-[A-Z]+-\s*\d+)', t)
        if m and x0 > 0.4 * shape[1]:
            found.append((_key(m[1]), y0))
    found.sort(key=lambda f: f[1])
    a, b = [_key(e['name'].split('  ')[0].split(' ')[0]) for e in page['eps']], [f[0] for f in found]
    pairs = []
    for i, j, n in difflib.SequenceMatcher(None, a, b, autojunk=False).get_matching_blocks():
        pairs += [(i + k, j + k) for k in range(n) if a[i + k]]
    if len(pairs) < 2:
        return len(pairs), None
    fit = np.polyfit([page['eps'][i]['y'] for i, _ in pairs], [found[j][1] for _, j in pairs], 1)
    ys = [float(np.polyval(fit, e['y'])) for e in page['eps']]
    for i, j in pairs:
        ys[i] = found[j][1]
    return len(pairs), ys


def fill_page(page, im, words, ys):
    """把米數填進 page['rows']，row 會多 crop（手寫截圖）、doubt（存疑）。回傳沒配到的筆跡數。"""
    H, W = im.shape[:2]
    panel_x = [(x0 + x1) / 2 for t, x0, _, x1, _ in words if re.search('VCR|SWG', t) and 0.3 * W < x0 < 0.6 * W]
    px = float(np.median(panel_x)) if panel_x else 0.47 * W
    if not panel_x and page.get('scan_read') and page['div_x']:
        px = float(np.median(page['div_x']))         # 沒有 VCR / SWG 字時，用調壓閥的位置分前後
    up = 12       # 手寫中心大約在終點字頂上方
    slots = [(ys[r['epi']] - up, (r, 'pre', 0)) for r in page['rows'] if r['kind'] in ('盤前', 'NG', 'BA', 'SG') and r['epi'] is not None]
    after = []
    if not page['sg']:
        after = [(ys[r['epi']] - up, (r, 'post', 0)) for r in page['rows'] if r['kind'] in ('盤後', '軟管')]
        for r in page['rows']:
            if r.get('branches'):
                after += [(ys[i] - up, (r, 'branch', i)) for i in r['branches']]
    key = lambda s: (id(s[1][0]), *s[1][1:])
    filled, total = {}, 0

    def usable(m):
        x0, y0, x1, y1 = m['box']
        return not (y1 - y0 > 60 and (x1 - x0) / (y1 - y0) < 1.7) and min(ys) - 90 < m['y'] < max(ys) + 60

    def place(marks, sure):
        """把一種顏色的筆跡放進還空著的位置。"""
        nonlocal total
        good = []
        for m in marks:
            m['val'] = read_number(m['text'], m['score'], m['x'] > px and not page['sg'])
            if m['val'] is not None:
                m['val'] = (m['val'][0], m['val'][1] or not sure)
                good.append(m)
        total += len(good)
        got = assign(good if page['sg'] else [m for m in good if m['x'] < px], [s for s in slots if key(s) not in filled])
        for m, t in got:
            filled[key((0, t))] = (m, t)
        if not page['sg']:
            free = [s for s in after if key(s) not in filled]
            free += [s for s in slots if not page['eps'][s[1][0]['epi']]['panel'] and key(s) not in filled]
            for m, t in assign([m for m in good if m['x'] >= px], free):
                filled[key((0, t))] = (m, t)

    need = [s for s in slots + after if s[1][0]['kind'] != '軟管']
    missing = lambda: any(key(s) not in filled for s in need)
    clear = lambda marks: [dict(m, text=like_length(m['text'])) for m in marks if like_length(m['text'])]
    red = [m for m in ink_marks(im, '紅') if usable(m)]
    if len(clear(red)) >= max(1, 0.3 * len(need)):
        place(red, True)
    # 米數不是紅色，或有幾個換了筆：其他顏色只收明顯是米數的，避免把項次當米數
    if missing():
        marks = [[m for m in clear(ink_marks(im, c)) if usable(m)] for c in ('藍', '綠', '紫', '橘')] + [clear(red)]
        marks.sort(key=len, reverse=True)            # 米數最多的顏色先放
        for g in marks + [[m for m in clear(black_marks(words)) if usable(m)]]:
            if missing():
                place(g, False)                      # 一律標存疑
    got = sorted(filled.values(), key=lambda g: (g[1][1] == 'branch', g[0]['y']))
    for r in page['rows']:
        r.pop('crop', None), r.pop('doubt', None)
    for m, (r, where, _) in got:
        if r['kind'] == '軟管':
            continue                     # 軟管以支計，不用米數
        val, doubt = m['val']
        x0, y0, x1, y1 = m['box']
        crop = im[max(0, y0 - 12):y1 + 12, max(0, x0 - 25):x1 + 25]
        if where == 'branch' and r.get('crop') is not None:
            h = max(r['crop'].shape[0], crop.shape[0])
            pad = lambda c: cv2.copyMakeBorder(c, 0, h - c.shape[0], 0, 0, cv2.BORDER_CONSTANT, value=(255,) * 3)
            r['crop'] = np.hstack([pad(r['crop']), pad(crop)])
            r['length'] = f'{r["length"]}+{val}'
            r['doubt'] = r['doubt'] or doubt
        else:
            r['crop'], r['length'], r['doubt'] = crop, val, doubt
    for r in page['rows']:               # NG、gun 要盤前＋後面每段都讀到才算完整
        if r.get('branches') and r.get('crop') is not None and sum(t[0] is r for _, t in got) < 1 + len(r['branches']):
            r['doubt'] = True
    locate(page, im, ys, px, got)
    find_gantry(page, im)
    return max(0, total - len(got))


def tidy(t):
    """印刷字 OCR 的固定毛病：引號、黏字、英吋號漏掉。"""
    t = re.sub(r"[°′’‘”“*'](?=\s|$|[A-Zx])", '"', t.replace('×', 'x').replace('内', '內')) if re.search(TUBE, t) else t
    t = re.sub(rf'({TUBE})(?!["\d/])', r'\1"', t)
    t = re.sub(rf'({TUBE}"|\b\d+mm)(?=[A-Za-z])(?!x\d)', r'\1 ', t)
    # 氣源點後面的閥件符號 ⋈ 常被讀成 X、又、I 黏在尾巴
    t = re.sub(rf'^((?:NG|BA|X?CDA|GN2|GO2|[AP](?:N2|O2|He|Ar))\s*(?:{TUBE}"|\d\dA)?)\s*[XxI|1又区><]{{1,3}}$', r'\1', t)
    t = re.sub(rf'^([A-Za-z0-9%/]*?[A-Za-z]\d?)({TUBE}"|(?:15|20|25|32|40|50|65)A)$', r'\1 \2', t)
    return re.sub(r'\bCI(?=F|\d|$)', 'Cl', t)


def raster_marks(im, words):
    """掃描影像 → (盤面框, 判斷某終點是不是軟管的函式)"""
    H, W = im.shape[:2]
    gray = cv2.cvtColor(im, cv2.COLOR_BGR2GRAY)
    ink, faint = (gray < 150).astype(np.uint8), (gray < 235).astype(np.uint8)     # 盤面框線很淡
    # 盤面：上下兩條一樣長的橫線
    n, _, st, _ = cv2.connectedComponentsWithStats(cv2.morphologyEx(
        cv2.dilate(faint, np.ones((3, 1), np.uint8)), cv2.MORPH_OPEN, np.ones((1, 40), np.uint8)))
    seg = [tuple(int(v) for v in s[:4]) for s in st[1:] if 80 < s[2] < 210 and s[3] < 12 and 0.28 * W < s[0] < 0.6 * W]
    panels = [(a[0], a[1], a[0] + a[2], b[1] + b[3]) for a in seg for b in seg
              if 38 < b[1] - a[1] < 95 and 0.3 < (b[1] - a[1]) / a[2] < 0.52 and abs(a[0] - b[0]) < 10 and abs(a[2] - b[2]) < 14]
    # 框線斷掉時，用框內左上角的 VCR / SWG 字補
    for t, x0, y0, x1, y1 in words:
        if re.search('VCR|SWG|SVG', t) and 0.33 * W < x0 < 0.6 * W and y1 - y0 < 30 \
                and not any(p[0] - 10 < x0 < p[2] and p[1] - 15 < y0 < p[3] for p in panels):
            x = x1 - 75                  # 字尾到框左緣的距離固定，字頭常漏讀
            panels.append((x, y0 - 5, x + 138, y0 + 53))
    hsv = cv2.cvtColor(im, cv2.COLOR_BGR2HSV)
    ink[cv2.dilate((hsv[..., 1] > 90).astype(np.uint8), np.ones((3, 3), np.uint8)) > 0] = 0      # 彩色筆跡

    tall = [y1 - y0 for t, _, y0, _, y1 in words if re.search(r'SUS\s?\d{3}', t)]
    q = float(np.median(tall)) / 39 if tall else 1.0         # 字的大小，1 = 一般圖面

    # 流量、管徑那些印刷字先塗掉，不然下一條的字會被當成線圈
    for t, x0, y0, x1, y1 in words:
        if re.search(r'LPM|軟管|SUS|[DBC]\.V|^L[B\d]\d$|^\d/\d"|\d/\d"\s?(?:EP|BA|AP)', t):
            ink[max(0, int(y0)):int(y1), max(0, int(x0)):int(x1)] = 0

    def hose(e, end):
        """終點左側、流量字下方那段：線圈橫著切會密集黑白交錯，一般管線不會。"""
        y, x = int(e['y']), e['x']
        a, b, c = int(30 * q), int(58 * q), int(78 * q)
        st = ink[y + a:max(y + b, min(y + c, int(min(end, 1e6)) - int(18 * q))), int(x - 0.09 * W):int(x - 0.045 * W)].astype(np.int8)     # 終點字有兩三行時會離線圈比較遠
        if st.shape[0] < 5 or st.shape[1] < 20:
            return False
        waves = (np.diff(st, axis=1) == 1).sum(axis=1)
        return int((waves >= st.shape[1] / 15).sum()) >= max(3, 5 * min(q, 1))
    return panels, hose


def find_symbols(im, widths=()):
    """整頁的調壓閥符號 → [(x, y, 對應的盤面寬, 上框線比例, 下框線比例, 左邊有沒有開關閥)]。和旁邊的開關閥（T 形把手）比，要更像調壓閥。"""
    here = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
    t = cv2.imdecode(np.fromfile(str(here / 'valves.png'), np.uint8), 0)
    reg, other = t[:, :t.shape[1] // 2], t[:, t.shape[1] // 2:]
    H, W = im.shape[:2]
    x0 = int(0.2 * W)
    gray = cv2.cvtColor(im, cv2.COLOR_BGR2GRAY)
    g = gray[:, x0:int(0.8 * W)]
    hits = []
    # 每種圖面縮放不同：頁面上找得到盤面框就照它的寬度，找不到才全部試
    typical = float(np.median(widths)) if len(widths) else 0
    scales = [typical * q for q in (0.94, 1, 1.06)] if typical else (106, 112, 119, 125, 132, 139, 147, 156, 166, 177, 188, 199)
    for w in scales:
        size = [cv2.resize(a, None, fx=w / 509, fy=w / 509, interpolation=cv2.INTER_AREA) for a in (reg, other)]
        a, b = [cv2.matchTemplate(g, q, cv2.TM_CCOEFF_NORMED) for q in size]
        b = cv2.dilate(b, np.ones((5, 5), np.uint8))
        d = round(0.31 * w)                      # 開關閥在調壓閥左邊這麼遠
        h, v = size[0].shape
        hits += [(float(a[y, x]), x0 + x + v / 2, y + h * 0.65, w, bool(b[y, max(0, x - d - 3):max(1, x - d + 4)].max() > 0.6)) for y, x in zip(*np.where((a > 0.79) & (a > b)))]
    faint, out = gray < 235, []

    def cover(y, a, b):
        """這個高度附近，橫線蓋住多少寬度（容許掃描歪斜）。"""
        band = faint[max(0, int(y) - 5):int(y) + 6, max(0, int(a)):int(b)]
        return float(max((band[k:k + 3].any(axis=0).mean() for k in range(len(band) - 2)), default=0))
    for s, x, y, w, left_valve in sorted(hits, reverse=True):
        if not any(abs(x - q[0]) < 30 and abs(y - q[1]) < 30 for q in out):
            left = x - 0.587 * w
            out.append((x, y, w, cover(y - 0.234 * w, left, left + w), cover(y + 0.181 * w, left, left + w), left_valve))
    # 開關閥＋調壓閥並排時，左邊的開關閥有時也會中，只留右邊
    return [p for p in out if not any(0 < q[0] - p[0] < 0.45 * p[2] and abs(q[1] - p[1]) < 15 for q in out)]


def read_scan(im, words, warn):
    """沒有 CAD 時，直接從掃描頁讀出整張圖。"""
    H, W = im.shape[:2]
    lines = sorted((reader.Line([(x0, y0, x1, y1, tidy(t))]) for t, x0, y0, x1, y1 in words
                    if y1 - y0 < 3 * (x1 - x0) and not re.search('VCR|SWG|SVG', t)), key=lambda l: (l.y, l.words[0][0]))
    panels, coils, regs = [], None, []
    if W > H or any(re.search(r'\d\s?LPM', w[0]) for w in words):      # 直式的 BG 也要找
        found, coils = raster_marks(im, words)
        for x, y, w, top, bottom, left_valve in find_symbols(im, [p[2] - p[0] for p in found]):
            if max(top, bottom) > 0.6:
                panels.append((x - 0.587 * w, y - 0.234 * w, x + 0.413 * w, y + 0.181 * w))
            else:
                regs.append((x, y, x - 0.306 * w if left_valve else None))
        # 符號沒找到的地方才用框線 / VCR 字樣補
        near = lambda p, x, y: p[0] - 20 < x < p[2] + 20 and p[1] - 25 < y < p[3] + 25
        spots = [((p[0] + p[2]) / 2, (p[1] + p[3]) / 2) for p in panels] + [q[:2] for q in regs]
        panels += [p for p in found if not any(near(p, x, y) for x, y in spots)]
    return reader.parse_layout(lines, W, H, panels, coils, warn, regs)


def fill(pages, paths, log=lambda s: None, ready=lambda p: None):
    """掃描檔每頁：有對應的 CAD 頁就帶入，沒有就直接從掃描檔讀圖並加進 pages。
    每讀好一頁就呼叫 ready(page)，讓畫面可以先核對。回傳提醒。"""
    warns, used = [], set()
    for path in paths:
        name = re.split(r'[\\/]', str(path))[-1]
        for n, im in enumerate(load_images(path), 1):
            log(f'辨識手寫：{name} 第 {n} 頁…')
            im, words = upright(im)
            best = (0, None, None)
            for i, p in enumerate(pages):
                if i in used or p['sg'] != (im.shape[1] < im.shape[0]):
                    continue
                k, ys = match_eps(p, words, im.shape)
                named = sum(bool(re.match(r'[A-Za-z]{2,}\d*-[A-Z]+-\s*\d', e['name'])) for e in p['eps'])
                if ys and k / max(named, k) > best[0]:
                    best = (k / max(named, k), i, ys)
            if best[1] is None or best[0] < 0.4:
                p = read_scan(im, words, lambda m, n=n: warns.append(f'{name} 第 {n} 頁：{m}'))
                if not p:
                    warns.append(f'{name} 第 {n} 頁：看不出是單線圖，略過')
                    continue
                p.update(no=n, path=str(path), scan=True, scan_read=True)
                used.add(len(pages))
                pages.append(p)
                lost = fill_page(p, im, words, [e['y'] for e in p['eps']])
                if lost:
                    warns.append(f'{name} 第 {n} 頁：有 {lost} 個紅字沒有對應到管線')
                ready(p)
                continue
            used.add(best[1])
            p = pages[best[1]]
            lost = fill_page(p, im, words, best[2])
            if best[0] < 0.75:
                warns.append(f'{name} 第 {n} 頁：和 CAD 第 {p["no"]} 頁的終點只有 {best[0]:.0%} 相同，可能不是同一版圖')
            if lost:
                warns.append(f'{name} 第 {n} 頁：有 {lost} 個紅字沒有對應到管線')
    return warns
