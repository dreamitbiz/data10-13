"""가상 샘플을 만듭니다 — 손글씨 느낌의 검사표 PDF, 검사 예정 목록, 스펙 기준표.

실행: python3 scripts/make-samples.py      (reportlab · openpyxl 필요)
글꼴: 인쇄된 양식 글자는 나눔고딕(NanumGothic-Regular.ttf, OFL)을 씁니다. 없으면 FONT 환경변수로 TTF 경로를 주세요.
손글씨는 글꼴이 아니라 획(선)을 흔들어 그립니다 — 그래서 PDF 에 「글자 층」이 없고, 실제 수기 검사표를 스캔한 것처럼
브라우저가 값을 글자로 읽을 수 없습니다(사람이 보고 옮기거나, AI 에 그림으로 보내야 함).

만드는 것
- samples/공유폴더_샘플/*.pdf        검사표 PDF (공유폴더에 올라온 모양 그대로 — 이름 규칙 어긋남·중복·예정 밖 파일 포함)
- samples/검사예정목록_샘플.xlsx     생산·출하 계획에서 뽑은 검사 예정 로트 (2026년 8~10월)
- samples/스펙기준표_샘플.xlsx       품번별 검사 항목·하한·상한(일부는 기준값±공차로)
- js/sample-data.js                 위 내용 + 8~9월 판독값(이미 옮긴 것으로 가정) + 정답(시험용)
- js/sample-pdfs.js                 PDF 의 base64 사본(file:// 로 열어도 샘플이 열리도록, 필요할 때만 불러옴)

품번·로트·값은 모두 지어낸 것입니다.
"""
import base64
import io
import json
import math
import os
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parent.parent
OUT_PDF = ROOT / 'samples' / '공유폴더_샘플'
FONT = os.environ.get('FONT') or str(Path.home() / 'Library/Fonts/NanumGothic-Regular.ttf')
pdfmetrics.registerFont(TTFont('KR', FONT))
MM = 72 / 25.4

# ── 품번 · 검사 항목 (가상) ─────────────────────────────
PARTS = [
    {'part': 'QP-1001', 'name': '브래킷', 'items': [
        {'item': '전장', 'nominal': 120.0, 'tol': 0.3, 'unit': 'mm', 'sd': 0.08, 'dec': 2},
        {'item': '구멍 지름', 'lower': 8.00, 'upper': 8.10, 'unit': 'mm', 'mean': 8.05, 'sd': 0.018, 'dec': 2},
        {'item': '두께', 'nominal': 3.0, 'tol': 0.1, 'unit': 'mm', 'sd': 0.03, 'dec': 2},
        {'item': '외관', 'kind': 'okng'}]},
    {'part': 'QP-2040', 'name': '하우징', 'items': [
        {'item': '외경', 'nominal': 52.00, 'tol': 0.05, 'unit': 'mm', 'sd': 0.012, 'dec': 3},
        {'item': '내경', 'lower': 40.00, 'upper': 40.04, 'unit': 'mm', 'mean': 40.02, 'sd': 0.007, 'dec': 3},
        {'item': '높이', 'nominal': 35.0, 'tol': 0.2, 'unit': 'mm', 'sd': 0.05, 'dec': 2},
        {'item': '무게', 'lower': 210, 'upper': 230, 'unit': 'g', 'mean': 220, 'sd': 3, 'dec': 1},
        {'item': '외관', 'kind': 'okng'}]},
    {'part': 'QP-3300', 'name': '샤프트', 'items': [
        {'item': '길이', 'nominal': 250.0, 'tol': 0.5, 'unit': 'mm', 'sd': 0.12, 'dec': 1},
        {'item': '축 지름', 'lower': 19.98, 'upper': 20.00, 'unit': 'mm', 'mean': 19.99, 'sd': 0.004, 'dec': 3},
        {'item': '경도', 'lower': 40, 'upper': 48, 'unit': 'HRC', 'mean': 44, 'sd': 1.3, 'dec': 0},
        {'item': '흔들림', 'upper': 0.03, 'unit': 'mm', 'mean': 0.015, 'sd': 0.004, 'dec': 3}]},
]
PBY = {p['part']: p for p in PARTS}


def lim(it):
    if it.get('kind') == 'okng':
        return None, None
    if 'nominal' in it:
        return round(it['nominal'] - it['tol'], 6), round(it['nominal'] + it['tol'], 6)
    return it.get('lower'), it.get('upper')


rnd = random.Random(1013)

# ── 검사 예정 목록 (2026-08 ~ 2026-10-16, 영업일) ──────────
import datetime as dt
plan = []
seq = {}
d = dt.date(2026, 8, 3)
order = ['QP-1001', 'QP-2040', 'QP-3300']
k = 0
while d <= dt.date(2026, 10, 16):
    if d.weekday() < 5 and (d.toordinal() % 2 == 0 or d.weekday() == 0):
        part = order[k % 3]
        k += 1
        ym = d.strftime('%y%m')
        seq[ym] = seq.get(ym, 0) + 1
        lot = 'A%s-%02d' % (ym, seq[ym])
        plan.append({'date': d.isoformat(), 'part': part, 'name': PBY[part]['name'], 'lot': lot, 'qty': rnd.choice([200, 300, 400, 500, 600])})
    d += dt.timedelta(days=1)


def fmt(v, dec):
    return ('%.' + str(dec) + 'f') % v


# ── 정답 값 만들기 + 심어 둔 이상 ───────────────────────
truth = {}
for p in plan:
    vals = {}
    for it in PBY[p['part']]['items']:
        if it.get('kind') == 'okng':
            vals[it['item']] = 'OK'
            continue
        lo, hi = lim(it)
        mean = it.get('mean', it.get('nominal'))
        v = rnd.gauss(mean, it['sd'])
        if lo is not None:
            v = max(v, lo + (hi - lo) * 0.08 if hi is not None else lo + it['sd'])
        if hi is not None:
            v = min(v, hi - ((hi - lo) * 0.08 if lo is not None else it['sd']))
        vals[it['item']] = fmt(v, it['dec'])
    truth[p['lot']] = vals


def setv(lot, item, v):
    truth[lot][item] = v


lots = [p['lot'] for p in plan]
by_part = {pt: [p['lot'] for p in plan if p['part'] == pt] for pt in order}
# 하우징 외경이 9월부터 위로 밀림 — 9월 2건, 10월 1건 상한 초과
h_sep = [p['lot'] for p in plan if p['part'] == 'QP-2040' and p['date'][5:7] == '09']
h_oct = [p['lot'] for p in plan if p['part'] == 'QP-2040' and p['date'][5:7] == '10']
for i, l in enumerate(h_sep):
    setv(l, '외경', fmt(52.030 + i * 0.006, 3))
setv(h_sep[1], '외경', '52.06mm')          # 단위를 붙여 적음 · 상한 52.05 초과
setv(h_sep[-1], '외경', '52.058')          # 상한 초과
setv(h_oct[0], '외경', '52.071')           # 10월 — 판독하면 드러남
# 브래킷 구멍 지름 상한과 딱 같은 값(합격) · 두께를 쉼표로
b_aug = [p['lot'] for p in plan if p['part'] == 'QP-1001' and p['date'][5:7] == '08']
setv(b_aug[1], '구멍 지름', '8.10')
setv(b_aug[2], '두께', '3,05')
b_sep = [p['lot'] for p in plan if p['part'] == 'QP-1001' and p['date'][5:7] == '09']
setv(b_sep[0], '외관', 'NG')               # 외관 불량
b_oct = [p['lot'] for p in plan if p['part'] == 'QP-1001' and p['date'][5:7] == '10']
setv(b_oct[0], '구멍 지름', '7.98')         # 10월 — 하한 미달
# 샤프트 축 지름 하한 미달 1건, 경도 빈칸 1건, 흔들림 경계 근처
s_aug = [p['lot'] for p in plan if p['part'] == 'QP-3300' and p['date'][5:7] == '08']
setv(s_aug[1], '축 지름', '19.975')
setv(s_aug[2], '경도', '')                  # 경도 칸을 비움 → 검사 항목 누락
s_sep = [p['lot'] for p in plan if p['part'] == 'QP-3300' and p['date'][5:7] == '09']
setv(s_sep[0], '흔들림', '0.029')
setv(s_sep[1], '길이', '25?.3')             # 번진 글씨 → 판독 확인 필요

# ── 공유폴더 파일 목록 (사고 심기) ──────────────────────
def std_name(p):
    return '%s_%s_%s.pdf' % (p['part'], p['lot'], p['date'].replace('-', ''))


aug = [p for p in plan if p['date'][5:7] == '08']
sep = [p for p in plan if p['date'][5:7] == '09']
octo = [p for p in plan if p['date'][5:7] == '10']
missing = {aug[4]['lot'], sep[6]['lot'], octo[3]['lot']}       # 업로드 누락
scanned = octo[6]                                              # 스캔 기본 이름으로 올라옴(로트는 그림 안에만)
dup = sep[2]                                                   # 두 번 올라옴
badname = sep[8]                                               # 규칙과 다른 이름

files = []   # {name, lot, pdfLot}
for p in plan:
    if p['lot'] in missing:
        continue
    if p is scanned:
        files.append({'name': '스캔_%s_001.pdf' % p['date'].replace('-', ''), 'lot': p['lot']})
        continue
    if p is badname:
        files.append({'name': '%s %s %s.pdf' % (p['part'].replace('-', ''), p['lot'], p['date'][5:].replace('-', '')), 'lot': p['lot']})
        continue
    files.append({'name': std_name(p), 'lot': p['lot']})
    if p is dup:
        files.append({'name': std_name(p).replace('.pdf', '(1).pdf'), 'lot': p['lot']})
# 예정 목록 밖(7월 로트)
extra = {'date': '2026-07-31', 'part': 'QP-1001', 'name': '브래킷', 'lot': 'A2607-15', 'qty': 300}
truth[extra['lot']] = {'전장': '120.05', '구멍 지름': '8.04', '두께': '2.98', '외관': 'OK'}
files.append({'name': std_name(extra), 'lot': extra['lot']})
PLAN_BY_LOT = {p['lot']: p for p in plan}
PLAN_BY_LOT[extra['lot']] = extra


# ── 손글씨 획 ──────────────────────────────────────────
def arc(cx, cy, rx, ry, a0, a1, n=14):
    n = max(5, int(n * 0.6))   # 점 수를 줄여 PDF 를 가볍게
    return [(cx + rx * math.cos(math.radians(a0 + (a1 - a0) * i / n)), cy + ry * math.sin(math.radians(a0 + (a1 - a0) * i / n))) for i in range(n + 1)]


G = {
    '0': (0.62, [arc(0.3, 0.5, 0.27, 0.5, 95, 455, 22)]),
    '1': (0.42, [[(0.08, 0.78), (0.27, 1.0), (0.27, 0.0)]]),
    '2': (0.62, [arc(0.3, 0.72, 0.26, 0.27, 160, -40, 12) + [(0.04, 0.0), (0.6, 0.0)]]),
    '3': (0.62, [arc(0.28, 0.76, 0.24, 0.24, 150, -90, 12) + arc(0.28, 0.27, 0.29, 0.27, 90, -160, 12)]),
    '4': (0.64, [[(0.46, 0.0), (0.46, 1.0), (0.02, 0.32), (0.62, 0.32)]]),
    '5': (0.62, [[(0.56, 1.0), (0.12, 1.0), (0.07, 0.56)] + arc(0.3, 0.31, 0.29, 0.31, 125, -155, 14)]),
    '6': (0.62, [arc(0.55, 0.42, 0.47, 0.56, 80, 180, 8) + arc(0.32, 0.29, 0.25, 0.29, 180, 540, 18)]),
    '7': (0.6, [[(0.03, 1.0), (0.58, 1.0), (0.22, 0.0)]]),
    '8': (0.62, [arc(0.3, 0.76, 0.21, 0.24, -90, 270, 16), arc(0.3, 0.27, 0.27, 0.27, 90, 450, 18)]),
    '9': (0.62, [arc(0.3, 0.7, 0.26, 0.29, 0, 370, 18) + [(0.56, 0.62), (0.44, 0.0)]]),
    '.': (0.25, [[(0.08, 0.02), (0.13, 0.05), (0.1, 0.0)]]),
    ',': (0.25, [[(0.12, 0.08), (0.04, -0.18)]]),
    '-': (0.5, [[(0.06, 0.48), (0.44, 0.5)]]),
    '?': (0.55, [arc(0.27, 0.74, 0.22, 0.24, 160, -80, 10) + [(0.27, 0.3)], [(0.26, 0.04), (0.29, 0.0)]]),
    'A': (0.7, [[(0.02, 0.0), (0.35, 1.0), (0.68, 0.0)], [(0.15, 0.38), (0.56, 0.38)]]),
    'O': (0.74, [arc(0.36, 0.5, 0.34, 0.5, 100, 470, 22)]),
    'K': (0.62, [[(0.06, 1.0), (0.06, 0.0)], [(0.58, 1.0), (0.08, 0.42), (0.6, 0.0)]]),
    'N': (0.68, [[(0.05, 0.0), (0.05, 1.0), (0.62, 0.0), (0.62, 1.0)]]),
    'G': (0.72, [arc(0.38, 0.5, 0.34, 0.5, 40, 340, 18) + [(0.68, 0.42), (0.42, 0.42)]]),
    'Q': (0.74, [arc(0.36, 0.5, 0.34, 0.5, 100, 470, 22), [(0.42, 0.25), (0.72, -0.06)]]),
    'P': (0.6, [[(0.06, 0.0), (0.06, 1.0)] + arc(0.22, 0.74, 0.34, 0.26, 90, -90, 10) + [(0.06, 0.48)]]),
    'X': (0.62, [[(0.04, 1.0), (0.58, 0.0)], [(0.58, 1.0), (0.04, 0.0)]]),
    'm': (0.8, [[(0.04, 0.0), (0.04, 0.55)] + arc(0.21, 0.4, 0.17, 0.17, 170, 0, 6) + [(0.38, 0.0)], arc(0.55, 0.4, 0.17, 0.17, 170, 0, 6) + [(0.72, 0.0)]]),
    ' ': (0.35, []),
}


class Pen:
    def __init__(self, c, seed):
        self.c = c
        self.r = random.Random(seed)
        self.slant = self.r.uniform(0.12, 0.26)

    def write(self, x, y, text, size=4.2 * MM, color=(0.12, 0.16, 0.42)):
        c, r = self.c, self.r
        c.saveState()
        c.setStrokeColorRGB(*color)
        c.setLineCap(1)
        c.setLineJoin(1)
        base = y + r.uniform(-0.6, 0.6)
        for ch in text:
            if ch not in G:
                ch = '?'
            w, strokes = G[ch]
            hgt = size * r.uniform(0.9, 1.1)
            c.setLineWidth(r.uniform(0.85, 1.25))
            ph, amp = r.uniform(0, 6.3), hgt * 0.025
            for st in strokes:
                if len(st) < 2:
                    continue
                pts = []
                for i, (px, py) in enumerate(st):
                    jx = amp * math.sin(ph + i * 0.9) + r.uniform(-amp, amp) * 0.5
                    jy = amp * math.cos(ph + i * 0.7) + r.uniform(-amp, amp) * 0.5
                    X = x + (px + py * self.slant) * hgt + jx
                    Y = base + py * hgt + jy
                    pts.append((X, Y))
                pa = c.beginPath()
                pa.moveTo(*pts[0])
                for q in pts[1:]:
                    pa.lineTo(*q)
                c.drawPath(pa, stroke=1, fill=0)
            x += w * hgt * r.uniform(0.95, 1.12) + hgt * 0.06
            base += r.uniform(-0.25, 0.25)
        c.restoreState()
        return x

    def scribble(self, x, y, w, h):
        c, r = self.c, self.r
        c.saveState()
        c.setStrokeColorRGB(0.12, 0.16, 0.42)
        c.setLineWidth(1.0)
        pa = c.beginPath()
        pa.moveTo(x, y + h * 0.4)
        n = 10
        for i in range(1, n + 1):
            pa.lineTo(x + w * i / n + r.uniform(-2, 2), y + h * (0.5 + 0.45 * math.sin(i * 1.7 + r.uniform(0, 1))))
        c.drawPath(pa, stroke=1, fill=0)
        c.restoreState()


# ── 검사표 한 장 ────────────────────────────────────────
W, H = A4
FORM = {'x0': 18 * MM, 'x1': W - 18 * MM}
SIGN_BOX = None


def sheet(fileinfo, seed):
    global SIGN_BOX
    p = PLAN_BY_LOT[fileinfo['lot']]
    part = PBY[p['part']]
    vals = truth[p['lot']]
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4, invariant=1)
    c.setTitle('제품 검사표(가상 샘플)')
    x0, x1 = FORM['x0'], FORM['x1']
    pen = Pen(c, seed)
    # 살짝 기울어진 스캔 느낌
    c.saveState()
    c.translate(W / 2, H / 2)
    c.rotate(pen.r.uniform(-0.6, 0.6))
    c.translate(-W / 2, -H / 2)
    c.setFillColorRGB(0.1, 0.1, 0.1)
    c.setStrokeColorRGB(0.15, 0.15, 0.15)
    c.setFont('KR', 18)
    c.drawCentredString(W / 2, H - 28 * MM, '제 품  검 사 표')
    c.setFont('KR', 8)
    c.drawRightString(x1, H - 20 * MM, '양식 QF-07 (가상 샘플)')
    # 머리 칸
    top = H - 40 * MM
    rowh = 11 * MM
    c.setLineWidth(0.8)
    heads = [('품번', '품명'), ('로트 No.', '검사일')]
    colw = (x1 - x0) / 4
    for r_i, (a, b) in enumerate(heads):
        y = top - rowh * (r_i + 1)
        c.rect(x0, y, x1 - x0, rowh)
        for j in range(1, 4):
            c.line(x0 + colw * j, y, x0 + colw * j, y + rowh)
        c.setFont('KR', 10)
        c.drawString(x0 + 3 * MM, y + 4 * MM, a)
        c.drawString(x0 + colw * 2 + 3 * MM, y + 4 * MM, b)
    # 손글씨 머리 값
    pen.write(x0 + colw + 3 * MM, top - rowh + 3 * MM, p['part'])
    pen.write(x0 + colw + 3 * MM, top - 2 * rowh + 3 * MM, p['lot'])
    pen.write(x0 + colw * 3 + 3 * MM, top - 2 * rowh + 3 * MM, p['date'].replace('-', '.'))
    c.setFillColorRGB(0.1, 0.1, 0.1)
    c.setFont('KR', 10)
    c.drawString(x0 + colw * 3 + 3 * MM, top - rowh + 4 * MM, part['name'])  # 품명은 인쇄
    # 항목 표
    ty = top - 2 * rowh - 10 * MM
    cols = [x0, x0 + 12 * MM, x0 + 62 * MM, x0 + 112 * MM, x0 + 152 * MM, x1]
    c.setFont('KR', 10)
    c.setFillColorRGB(0.93, 0.93, 0.93)
    c.rect(x0, ty - rowh, x1 - x0, rowh, fill=1, stroke=1)
    c.setFillColorRGB(0.1, 0.1, 0.1)
    for t, cx in zip(['No', '검사 항목', '규격', '측정값', '판정'], cols):
        c.drawString(cx + 3 * MM, ty - rowh + 4 * MM, t)
    for i, it in enumerate(part['items']):
        y = ty - rowh * (i + 2)
        c.rect(x0, y, x1 - x0, rowh)
        for cx in cols[1:-1]:
            c.line(cx, y, cx, y + rowh)
        c.drawString(cols[0] + 4 * MM, y + 4 * MM, str(i + 1))
        c.drawString(cols[1] + 3 * MM, y + 4 * MM, it['item'])
        lo, hi = lim(it)
        if it.get('kind') == 'okng':
            spec = '이상 없을 것'
        elif 'nominal' in it:
            spec = '%s ± %s %s' % (fmt(it['nominal'], it['dec']), fmt(it['tol'], it['dec']), it['unit'])
        elif lo is not None and hi is not None:
            spec = '%s ~ %s %s' % (fmt(lo, it['dec']), fmt(hi, it['dec']), it['unit'])
        else:
            spec = '%s %s 이하' % (fmt(hi, it['dec']), it['unit'])
        c.drawString(cols[2] + 3 * MM, y + 4 * MM, spec)
        v = vals.get(it['item'], '')
        if v:
            pen.write(cols[3] + 4 * MM, y + 2.6 * MM, v)
            # 검사자가 적은 판정 표시(O / X) — 도구의 판정과는 별개
            bad = False
            if it.get('kind') == 'okng':
                bad = v == 'NG'
            else:
                try:
                    fv = float(v.replace(',', '.').replace('mm', ''))
                    bad = (lo is not None and fv < lo - 1e-9) or (hi is not None and fv > hi + 1e-9)
                except ValueError:
                    bad = False
            pen.write(cols[4] + 8 * MM, y + 2.6 * MM, 'X' if bad and pen.r.random() < 0.6 else 'O', size=3.6 * MM)
    # 아래 — 비고·검사자 서명
    by = ty - rowh * (5 + 1) - 16 * MM   # 항목 수와 관계없이 같은 자리(가릴 영역을 한 번만 정하도록)
    c.rect(x0, by - 22 * MM, (x1 - x0) * 0.62, 22 * MM)
    c.drawString(x0 + 3 * MM, by - 6 * MM, '비고')
    if pen.r.random() < 0.4:
        pen.scribble(x0 + 18 * MM, by - 15 * MM, 50 * MM, 5 * MM)
    sx = x0 + (x1 - x0) * 0.66
    c.rect(sx, by - 22 * MM, x1 - sx, 22 * MM)
    c.drawString(sx + 3 * MM, by - 6 * MM, '검사자 (서명)')
    pen.scribble(sx + 14 * MM, by - 18 * MM, 30 * MM, 9 * MM)
    c.setFont('KR', 7.5)
    c.setFillColorRGB(0.35, 0.35, 0.35)
    c.drawString(x0, 18 * MM, '이 문서는 가상 샘플입니다. 품번 · 로트 · 값은 모두 지어낸 것입니다.')
    c.restoreState()
    if SIGN_BOX is None:   # 가릴 영역(검사자 서명 칸) — 쪽 크기 대비 비율, 위쪽 기준
        SIGN_BOX = {'x': round((sx - 2 * MM) / W, 4), 'y': round((H - by - 2 * MM) / H, 4), 'w': round((x1 - sx + 4 * MM) / W, 4), 'h': round((22 * MM + 4 * MM) / H, 4), 'label': '검사자 서명 칸'}
    c.showPage()
    c.save()
    return buf.getvalue()


# ── 쓰기 ───────────────────────────────────────────────
OUT_PDF.mkdir(parents=True, exist_ok=True)
for old in OUT_PDF.glob('*.pdf'):
    old.unlink()
pdf_b64 = {}
file_meta = []
for i, f in enumerate(files):
    data = sheet(f, 5000 + i)
    (OUT_PDF / f['name']).write_bytes(data)
    pdf_b64[f['name']] = base64.b64encode(data).decode('ascii')
    file_meta.append({'name': f['name'], 'size': len(data), 'lot': f['lot']})

# 이미 판독한 것으로 둘 파일 — 8 · 9월 (사람이 옮긴 값 = 정답, 단 스캔 이름 파일은 제외)
readings = {}
for f in file_meta:
    p = PLAN_BY_LOT[f['lot']]
    if p['date'][5:7] in ('08', '09'):
        readings[f['name']] = {'values': dict(truth[f['lot']]), 'by': '사람', 'at': p['date'] + ' 17:00'}

wb = Workbook()
ws = wb.active
ws.title = '검사예정'
ws.append(['검사 예정 목록 (생산·출하 계획 — 가상 샘플)'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['생산일', '품번', '품명', '로트번호', '생산수량'])
for cell in ws[3]:
    cell.font = Font(bold=True)
    cell.fill = PatternFill('solid', fgColor='DDE6F2')
for p in plan:
    ws.append([dt.date.fromisoformat(p['date']), p['part'], p['name'], p['lot'], p['qty']])
    ws.cell(ws.max_row, 1).number_format = 'yyyy-mm-dd'
ws.append(['합계', None, None, None, sum(p['qty'] for p in plan)])
for col, wdt in zip('ABCDE', [12, 11, 10, 12, 10]):
    ws.column_dimensions[col].width = wdt
wb.save(ROOT / 'samples' / '검사예정목록_샘플.xlsx')

wb = Workbook()
ws = wb.active
ws.title = '스펙기준'
ws.append(['품번', '품명', '검사 항목', '기준값', '공차(±)', '하한', '상한', '단위', '판정 방식'])
for cell in ws[1]:
    cell.font = Font(bold=True)
    cell.fill = PatternFill('solid', fgColor='DDE6F2')
spec_rows = []
for part in PARTS:
    for j, it in enumerate(part['items']):
        lo, hi = lim(it)
        if it.get('kind') == 'okng':
            row = [part['part'] if j == 0 else None, part['name'] if j == 0 else None, it['item'], None, None, None, None, None, 'OK/NG']
        elif 'nominal' in it:
            row = [part['part'] if j == 0 else None, part['name'] if j == 0 else None, it['item'], it['nominal'], it['tol'], None, None, it['unit'], '수치']
        else:
            row = [part['part'] if j == 0 else None, part['name'] if j == 0 else None, it['item'], None, None, lo, hi, it['unit'], '수치']
        ws.append(row)
        spec_rows.append({'part': part['part'], 'item': it['item'], 'lower': lo, 'upper': hi, 'unit': it.get('unit', ''), 'kind': it.get('kind', 'num')})
for col, wdt in zip('ABCDEFGHI', [11, 9, 12, 9, 9, 9, 9, 7, 10]):
    ws.column_dimensions[col].width = wdt
wb.save(ROOT / 'samples' / '스펙기준표_샘플.xlsx')

sample = {
    'note': '가상 샘플 — 품번·로트·값은 모두 지어낸 것입니다. scripts/make-samples.py 로 다시 만드세요(직접 고치지 마세요).',
    'nameRule': '{품번}_{로트}_{날짜}',
    'plan': plan,
    'specs': spec_rows,
    'files': file_meta,
    'readings': readings,
    'truth': {f['name']: truth[f['lot']] for f in file_meta},
    'masks': [SIGN_BOX],
    'planDetail': {'missing': sorted(missing), 'scanned': scanned['lot'], 'dup': dup['lot'], 'badname': badname['lot'], 'extra': extra['lot']}
}
(ROOT / 'js' / 'sample-data.js').write_text(
    '/* 가상 샘플 — scripts/make-samples.py 가 만든 파일입니다. 직접 고치지 마세요. */\n'
    '(function (root) {\n  root.QCSample = ' + json.dumps(sample, ensure_ascii=False) + ';\n'
    "  if (typeof module === 'object' && module.exports) module.exports = root.QCSample;\n"
    "})(typeof self !== 'undefined' ? self : this);\n", encoding='utf-8')
(ROOT / 'js' / 'sample-pdfs.js').write_text(
    '/* 가상 샘플 검사표 PDF 의 base64 사본 — file:// 로 열어도 샘플이 열리도록. scripts/make-samples.py 가 만듭니다. 처음 샘플 PDF 를 열 때만 불러옵니다. */\n'
    '(function (root) {\n  root.QCSamplePdfs = ' + json.dumps(pdf_b64, ensure_ascii=False) + ';\n'
    "  if (typeof module === 'object' && module.exports) module.exports = root.QCSamplePdfs;\n"
    "})(typeof self !== 'undefined' ? self : this);\n", encoding='utf-8')
total = sum(f['size'] for f in file_meta)
print('예정 로트 %d · 파일 %d (합 %.0fKB) · 판독값 %d · 업로드 누락 %s' % (len(plan), len(file_meta), total / 1024, len(readings), sorted(missing)))
print('스캔 이름:', scanned['lot'], '· 중복:', dup['lot'], '· 이름 어긋남:', badname['lot'], '· 예정 밖:', extra['lot'])
print('가릴 영역:', SIGN_BOX)
