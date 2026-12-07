"""mckinsey-deck 그리기 도구 (python-pptx).

hy0909가 다듬은 맥킨지 스타일 덱(이하 '기준 덱')의 실측 값을 그대로 쓴다.
좌표·크기는 모두 인치(16:9, 13.333 × 7.5in). 색은 hex 6자리.

    import sys, os; sys.path.insert(0, os.path.expanduser('~/.claude/skills/mckinsey-deck/scripts'))
    from kit import *
    prs = new_deck()                                   # 새 덱
    s = base(prs, '기획 절차 도입 성과', '기획 절차 도입으로 기획서 작성 3주 → 5영업일, …', 6)
    kpi_row(s, [('kpi_calendar', '5영업일', '기획서 작성 기간'), ('kpi_gear', '4건', '…'), ('kpi_trend', '60% ↑', '초안 작성 속도')])
    head(s, 0.5, 2.6, 6.2, '문제', '기획서 기준 없이 개발 착수', kind='problem', chip='연 2.4억')
    finish(s); prs.save('out.pptx')                    # finish = 도형 번호 정리

기존 파일의 장을 고칠 때는 open_deck(path) → clear_body(slide, below=2.3) → 그리기 → finish(slide).
"""
import copy
import os

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Emu, Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
ICONS = os.path.join(HERE, '..', 'assets', 'icons.pptx')
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
E = 914400

# ── 색 (기준 덱 실측) ─────────────────────────────────────
NAVY = '051C2C'      # 제목·숫자·굵은 글
INK = '1D1D21'       # 본문
GRAY = '5C6670'      # 설명
MUTED = '989DA9'     # 보조 글, '확인 중'
PAGE = '8A939B'      # 쪽 번호·주석
RED, RED_T, RED_SOFT = 'F65B50', 'FDEBEA', 'F38E88'      # 문제
BLUE, BLUE_T, BLUE_SOFT, BLUE_LINE = '2251FF', 'EBF2FF', 'B8C8FF', '8FAAE2'  # 해결·계획·결과
TILE, BAR, BAR2, PANEL = 'EEF0F3', 'E8EBED', 'C4CBD2', 'F3F4F6'
RULE_LIGHT = 'DDE0E3'
KIND = {'problem': RED, 'solution': BLUE, 'plan': BLUE, 'neutral': NAVY}

L, R = 0.5, 12.833            # 좌우 여백 0.5in
W = R - L

# ── 파일 ───────────────────────────────────────────────
def new_deck():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    return prs


def open_deck(path):
    return Presentation(path)


def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


# ── 글 ─────────────────────────────────────────────────
_FONTS = {}


def text_width(t, size=10, bold=False):
    """글 폭(인치). Pretendard 글꼴 파일로 재고, 없으면 어림한다. 칩·라벨 자리를 잡을 때 쓴다."""
    key = (size, bold)
    if key not in _FONTS:
        try:
            from PIL import ImageFont
            f = os.path.expanduser('~/Library/Fonts/Pretendard-%s.otf' % ('Bold' if bold else 'Regular'))
            _FONTS[key] = ImageFont.truetype(f, int(size * 10))
        except Exception:
            _FONTS[key] = None
    f = _FONTS[key]
    if f is None:
        return len(t) * size * 0.0135
    return f.getlength(t) / 10 / 72


def R_(t, size=10, bold=False, color=INK, face=None, spc=None):
    """글 조각 하나. face 를 안 주면 굵기에 맞춰 Pretendard / Pretendard Light 를 고른다."""
    return (t, dict(size=size, bold=bold, color=color, face=face, spc=spc))


def text(s, x, y, w, h, paras, anchor='ctr', align='l', lnspc=112, wrap=True):
    """paras: [[R_(...), R_(...)], [...]]  — 바깥 목록 하나가 한 줄(문단).
    문자열 하나만 줘도 된다: text(s, x, y, w, h, '글', ...) 은 10pt 본문으로 쓴다."""
    if isinstance(paras, str):
        paras = [[R_(paras)]]
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    body = tb.text_frame._txBody
    bp = body.find(A + 'bodyPr')
    for k in ('lIns', 'tIns', 'rIns', 'bIns'):
        bp.set(k, '0')
    bp.set('wrap', 'square' if wrap else 'none')
    bp.set('anchor', {'t': 't', 'ctr': 'ctr', 'm': 'ctr', 'b': 'b'}[anchor])
    for p in body.findall(A + 'p'):
        body.remove(p)
    for runs in paras:
        p = etree.SubElement(body, A + 'p')
        ppr = etree.SubElement(p, A + 'pPr')
        ppr.set('algn', {'l': 'l', 'c': 'ctr', 'r': 'r'}[align])
        etree.SubElement(etree.SubElement(ppr, A + 'lnSpc'), A + 'spcPct').set('val', str(int(lnspc * 1000)))
        for t, o in runs:
            r = etree.SubElement(p, A + 'r')
            rpr = etree.SubElement(r, A + 'rPr')
            rpr.set('lang', 'ko-KR'); rpr.set('altLang', 'en-US')
            rpr.set('sz', str(int(round(o['size'] * 100))))
            if o['bold']:
                rpr.set('b', '1')
            if o.get('spc') is not None:
                rpr.set('spc', str(int(o['spc'] * 100)))
            etree.SubElement(etree.SubElement(rpr, A + 'solidFill'), A + 'srgbClr').set('val', o['color'])
            face = o['face'] or ('Pretendard' if o['bold'] else 'Pretendard Light')
            for tag in ('latin', 'ea', 'cs'):
                etree.SubElement(rpr, A + tag).set('typeface', face)
            etree.SubElement(r, A + 't').text = t
    return tb


def label(s, x, y, w, h, t, size=10, bold=False, color=INK, **kw):
    """한 줄짜리 글 지름길."""
    return text(s, x, y, w, h, [[R_(t, size, bold, color)]], **kw)


# ── 도형 ───────────────────────────────────────────────
def _plain(sp):
    sp.shadow.inherit = False
    st = sp._element.find(P + 'style')
    if st is not None:
        sp._element.remove(st)


def box(s, x, y, w, h, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=None, line=None, line_w=0.75):
    """둥근 상자. radius 는 인치(기본: min(6pt, 짧은 변의 30%) — 기준 덱 규칙)."""
    sp = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        sp.fill.solid(); sp.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        sp.fill.background()
    if line:
        sp.line.color.rgb = RGBColor.from_string(line); sp.line.width = Pt(line_w)
    else:
        sp.line.fill.background()
    _plain(sp)
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        r = radius if radius is not None else min(6 / 72, min(w, h) * 0.3)
        sp.adjustments[0] = max(0.0, min(0.5, r / min(w, h)))
    return sp


def box_text(s, x, y, w, h, fill, paras, align='c', anchor='ctr', **kw):
    """글이 든 둥근 상자(칩·막대·CTO 칸)."""
    sp = box(s, x, y, w, h, fill, **kw)
    tb = text(s, x, y, w, h, paras, anchor=anchor, align=align)
    return sp, tb


def line(s, x, y, w=0, h=0, color=RULE_LIGHT, width=0.5, dash=False):
    """선. 기본은 0.5pt(행 구분선·세로 구분선, SKILL.md 선 두께 표). 표 줄 사이는 color='D9D9D9'. 가로선은 h=0, 세로선은 w=0. 굵은 구역 밑줄은 head() 가 1.75pt 검정으로 긋는다."""
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x + w), Inches(y + h))
    c.line.color.rgb = RGBColor.from_string(color); c.line.width = Pt(width)
    if dash:
        ln = c.line._get_or_add_ln(); etree.SubElement(ln, A + 'prstDash').set('val', 'dash')
    st = c._element.find(P + 'style')
    if st is not None:
        c._element.remove(st)
    return c


# ── 아이콘 (assets/icons.pptx, 기준 덱에서 떼어 낸 도형 묶음) ─────────
_LIB = None


def icon_names():
    return sorted(_lib())


def _lib():
    global _LIB
    if _LIB is None:
        lib = Presentation(ICONS)
        _LIB = {sh.name[5:]: sh for sh in lib.slides[0].shapes if sh.name.startswith('icon:')}
    return _LIB


def icon(s, name, x, y, size=None, color=None, tile=True):
    """아이콘을 붙인다. kpi_* 는 회색 둥근 칸(0.53in)이 함께 온다. tile=False 면 칸을 뺀다.
    size: 긴 변 인치(기본: 원래 크기). color: 남색 대신 다른 한 색으로 칠할 때."""
    src = _lib()[name]
    el = copy.deepcopy(src._element)
    xf = el.find(f'{P}grpSpPr/{A}xfrm') if el.tag == P + 'grpSp' else el.find(f'{P}spPr/{A}xfrm')
    cx, cy = int(xf.find(A + 'ext').get('cx')), int(xf.find(A + 'ext').get('cy'))
    k = (Inches(size) / max(cx, cy)) if size else 1.0
    xf.find(A + 'off').set('x', str(int(Inches(x)))); xf.find(A + 'off').set('y', str(int(Inches(y))))
    xf.find(A + 'ext').set('cx', str(int(cx * k))); xf.find(A + 'ext').set('cy', str(int(cy * k)))
    if el.tag == P + 'grpSp' and not tile and name.startswith('kpi_'):
        first = el.find(P + 'sp')   # 맨 앞 도형이 회색 칸
        if first is not None and 'EEF0F3' in etree.tostring(first).decode():
            el.remove(first)
    if color:
        for c in el.iter(A + 'srgbClr'):
            if c.get('val') in (NAVY, '1D1D21', RED_SOFT):
                c.set('val', color)
    s.shapes._spTree.append(el)
    return el


def arrow(s, x, y, color=RED_SOFT):
    """문제 → 해결 사이 둥근 세모(기준 덱 0.18 × 0.2in)."""
    return icon(s, 'arrow_tri', x, y, color=None if color == RED_SOFT else color)


def person(s, x, y, color=NAVY, scale=1.0):
    """사람 한 명(둥근 머리 + 위가 둥근 몸통). 폭 0.22in × scale."""
    box(s, x + 0.055 * scale, y, 0.11 * scale, 0.11 * scale, color, MSO_SHAPE.OVAL)
    sp = box(s, x, y + 0.13 * scale, 0.22 * scale, 0.13 * scale, color, MSO_SHAPE.ROUND_2_SAME_RECTANGLE)
    sp.adjustments[0] = 0.5


def dots(s, x, y, n, k, on=BLUE, off=TILE, size=0.11, gap=0.03, cols=None):
    """작은 둥근 네모 n개 중 k개를 칠한다(9건 → 4건, 9 / 32건 같은 비율)."""
    cols = cols or n
    for i in range(n):
        box(s, x + (i % cols) * (size + gap), y + (i // cols) * (size + gap), size, size, on if i < k else off, radius=size * 0.25)


# ── 장 뼈대 ─────────────────────────────────────────────
def base(prs_or_slide, eyebrow, title, page=None):
    """흰 바탕 + 장 이름(11pt) + 결론 제목(24pt 굵게, 자간 −0.3) + 오른쪽 위 쪽 번호(8pt)."""
    s = blank(prs_or_slide) if hasattr(prs_or_slide, 'slides') else prs_or_slide
    label(s, 0.5, 0.34, 6.5, 0.22, eyebrow, 11, False, INK, anchor='t')
    text(s, 0.49, 0.61, 12.33, 0.9, [[R_(title, 24, True, NAVY, 'Pretendard', spc=-0.3)]], anchor='t', lnspc=108)
    if page is not None:
        text(s, 12.03, 0.35, 0.8, 0.2, [[R_(str(page), 8, False, PAGE, 'Pretendard')]], anchor='t', align='r')
    return s


def head(s, x, y, w, tag, title, kind='problem', chip=None, value=None):
    """구역 머리: [색 라벨 10.5pt] 제목 13pt 굵게 (+ 분홍/파랑 칩) ……… 값  + 검정 1.75pt 밑줄.
    kind: problem(빨강) · solution / plan(파랑) · neutral(남색)."""
    c = KIND[kind]
    tx = x
    if tag:
        tw = text_width(tag, 10.5, True) + 0.12
        label(s, x, y, tw, 0.3, tag, 10.5, True, c)
        tx = x + tw
    tw2 = text_width(title, 13, True) + 0.1
    label(s, tx, y, min(tw2 + 0.05, w - (tx - x)), 0.3, title, 13, True, NAVY)
    if chip:
        cw = text_width(chip, 9) + 0.16
        tint = RED_T if kind == 'problem' else BLUE_T
        box_text(s, tx + tw2 + 0.02, y + 0.05, cw, 0.2, tint, [[R_(chip, 9, False, c, 'Pretendard')]], radius=0.06)
    if value:
        label(s, x + w - 1.6, y, 1.6, 0.3, value, 13, True, c, align='r')
    line(s, x, y + 0.34, w, 0, '000000', 1.75)


def kpi_row(s, items, y=1.43):
    """맨 위 숫자 줄 3칸: (아이콘, 숫자 22pt 굵게, 설명 9.5pt). 칸 사이 세로선."""
    xs = [0.48, 4.79, 9.09]
    for i, (ic, v, d) in enumerate(items[:3]):
        x = xs[i]
        icon(s, ic, x, y, 0.53)
        text(s, x + 0.69, y - 0.06, 3.3, 0.39, [[R_(v, 22, True, NAVY, 'Pretendard')]], anchor='b', lnspc=100)
        text(s, x + 0.69, y + 0.33, 3.3, 0.21, [[R_(d, 9.5, False, GRAY, 'Pretendard')]], anchor='t')
        if i:
            line(s, x - 0.29, y + 0.03, 0, 0.47, RULE_LIGHT, 0.75)


def goal(s, x, y, w, body, tag='2027 목표', kind='problem'):
    """목표 칸: 문제 장은 분홍 칸 + 빨강 라벨, 계획 장(kind='plan')은 회색 칸."""
    fill, c = (RED_T, RED) if kind == 'problem' else ('E7EBEE', NAVY)
    box_text(s, x, y, w, 0.34, fill, [[R_(tag + '   ', 10.5, True, c, 'Pretendard'), R_(body, 10.5, False, NAVY)]], radius=0.085)


def others(s, x, y, w, body, tag='그밖에'):
    """그 밖의 사실을 한 줄로 모으는 회색 둥근 바."""
    box_text(s, x, y, w, 0.34, BAR, [[R_(tag + '   ', 10.5, True, MUTED, 'Pretendard'), R_(body, 10.5, False, INK)]], radius=0.085)


def band(s, y, tag, items, h=0.72, x=L, w=W, tag_w=1.9):
    """맨 아래 연파랑 공통 바: 파란 라벨 + 항목(굵은 줄, 옅은 줄) 사이 세로선."""
    box(s, x, y, w, h, BLUE_T, radius=0.1)
    label(s, x + 0.2, y, tag_w, h, tag, 12, True, BLUE)
    cw = (w - tag_w - 0.2) / len(items)
    for i, (a, b) in enumerate(items):
        cx = x + tag_w + i * cw
        line(s, cx, y + h * 0.28, 0, h * 0.44, BLUE_LINE, 0.75)
        paras = [[R_(a, 12, True, NAVY, 'Pretendard')]] + ([[R_(b, 10, False, GRAY)]] if b else [])
        text(s, cx + 0.2, y, cw - 0.3, h, paras, lnspc=105)


def chevrons(s, labels, x, y, w, h=0.42, accent=RED):
    """단계 화살표. 앞쪽은 연회색 → 진해지고, 끝에서 두 번째는 검정, 마지막은 강조색."""
    n = len(labels)
    ramp = ['E8EBED', 'D6D9DF', 'C4C9D1', 'AFB3C1']
    gap = -0.06
    cw = (w - gap * (n - 1)) / n
    for i, t in enumerate(labels):
        if i == n - 1:
            fill, tc = accent, 'FFFFFF'
        elif i == n - 2 and n >= 3:
            fill, tc = INK, 'FFFFFF'
        else:
            fill, tc = ramp[min(i, len(ramp) - 1)], INK
        box(s, x + i * (cw + gap), y, cw, h, fill, MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
        tw = cw - 0.3
        lines = [t]
        if text_width(t, 10, True) > tw and ' ' in t:      # 칸보다 길면 가운데 띄어쓰기에서 두 줄로
            sp = [k for k, c in enumerate(t) if c == ' ']
            k = min(sp, key=lambda k: abs(k - len(t) / 2))
            lines = [t[:k], t[k + 1:]]
        text(s, x + i * (cw + gap) + 0.15, y, tw, h, [[R_(ln, 10, i >= n - 2, tc, 'Pretendard')] for ln in lines], align='c', lnspc=100)


def gantt(s, rows, y=5.34, months=('11월', '12월', '1월', '2월', '3월'), x0=2.2, title='진행 상황'):
    """진행 상황 간트. rows: [{'label', 'a': (시작, 끝, '착수'), 'b': (시작, 끝, '이어지는 일')}]
    시작·끝은 달 단위 숫자(0 = 첫 달 시작, 5 = 다섯째 달 끝)."""
    label(s, L, y, 6, 0.3, title, 13, True, NAVY)
    line(s, L, y + 0.34, W, 0, '000000', 1.75)
    mw = (R - x0) / len(months)
    for i, m in enumerate(months):
        label(s, x0 + i * mw, y + 0.38, mw, 0.2, m, 9, False, INK, align='c')
        if i:
            line(s, x0 + i * mw, y + 0.51, 0, 0.3 * len(rows) + 0.1, RULE_LIGHT, 0.5)
    X = lambda m: x0 + min(m, len(months)) * mw
    for i, r in enumerate(rows):
        ry = y + 0.63 + i * 0.29
        label(s, L, ry, x0 - L - 0.1, 0.26, r['label'], 10, True, NAVY)
        # 둥근 곳은 상태로 정한다(SKILL.md 간트 규칙): 남색+회색이 맞닿으면 남색은 왼쪽만, 회색은 오른쪽만 둥글고
        # 맞닿는 곳은 직각. 남색만 있으면(완료) 양끝, 회색만 있으면(예정) 양끝 둥긂.
        from deck_tools import _side_round
        both = bool(r.get('a')) and bool(r.get('b'))
        if r.get('b'):
            a, b, t = r['b']
            sp, _ = box_text(s, X(a), ry + 0.01, X(b) - X(a), 0.24, BAR, [[R_('   ' + t, 10, False, INK, 'Pretendard Light')]], align='l', radius=0.072)
            if both: _side_round(sp, 'right', 5.2)
        if r.get('a'):
            a, b, t = r['a']
            sp, _ = box_text(s, X(a), ry + 0.01, X(b) - X(a), 0.24, NAVY, [[R_(t, 10, True, 'FFFFFF', 'Pretendard SemiBold')]], radius=0.072)
            if both: _side_round(sp, 'left', 5.2)


def footnote(s, body, y=7.02):
    label(s, L, y, 10, 0.2, body, 8, False, PAGE)


# ── 마무리 ──────────────────────────────────────────────
def clear_body(s, below=2.3):
    """기존 장에서 숫자 줄(위) 아래 도형을 모두 지운다. 장 이름·제목·쪽 번호·숫자 줄은 남는다."""
    for sh in list(s.shapes):
        if sh.top / E > below:
            sh._element.getparent().remove(sh._element)


def set_text(sh, new):
    """글상자의 첫 조각 서식을 그대로 두고 글만 바꾼다."""
    p = sh.text_frame.paragraphs[0]
    p.runs[0].text = new
    for r in p.runs[1:]:
        r._r.getparent().remove(r._r)


def set_notes(s, body):
    s.notes_slide.notes_text_frame.text = body


def finish(s):
    """복사해 붙인 도형의 번호가 겹치지 않게 다시 매긴다(겹치면 PowerPoint 가 파일을 고치려 든다)."""
    els = list(s.shapes._spTree.iter(P + 'cNvPr'))
    top = max(int(e.get('id')) for e in els)
    seen = set()
    for e in els:
        if e.get('id') in seen:
            top += 1; e.set('id', str(top))
        seen.add(e.get('id'))
