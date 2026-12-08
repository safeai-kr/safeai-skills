"""맥킨지 스타일 장표용 그리기 도구 (python-pptx).

색·글꼴 값, 글상자·도형·선 도우미, 칸 아이콘(icon)과 칸 없는 아이콘(bare),
채운 둥근 플랫 아이콘 함수(ic_*)를 담는다. 모든 좌표 단위는 pt(16:9 = 960×540).
"""
import sys, copy, math
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

BLUE, RED, BAND, PINK2 = "2251FF", "F65B50", "EBF2FF", "FDEBEA"
NAVY, TEXT, GRAY, GRAY2 = "051C2C", "1D1D21", "5C6670", "8A939B"
TILE, LIGHT, BAR, DIV = "EEF0F3", "F3F5F7", "E8EBED", "DDE0E3"
MID, RED, PINK, WHITE = "AFB3C1", "F65B50", "FDEBEA", "FFFFFF"
FONT = "Pretendard"



def rgb(h):
    return RGBColor.from_string(h)


# ---------- primitives ----------
def shape(sh, kind, x, y, w, h, fill, adj=None, name=None):
    s = sh.add_shape(kind, Pt(x), Pt(y), Pt(w), Pt(h))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(fill)
    s.line.fill.background()
    s.shadow.inherit = False
    if adj is not None:
        for i, a in enumerate(adj if isinstance(adj, (list, tuple)) else [adj]):
            s.adjustments[i] = a
    if name: s.name = name
    tf = s.text_frame
    return s


def line(sh, x1, y1, x2, y2, color, w, cap=True):
    c = sh.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y1), Pt(x2), Pt(y2))
    c.line.color.rgb = rgb(color); c.line.width = Pt(w)
    ln = c.line._get_or_add_ln()
    if cap: ln.set("cap", "rnd")
    return c


def poly(sh, pts, color, w=None, closed=True):
    fb = sh.build_freeform(Pt(pts[0][0]), Pt(pts[0][1]), scale=1.0)
    fb.add_line_segments([(Pt(a), Pt(b)) for a, b in pts[1:]], close=closed)
    s = fb.convert_to_shape()
    s.shadow.inherit = False
    if closed:
        s.fill.solid(); s.fill.fore_color.rgb = rgb(color); s.line.fill.background()
    else:
        s.fill.background(); s.line.color.rgb = rgb(color); s.line.width = Pt(w)
        ln = s.line._get_or_add_ln(); ln.set("cap", "rnd")
        j = etree.SubElement(ln, qn("a:round"))
    return s


def text(sh, x, y, w, h, paras, align="l", anchor="t", name=None, wrap=True):
    tb = sh.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    if name: tb.name = name
    tf = tb.text_frame; tf.word_wrap = wrap
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, 0)
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(paras[0], tuple): paras = [paras]
    for i, runs in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing = 1.12
        for t, size, bold, color in runs:
            r = p.add_run(); r.text = t
            f = r.font; f.size = Pt(size); f.bold = bold; f.color.rgb = rgb(color); f.name = FONT
            rPr = r._r.get_or_add_rPr()
            for tag in ("a:ea", "a:cs"):
                el = rPr.find(qn(tag))
                if el is None:
                    el = etree.SubElement(rPr, qn(tag))
                el.set("typeface", FONT)
            rPr.set("lang", "ko-KR")
    return tb


# ---------- icons (drawn on a 24-unit grid) ----------
class Ico:
    def __init__(self, sh, x, y, size, fg, bg):
        self.sh, self.x, self.y, self.u, self.fg, self.bg = sh, x, y, size / 24.0, fg, bg

    def P(self, a, b):
        return self.x + a * self.u, self.y + b * self.u

    def box(self, kind, a, b, w, h, color=None, adj=None):
        X, Y = self.P(a, b)
        return shape(self.sh, kind, X, Y, w * self.u, h * self.u, color or self.fg, adj)

    def rr(self, a, b, w, h, r=0.25, color=None):
        return self.box(MSO_SHAPE.ROUNDED_RECTANGLE, a, b, w, h, color, r)

    def oval(self, a, b, w, h, color=None):
        return self.box(MSO_SHAPE.OVAL, a, b, w, h, color)

    def stroke(self, pts, w, color=None):
        return poly(self.sh, [self.P(*p) for p in pts], color or self.fg, w * self.u, closed=False)

    def fillp(self, pts, color=None):
        return poly(self.sh, [self.P(*p) for p in pts], color or self.fg)


def ic_person(i, a=0, b=0, s=1.0, color=None):
    i.oval(a + 8.2 * s, b + 2.5 * s, 7.6 * s, 7.6 * s, color)
    i.box(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, a + 4.5 * s, b + 11.6 * s, 15 * s, 9.9 * s, color, [0.5, 0])


def ic_people(i):
    ic_person(i, 6.2, 1.2, 0.8, MID)
    ic_person(i, -1.2, 3.0, 0.88)


def ic_org(i):
    i.rr(8, 2, 8, 6, 0.3)
    i.stroke([(12, 8), (12, 12.5)], 1.8); i.stroke([(6, 12.5), (18, 12.5)], 1.8)
    i.stroke([(6, 12.5), (6, 16)], 1.8); i.stroke([(18, 12.5), (18, 16)], 1.8)
    i.rr(2, 16, 8, 6, 0.3); i.rr(14, 16, 8, 6, 0.3)


def ic_trend(i, color=None):
    c = color or i.fg
    i.stroke([(3, 18), (9.5, 11.5), (13.5, 15.5), (20.5, 8.5)], 2.6, c)
    i.stroke([(15, 8), (21, 8), (21, 14)], 2.6, c)


def ic_chip(i):
    for k in (8.5, 12, 15.5):
        i.rr(k - 0.9, 2.5, 1.8, 3.5, 0.5); i.rr(k - 0.9, 18, 1.8, 3.5, 0.5)
        i.rr(2.5, k - 0.9, 3.5, 1.8, 0.5); i.rr(18, k - 0.9, 3.5, 1.8, 0.5)
    i.rr(5.5, 5.5, 13, 13, 0.22)
    i.rr(9.5, 9.5, 5, 5, 0.25, i.bg)


def ic_camera(i):
    i.rr(8, 4, 8, 4, 0.3)
    i.rr(2.5, 6.5, 19, 14, 0.24)
    i.oval(7, 8.5, 10, 10, i.bg)
    i.oval(9.6, 11.1, 4.8, 4.8)


def ic_robot(i):
    i.stroke([(12, 3.6), (12, 6.5)], 1.6)
    i.oval(10.6, 1.4, 2.8, 2.8)
    i.rr(1.6, 10.5, 2.4, 5.5, 0.4); i.rr(20, 10.5, 2.4, 5.5, 0.4)
    i.rr(4.5, 6.5, 15, 14, 0.3)
    i.oval(7.6, 10.4, 3.2, 3.2, i.bg); i.oval(13.2, 10.4, 3.2, 3.2, i.bg)
    i.rr(9, 16, 6, 1.8, 0.5, i.bg)


def ic_check(i):
    i.oval(2, 2, 20, 20)
    i.stroke([(7.2, 12.4), (10.6, 15.8), (16.8, 9)], 2.6, i.bg)


def ic_modules(i):
    i.rr(2.5, 2.5, 8.5, 8.5, 0.26); i.rr(13, 2.5, 8.5, 8.5, 0.26)
    i.rr(2.5, 13, 8.5, 8.5, 0.26); i.rr(13, 13, 8.5, 8.5, 0.26, MID)


def ic_spark(i):
    i.box(MSO_SHAPE.STAR_4_POINT, 1.5, 3, 16, 16, None, 0.2)
    i.box(MSO_SHAPE.STAR_4_POINT, 15, 1.5, 7.5, 7.5, None, 0.2)


def ic_calendar(i):
    i.rr(2.5, 4.5, 19, 17, 0.2)
    i.rr(4.5, 9.5, 15, 10, 0.12, i.bg)
    i.rr(6.6, 2.2, 2.4, 5, 0.5); i.rr(15, 2.2, 2.4, 5, 0.5)
    for r_ in (11.4, 15.2):
        for c_ in (6.5, 10.75, 15):
            i.rr(c_, r_, 2.6, 2.4, 0.3)


def ic_gear(i):
    i.box(MSO_SHAPE.GEAR_6, 1.5, 1.5, 21, 21)
    i.oval(8.6, 8.6, 6.8, 6.8, i.bg)


def ic_flask(i):
    i.rr(7.5, 2, 9, 2.6, 0.5)
    i.fillp([(9.4, 4.4), (14.6, 4.4), (14.6, 9.4), (20.6, 19.4), (19.4, 21.6), (4.6, 21.6), (3.4, 19.4), (9.4, 9.4)])
    i.fillp([(7.4, 15), (16.6, 15), (18.6, 19.2), (5.4, 19.2)], i.bg)


def ic_share(i):
    i.stroke([(6, 12), (18, 5.5)], 2.0); i.stroke([(6, 12), (18, 18.5)], 2.0)
    i.oval(14, 1.5, 8, 8); i.oval(2, 8, 8, 8); i.oval(14, 14.5, 8, 8)


def ic_select(i):
    ic_person(i, -2, 0, 0.92)
    i.oval(13, 12.5, 10, 10, i.bg)
    i.oval(14, 13.5, 8, 8, RED)
    i.stroke([(16.1, 17.6), (17.6, 19.1), (20, 16.4)], 1.5, WHITE)


def ic_chat(i):
    i.rr(2, 3.5, 20, 14, 0.28)
    i.fillp([(6.5, 16), (6.5, 21.5), (12.5, 16)])
    for c_ in (7.4, 11, 14.6):
        i.oval(c_, 9.4, 2.4, 2.4, i.bg)


def ic_clock(i):
    i.oval(2, 2, 20, 20)
    i.stroke([(12, 6.8), (12, 12.4), (15.8, 14.6)], 2.2, i.bg)


def ic_medal(i):
    i.fillp([(7, 12), (11, 12), (8.6, 22), (6.4, 19.8), (3.8, 20.4)])
    i.fillp([(13, 12), (17, 12), (20.2, 20.4), (17.6, 19.8), (15.4, 22)])
    i.oval(5, 1.5, 14, 14)
    i.box(MSO_SHAPE.STAR_5_POINT, 8.6, 4.8, 6.8, 6.6, i.bg)


def icon(sh, fn, x, y, size, tile=TILE, fg=NAVY, shape_kind="tile", name="아이콘"):
    g = sh.add_group_shape(); g.name = name
    gs = g.shapes
    if shape_kind == "tile":
        shape(gs, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, size, size, tile, 0.26)
        bg = tile
    else:
        shape(gs, MSO_SHAPE.OVAL, x, y, size, size, tile)
        bg = tile
    isz = size * 0.62
    fn(Ico(gs, x + (size - isz) / 2, y + (size - isz) / 2, isz, fg, bg))
    return g


# ---------- shared blocks ----------
def clear(slide, keep):
    for s in list(slide.shapes):
        if s.name not in keep:
            s._element.getparent().remove(s._element)


def header(sh, x, y, w, label, title):
    text(sh, x, y, 60, 22, [(label, 11, True, RED)], anchor="m", wrap=False)
    lw = 11 * len(label) + 8
    text(sh, x + lw, y, w - lw, 22, [(title, 13, True, NAVY)], anchor="m")
    line(sh, x, y + 25, x + w, y + 25, TEXT, 2, cap=False)


def kpis(sh, items):
    # items: (icon_fn, number, caption, red?)
    xs = [36, 332, 628]
    for k, (fn, num, cap, hot) in enumerate(items):
        x = xs[k]
        icon(sh, fn, x, 124, 38, name=f"KPI 아이콘 {k+1}")
        text(sh, x + 50, 120, 220, 28, [(num, 22, True, RED if hot else NAVY)], anchor="m", wrap=False)
        text(sh, x + 50, 148, 220, 15, [(cap, 9.5, False, GRAY)], anchor="t")
        if k:
            line(sh, x - 22, 126, x - 22, 160, DIV, 0.75, cap=False)


TEAM_ICONS = {
    "장치팀": ic_chip, "촬영팀": ic_camera, "로봇팀": ic_robot,
    "검토팀": ic_check, "플랫폼팀": ic_modules, "AI 리서치팀": ic_spark,
}


# ---- extra icons ----
def ic_stairs(i):
    i.rr(2, 14.5, 7, 7, 0.22, MID)
    i.rr(8.5, 9, 7, 12.5, 0.22)
    i.rr(15, 3, 7, 18.5, 0.22)


def ic_pin(i):
    s = i.box(MSO_SHAPE.TEAR, 4.5, 2, 15, 15)
    s.rotation = 135
    i.fillp([(7, 14), (17, 14), (12, 22)])
    i.oval(9, 6, 6, 6, i.bg)


def ic_money(i):
    i.rr(1.5, 5.5, 21, 13, 0.18)
    i.oval(8.5, 8.5, 7, 7, i.bg)
    i.oval(10.6, 10.6, 2.8, 2.8)
    i.oval(3.8, 10.8, 2.4, 2.4, i.bg); i.oval(17.8, 10.8, 2.4, 2.4, i.bg)


def ic_shield(i):
    i.fillp([(12, 1.5), (20.5, 4.8), (20.5, 11), (19, 16), (15.5, 19.8), (12, 22.5),
             (8.5, 19.8), (5, 16), (3.5, 11), (3.5, 4.8)])
    i.stroke([(8, 12), (11, 15), (16.2, 9.2)], 2.4, i.bg)


def ic_people_dark(i):
    ic_person(i, 6.2, 1.2, 0.8, MID)
    ic_person(i, -1.2, 3.0, 0.88)


def bare(sh, fn, x, y, size, fg=NAVY, bg=WHITE, name="아이콘"):
    g = sh.add_group_shape(); g.name = name
    fn(Ico(g.shapes, x, y, size, fg, bg))
    return g




# ---------- 문제 → 해결 사이 세모 화살표 (색 바꿀 수 있는 도형) ----------
def _tri_path(W, H, rad):
    import math
    A_, B_, C_ = (0, 0), (W, H / 2), (0, H)
    def toward(p, q, d):
        L = math.dist(p, q); return (p[0] + (q[0] - p[0]) * d / L, p[1] + (q[1] - p[1]) * d / L)
    pts = []
    for v, prev, nxt in ((A_, C_, B_), (B_, A_, C_), (C_, B_, A_)):
        pts.append((toward(v, prev, rad), v, toward(v, nxt, rad)))
    def f(p): return f'<a:pt x="{int(p[0])}" y="{int(p[1])}"/>'
    s = f"<a:moveTo>{f(pts[0][2])}</a:moveTo>"
    for k in (1, 2, 0):
        a, v, b = pts[k]
        s += f"<a:lnTo>{f(a)}</a:lnTo><a:quadBezTo>{f(v)}{f(b)}</a:quadBezTo>"
    return f'<a:path w="{int(W)}" h="{int(H)}">{s}<a:close/></a:path>'


def arrow(sh, x, y, w=13, h=14, color="F38E88", name="화살표 (색 변경 가능)"):
    """모서리가 둥근 오른쪽 세모. PowerPoint 도형 서식 > 채우기에서 색을 바꿀 수 있다."""
    W, H = int(w * 12700), int(h * 12700)
    A_ = "http://schemas.openxmlformats.org/drawingml/2006/main"
    s = sh.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    s.name = name
    spPr = s._element.spPr
    cg = etree.fromstring(f'<a:custGeom xmlns:a="{A_}"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
                          f'<a:rect l="0" t="0" r="r" b="b"/><a:pathLst>{_tri_path(W, H, min(W, H) * 0.17)}</a:pathLst></a:custGeom>')
    spPr.replace(spPr.find(qn("a:prstGeom")), cg)
    s.fill.solid(); s.fill.fore_color.rgb = rgb(color); s.line.fill.background(); s.shadow.inherit = False
    return s


# ---------- 글자 스타일 (기준 덱 실측값) ----------
# 역할: (글꼴, 크기 pt, 굵게, 색). 굵게 None = Light 글꼴(굵기 속성 없음).
# 글은 반드시 이 역할 이름으로만 쓴다. 크기·색을 그때그때 정하지 않는다.
STYLE = {
    "장 이름":      ("Pretendard", 11, False, "1D1D21"),
    "쪽 번호":      ("Pretendard", 8, False, "8A939B"),
    "제목":        ("Pretendard", 24, True, "051C2C"),
    "큰 숫자":      ("Pretendard ExtraBold", 34, True, "051C2C"),
    "숫자 줄 숫자":  ("Pretendard", 22, True, "051C2C"),
    "숫자 줄 설명":  ("Pretendard", 9.5, False, "5C6670"),
    "구역 라벨":    ("Pretendard", 10.5, True, "F65B50"),   # 해결·계획·성과는 color="2251FF"
    "구역 제목":    ("Pretendard", 13, True, "051C2C"),
    "금액":        ("Pretendard", 13, True, "051C2C"),     # 구역 제목과 같은 크기
    "묶음 이름":    ("Pretendard", 12, True, "051C2C"),
    "항목 이름 큰":  ("Pretendard", 12.5, True, "051C2C"),
    "항목 이름":    ("Pretendard", 11, True, "051C2C"),
    "보조 이름":    ("Pretendard", 8.5, False, "8A939B"),
    "강조":        ("Pretendard", 10.5, True, "2251FF"),
    "표 머리":      ("Pretendard Light", 9, None, "1D1D21"),  # 검정 구역 밑줄 바로 아래 열 이름(간트 월 포함). 강조 열은 color="2251FF"
    "작은 라벨":    ("Pretendard", 8.5, True, "1D1D21"),     # 목표 칸 안 `2027 목표`
    "값":          ("Pretendard", 10.5, False, "051C2C"),
    "본문 큰":      ("Pretendard Light", 10.5, None, "1D1D21"),
    "본문":        ("Pretendard Light", 10, None, "1D1D21"),
    "본문 작은":    ("Pretendard Light", 9, None, "1D1D21"),
    "그밖에 라벨":   ("Pretendard", 10.5, True, "989DA9"),
}


def style_run(r, role, color=None):
    face, size, bold, c = STYLE[role]
    rp = r._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rp.find(qn(tag))
        if el is None:
            el = etree.SubElement(rp, qn(tag))
        el.set("typeface", face)
    r.font.size = Pt(size)
    r.font.color.rgb = rgb(color or c)
    if bold is None:
        rp.attrib.pop("b", None)
    else:
        r.font.bold = bold
    rp.set("lang", "ko-KR")


def stext(sh, x, y, w, h, paras, align="l", anchor="t", wrap=True, name=None, spacing=1.12):
    """역할 이름으로 글을 쓴다. paras: [(글, 역할), (글, 역할, 색)] 또는 그런 줄의 목록."""
    tb = sh.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    if name:
        tb.name = name
    tf = tb.text_frame; tf.word_wrap = wrap
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, 0)
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(paras[0], tuple):
        paras = [paras]
    for i, runs in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing = spacing
        for run in runs:
            r = p.add_run(); r.text = run[0]
            style_run(r, run[1], run[2] if len(run) > 2 else None)
    return tb


# ---------- 선 두께 (기준 덱 실측값) ----------
# 역할: (두께 pt, 색). 선은 반드시 이 역할로만 긋는다.
LINE = {
    "구역 밑줄":      (1.75, "000000"),   # 구역 라벨·제목 아래 검정 선
    "행 구분선":      (0.5, "D9D9D9"),    # 표·목록의 줄 사이 가로선
    "세로 구분선":    (0.5, "DDE0E3"),    # 간트 월 경계, 구역 사이
    "조직도 연결선":   (1.75, "051C2C"),   # 조직도 가지
    "숫자 줄 세로선":  (0.75, "DDE0E3"),   # KPI 사이
    "바 안 세로선":    (0.75, "8FAAE2"),   # 연파랑 공통 바 안 항목 사이
    "타임라인 선":     (0.5, "989DA9"),    # 일정 흐름 가로선
}


def sline(sh, x1, y1, x2, y2, role):
    w, color = LINE[role]
    return line(sh, x1, y1, x2, y2, color, w, cap=False)


# ---------- 숫자 도표 (기준: 성과 장, 진단 장) ----------
TRACK, BEFORE_GRAY, BASE_BLUE = "E3E7E9", "868B96", "B9C8FF"


def _side_round(s, side, r):
    """도형을 한쪽 끝만 둥근 모양으로 바꾼다. side: 'left' | 'right'. r: pt."""
    spPr = s._element.spPr
    w, h = s.width, s.height
    rr = int(min(Pt(r), h / 2, w / 2))
    def pt_(x, y): return f'<a:pt x="{int(x)}" y="{int(y)}"/>'
    def arc(st): return f'<a:arcTo wR="{rr}" hR="{rr}" stAng="{st*60000}" swAng="5400000"/>'
    if side == "left":
        d = (f"<a:moveTo>{pt_(rr,0)}</a:moveTo><a:lnTo>{pt_(w,0)}</a:lnTo><a:lnTo>{pt_(w,h)}</a:lnTo>"
             f"<a:lnTo>{pt_(rr,h)}</a:lnTo>{arc(90)}<a:lnTo>{pt_(0,rr)}</a:lnTo>{arc(180)}<a:close/>")
    else:
        d = (f"<a:moveTo>{pt_(0,0)}</a:moveTo><a:lnTo>{pt_(w-rr,0)}</a:lnTo>{arc(270)}<a:lnTo>{pt_(w,h-rr)}</a:lnTo>"
             f"{arc(0)}<a:lnTo>{pt_(0,h)}</a:lnTo><a:close/>")
    A_ = "http://schemas.openxmlformats.org/drawingml/2006/main"
    cg = etree.fromstring(f'<a:custGeom xmlns:a="{A_}"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
                          f'<a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="{int(w)}" h="{int(h)}">{d}</a:path></a:pathLst></a:custGeom>')
    spPr.replace(spPr.find(qn("a:prstGeom")), cg)
    return s


def _bar_text(s, txt, role, color=None, align="l", lead=""):
    tf = s.text_frame
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, 0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE; tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER}[align]
    r = p.add_run(); r.text = lead + txt
    style_run(r, role, color)


STYLE.setdefault("칩 글", ("Pretendard SemiBold", 10, True, "FFFFFF"))
STYLE.setdefault("주", ("Pretendard", 8, False, "8A939B"))
STYLE.setdefault("기호", ("Pretendard", 14, False, "8A939B"))   # 두 조직 칸 사이 ↔, 전후 사이 →
STYLE.setdefault("전후 값", ("Pretendard ExtraBold", 22, True, "2251FF"))


def gantt_row(sh, y, x_start, x_today, x_end, state, chip="", note="", h=17.3):
    """간트 한 줄. 상태마다 둥근 곳이 다르다(높이의 30% = 5.2pt).
    state: '완료'  남색 x_start~x_end, 양끝 둥긂, 칩 글(예: 완료)
           '착수'  남색 x_start~x_today(왼쪽만 둥긂) + 회색 x_today~x_end(오른쪽만 둥긂), 맞닿는 곳은 직각
           '시작'  막 시작해 진행 구간이 짧음: 오늘 선 앞 8pt 남색 조각(글 없음, 왼쪽만 둥긂) + 회색(오른쪽만 둥긂)
           '예정'  아직 시작 전: 회색 x_start~x_end, 양끝 둥긂
    note: 회색 막대 안 설명(본문 10, 앞에 공백 3칸)."""
    r = h * 0.3
    if state == "완료":
        s = shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x_start, y, x_end - x_start, h, NAVY, 0.3, f"간트 완료 {chip}")
        _bar_text(s, chip, "칩 글", align="c")
        if note:
            stext(sh, x_end + 6, y, 400, h, [(note, "본문")], anchor="m", wrap=False)
        return
    if state in ("착수", "시작"):
        x0 = x_today - 8.3 if state == "시작" else x_start
        a = shape(sh, MSO_SHAPE.RECTANGLE, x0, y, x_today - x0, h, NAVY, None, f"간트 진행 {chip}")
        _side_round(a, "left", r if state == "착수" else 4.17)
        if chip and state == "착수":
            _bar_text(a, chip, "칩 글", align="c")
        b = shape(sh, MSO_SHAPE.RECTANGLE, x_today, y, x_end - x_today, h, BAR, None, "간트 남은 구간")
        _side_round(b, "right", r)
        if note:
            _bar_text(b, note, "본문", lead="   ")
        return
    s = shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x_start, y, x_end - x_start, h, BAR, 0.3, "간트 예정")
    if note:
        _bar_text(s, note, "본문", lead="   ")


def unit_squares(sh, x, y, total, on, color, off=TRACK, size=7.9, gap=2.2):
    """사람 수·개수 비교: 전체 total칸 중 on칸을 color로. 전·후를 같은 total로 그린다."""
    for i in range(total):
        shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x + i * (size + gap), y, size, size, color if i < on else off, 0.25, "단위 칸")


def length_bar(sh, x, y, w, ratio, color, track=TRACK, h=8.6, base=None):
    """기간·비율 막대. ratio(0~1)만큼 color로 채운다. 아주 작으면 점(높이만큼)으로 남긴다.
    base: 향상률일 때 기준 구간 비율(0~1). 기준 구간은 연파랑, 늘어난 구간은 color."""
    shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, track, 0.5, "막대 트랙")
    if base:
        shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w * min(1, base + ratio), h, color, 0.5, "막대 늘어난 구간")
        shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w * base, h, BASE_BLUE, 0.5, "막대 기준 구간")
        return
    if ratio > 0:
        shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, max(h, w * ratio), h, color, 0.5, "막대 값")


def people(sh, x, y, n, color, head=9.1, body=(18.2, 10.8), gap=4):
    """적은 사람 수(5명 이하): 머리(원) + 윗모서리 둥근 몸."""
    bw, bh = body
    for i in range(n):
        cx = x + i * (bw + gap)
        shape(sh, MSO_SHAPE.OVAL, cx + (bw - head) / 2, y, head, head, color, None, "사람 머리")
        shape(sh, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, cx, y + head + 1.5, bw, bh, color, [0.5, 0], "사람 몸")


def number_band(sh, y, tag, items, conclusion=None, note=None, x=36, w=888, h=52, tag_w=150):
    """아래 연파랑 바. 숫자가 있는 항목은 숫자를 윗줄에 굵게(묶음 이름 Bold 12), 아랫줄에 무엇의 숫자인지(본문 10).
    items: [(숫자, 설명)]. conclusion: (굵은 결론, 설명) — 숫자들이 말하는 결론을 마지막 칸에.
    note: 다른 장과 겹치는 금액 같은 주의 사항, 바 아래 `주:` 한 줄."""
    shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, BAND, 0.15, tag)
    stext(sh, x + 16, y, tag_w - 20, h, [(tag, "묶음 이름", BLUE)], anchor="m", wrap=False)
    cells = list(items) + ([conclusion] if conclusion else [])
    cw = (w - tag_w) / len(cells)
    for j, (big, small) in enumerate(cells):
        cx = x + tag_w + j * cw
        sline(sh, cx, y + 12, cx, y + h - 12, "바 안 세로선")
        stext(sh, cx + 16, y + 9, cw - 24, 17, [(big, "묶음 이름")], anchor="m", wrap=False)
        stext(sh, cx + 16, y + 27, cw - 24, 15, [(small, "본문")], anchor="m", wrap=False)
    if note:
        stext(sh, x, y + h + 6, w, 12, [("주: " + note, "주")], wrap=False)


# ---------- 더한 아이콘과 장면 그림 (SKILL.md 2-2, 3) ----------
def rbox(sh, x, y, w, h, fill, r=6, name=None):
    """둥근 상자. r 은 pt(짧은 변의 30%를 넘지 않게 줄인다)."""
    return shape(sh, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill, min(0.5, min(r, min(w, h) * 0.3) / min(w, h)), name)



def _arc(cx, cy, r, a0, a1, n=14):
    return [(cx + r * math.cos(math.radians(a0 + (a1 - a0) * k / n)),
             cy + r * math.sin(math.radians(a0 + (a1 - a0) * k / n))) for k in range(n + 1)]


def ic_wifi(i):
    i.stroke(_arc(12, 19, 14.5, 222, 318), 2.6)
    i.stroke(_arc(12, 19, 9.3, 222, 318), 2.6)
    i.stroke(_arc(12, 19, 4.3, 225, 315, 8), 2.6)
    i.oval(10.3, 17.6, 3.4, 3.4)


def ic_glasses(i):
    i.stroke([(3.2, 10.5), (4.4, 6.4), (6.6, 5.6)], 2.0)
    i.stroke([(20.8, 10.5), (19.6, 6.4), (17.4, 5.6)], 2.0)
    i.rr(1.5, 9.5, 9.2, 8.2, 0.36); i.rr(13.3, 9.5, 9.2, 8.2, 0.36)
    i.stroke([(10.4, 12.2), (13.6, 12.2)], 2.0)
    i.oval(17.9, 11.2, 2.6, 2.6, i.bg)


def ic_door(i):
    i.rr(4.5, 2, 15, 20, 0.14)
    i.rr(7.2, 4.8, 9.6, 14.4, 0.1, i.bg)
    i.fillp([(7.2, 4.8), (14.2, 6.6), (14.2, 21), (7.2, 19.2)])
    i.oval(11.2, 12.2, 1.9, 1.9, i.bg)


def ic_bell(i):
    i.oval(10.6, 1.6, 2.8, 2.8)
    i.box(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, 5.2, 3.6, 13.6, 13.4, None, [0.5, 0])
    i.rr(3, 15.6, 18, 3, 0.5)
    i.oval(9.8, 19.4, 4.4, 3.2)


def ic_monitor(i):
    i.rr(1.8, 3, 20.4, 14.4, 0.16)
    i.rr(4, 5.2, 16, 10, 0.1, i.bg)
    i.rr(10.4, 17, 3.2, 3.2, 0.1)
    i.rr(6.8, 19.4, 10.4, 2.4, 0.5)


def ic_mic(i):
    i.rr(8.4, 1.8, 7.2, 12.6, 0.5)
    i.stroke(_arc(12, 10.6, 7, 0, 180), 2.0)
    i.stroke([(12, 17.8), (12, 20.6)], 2.0)
    i.rr(7.8, 20, 8.4, 2.2, 0.5)


def ic_keyboard(i):
    i.rr(1.5, 5.5, 21, 13, 0.2)
    for r_, xs in ((8.4, (4.4, 8.3, 12.2, 16.2)), (11.6, (4.4, 8.3, 12.2, 16.2))):
        for c_ in xs:
            i.rr(c_, r_, 2.6, 2.0, 0.3, i.bg)
    i.rr(6.6, 14.8, 10.8, 2.0, 0.4, i.bg)


def ic_phone(i):
    i.rr(6.2, 1.5, 11.6, 21, 0.2)
    i.rr(8.1, 4.2, 7.8, 13.2, 0.1, i.bg)
    i.oval(11, 18.7, 2, 2, i.bg)


def ic_doc(i):
    i.rr(4.2, 1.8, 15.6, 20.4, 0.16)
    i.rr(7.4, 6.6, 9.2, 2.0, 0.5, i.bg); i.rr(7.4, 10.8, 9.2, 2.0, 0.5, i.bg); i.rr(7.4, 15, 5.6, 2.0, 0.5, i.bg)


def ic_image(i):
    i.rr(1.8, 3.8, 20.4, 16.4, 0.16)
    i.oval(14.6, 6.8, 3.4, 3.4, i.bg)
    i.fillp([(4.4, 17.4), (9.4, 10.2), (12.6, 14.4), (14.8, 12.2), (19.6, 17.4)], i.bg)


def _dash(c, head=False):
    ln = c.line._get_or_add_ln()
    etree.SubElement(ln, qn("a:prstDash")).set("val", "dash")
    if head:
        etree.SubElement(ln, qn("a:tailEnd")).set("type", "triangle")
    return c


def _bracket(sh, cx, cy, hw, hh, color, k=7):
    """얼굴·사람을 인식했다는 모서리 꺾쇠 네 개."""
    for sx in (-1, 1):
        for sy in (-1, 1):
            X, Y = cx + sx * hw, cy + sy * hh
            poly(sh, [(X - sx * k, Y), (X, Y), (X, Y - sy * k)], color, 1.6, closed=False)


def scene_screen(sh, x, y, w, h, kind):
    """장면 그림 예: 화면에 잡힌 책상 앞 사람(SKILL.md 2-2). 장소 소품(책상·의자·종이·녹화 표시)을 그리고,
    인식한 대상에 꺾쇠를 친다. 파랑 꺾쇠 = 평소 모습, 빨강 = 다시 볼 대상.
    kind: normal(평소) | gaze(시선이 화면 밖) | empty(자리 비움, 점선 윤곽) | extra(다른 사람 등장).
    다른 장면을 그릴 때도 이 함수처럼 장소·평소 모습·달라진 점·표시를 나눠 그린다."""
    ix, iy, iw, ih = x + 5, y + 5, w - 10, h - 10
    rbox(sh, x, y, w, h, NAVY, 6, "화면 틀")
    rbox(sh, ix, iy, iw, ih, TILE, 3, "화면 안")
    dy = iy + ih - 20                       # 책상 윗면
    cx = x + w / 2
    shape(sh, MSO_SHAPE.OVAL, ix + 9, iy + 8, 5, 5, RED, None, "녹화 표시")
    rbox(sh, ix + 18, iy + 9, 24, 3.2, "C4CBD2", 1.6)

    def chair(px):
        rbox(sh, px - 25, dy - 46, 50, 50, "D7D9E0", 6, "의자")

    def man(px, color, look=(0, 0), s=1.0, eyes=True):
        shape(sh, MSO_SHAPE.ROUND_2_SAME_RECTANGLE, px - 23 * s, dy - 27 * s, 46 * s, 27 * s + 4, color, [0.5, 0], "몸")
        shape(sh, MSO_SHAPE.OVAL, px - 11 * s, dy - 52 * s, 22 * s, 22 * s, color, None, "머리")
        if eyes:
            for ex in (-5.2, 2.2):
                shape(sh, MSO_SHAPE.OVAL, px + (ex + look[0]) * s, dy - 43 * s + look[1], 3 * s, 3 * s, WHITE, None, "눈")

    def desk(px, paper=True):
        shape(sh, MSO_SHAPE.RECTANGLE, ix, dy, iw, 20, "C4CBD2", None, "책상")
        if paper:
            rbox(sh, px - 20, dy + 5, 26, 10, WHITE, 2, "종이")
            rbox(sh, px + 12, dy + 8, 14, 2.6, NAVY, 1.3, "펜")

    if kind in ("normal", "gaze"):
        px = cx if kind == "normal" else cx - 34
        chair(px)
        man(px, BLUE, (0, 0) if kind == "normal" else (3.2, 1.2))
        desk(px)
        _bracket(sh, px, dy - 41, 17, 17, BLUE if kind == "normal" else RED)
        if kind == "gaze":
            c = line(sh, px + 16, dy - 39, ix + iw - 16, dy - 20, RED, 1.5, cap=False); c.name = "시선 방향"
            _dash(c, head=True)
            rbox(sh, ix + iw - 44, dy - 14, 30, 14, "8A939B", 3, "화면 밖 물체")
    elif kind == "empty":
        chair(cx)
        for kind_, a in ((MSO_SHAPE.OVAL, (cx - 11, dy - 52, 22, 22)), (MSO_SHAPE.ROUND_2_SAME_RECTANGLE, (cx - 23, dy - 27, 46, 27))):
            g = sh.add_shape(kind_, Pt(a[0]), Pt(a[1]), Pt(a[2]), Pt(a[3])); g.name = "자리 비운 사람"
            g.fill.background(); g.line.color.rgb = rgb(RED); g.line.width = Pt(1.2); _dash(g)
            if kind_ != MSO_SHAPE.OVAL:
                g.adjustments[0] = 0.5; g.adjustments[1] = 0
        desk(cx)
        _bracket(sh, cx, dy - 30, 32, 28, RED)
    else:  # extra
        px, qx = cx - 44, ix + iw - 44
        chair(px); man(px, BLUE)
        man(qx, "8A939B", (-3, 0.6), s=1.12)
        desk(px)
        _bracket(sh, px, dy - 41, 17, 17, BLUE)
        _bracket(sh, qx, dy - 46, 19, 19, RED)
