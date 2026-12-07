import sys, copy
from lxml import etree
from pptx import Presentation

"""1~N쪽의 각진 상자·막대·라벨을 둥근 모서리로 바꾼다.

사용: python round_corners.py 입력.pptx 출력.pptx [건너뛸 쪽 번호, 예: 1,11]
- 반지름 = min(6pt, 짧은 변의 30%). 4pt보다 얇은 선·구분선은 그대로 둔다.
- 가로로 붙은 조각(예: 라벨 + 막대, 누적 막대)은 바깥쪽 끝만 둥글게 하고 이음새는 반듯하게 둔다.
- TOP_ONLY 에 이름을 적은 세로 막대는 윗모서리만 둥글게 한다(바닥선에 붙은 막대그래프).
- 화살표 도형(셰브런·오각형)과 사진은 바꾸지 않는다.
"""
SRC, OUT = sys.argv[1], sys.argv[2]
SKIP = {int(v) for v in sys.argv[3].split(",")} if len(sys.argv) > 3 else set()
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
ns = {"a": A, "p": P}
EMU = 12700
prs = Presentation(SRC)


def geom(sp):
    x = sp.find("p:spPr/a:xfrm", ns)
    if x is None: return None
    o, e = x.find("a:off", ns), x.find("a:ext", ns)
    return [int(o.get("x")), int(o.get("y")), int(e.get("cx")), int(e.get("cy"))], o, e


def visible(sp):
    spPr = sp.find("p:spPr", ns)
    if spPr.find("a:solidFill", ns) is not None: return True
    ln = spPr.find("a:ln", ns)
    return ln is not None and ln.find("a:solidFill", ns) is not None


def set_geom(sp, prst, avs):
    pg = sp.find("p:spPr/a:prstGeom", ns)
    pg.set("prst", prst)
    for c in list(pg): pg.remove(c)
    av = etree.SubElement(pg, f"{{{A}}}avLst")
    for name, val in avs:
        gd = etree.SubElement(av, f"{{{A}}}gd"); gd.set("name", name); gd.set("fmla", f"val {int(val)}")


def radius(w, h):
    return min(6 * EMU, 0.3 * min(w, h))



def set_side_round(sp, w, h, r, side):
    spPr = sp.find("p:spPr", ns)
    pg = spPr.find("a:prstGeom", ns)
    def pt(x, y): return f'<a:pt x="{int(x)}" y="{int(y)}"/>'
    def arc(st): return f'<a:arcTo wR="{r}" hR="{r}" stAng="{st*60000}" swAng="5400000"/>'
    if side == "left":
        d = (f"<a:moveTo>{pt(r,0)}</a:moveTo><a:lnTo>{pt(w,0)}</a:lnTo><a:lnTo>{pt(w,h)}</a:lnTo>"
             f"<a:lnTo>{pt(r,h)}</a:lnTo>{arc(90)}<a:lnTo>{pt(0,r)}</a:lnTo>{arc(180)}<a:close/>")
    else:
        d = (f"<a:moveTo>{pt(0,0)}</a:moveTo><a:lnTo>{pt(w-r,0)}</a:lnTo>{arc(270)}<a:lnTo>{pt(w,h-r)}</a:lnTo>"
             f"{arc(0)}<a:lnTo>{pt(0,h)}</a:lnTo><a:close/>")
    cg = etree.fromstring(f'<a:custGeom xmlns:a="{A}"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
                          f'<a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="{int(w)}" h="{int(h)}">{d}</a:path></a:pathLst></a:custGeom>')
    spPr.replace(pg, cg)

# special: slide 3 column-chart bars -> round top only
TOP_ONLY = {}  # 예: {4: {"Shape 14", "Shape 17"}}

report = {}
for si, slide in enumerate(prs.slides, 1):
    if si in SKIP: continue
    tree = slide.shapes._spTree
    cands = []
    for sp in tree.iter(f"{{{P}}}sp"):
        pg = sp.find("p:spPr/a:prstGeom", ns)
        if pg is None or pg.get("prst") != "rect" or not visible(sp): continue
        g = geom(sp)
        if g is None: continue
        (x, y, w, h), o, e = g
        if min(w, h) < 4 * EMU: continue  # hairlines / dividers
        cands.append((sp, x, y, w, h, o, e))
    # chains: same top & height, touching horizontally
    by_row = {}
    for c in cands:
        by_row.setdefault((round(c[2] / EMU), round(c[4] / EMU)), []).append(c)
    left_of, right_of = set(), set()   # has neighbour on the right / on the left
    for row in by_row.values():
        row.sort(key=lambda c: c[1])
        for a, b in zip(row, row[1:]):
            if abs((a[1] + a[3]) - b[1]) <= EMU:
                left_of.add(id(a[0])); right_of.add(id(b[0]))
    n = 0
    for sp, x, y, w, h, o, e in cands:
        name = sp.find("p:nvSpPr/p:cNvPr", ns).get("name")
        r = radius(w, h)
        if name in TOP_ONLY.get(si, ()):
            set_geom(sp, "round2SameRect", [("adj1", r / min(w, h) * 100000), ("adj2", 0)])
            n += 1; continue
        hasR, hasL = id(sp) in left_of, id(sp) in right_of
        if hasR and hasL:
            n += 1; continue                       # middle piece stays square
        if hasR or hasL:
            rr = int(min(0.3 * h, 6 * EMU, w / 2))
            set_side_round(sp, w, h, rr, "left" if hasR else "right")
            n += 1; continue
        set_geom(sp, "roundRect", [("adj", r / min(w, h) * 100000)])
        n += 1
    report[si] = n
print("rounded per slide:", report)

prs.save(OUT)
