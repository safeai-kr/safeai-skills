"""기준 덱의 글자 스타일과 선 두께를 모두 뽑는다: python extract_styles.py 기준덱.pptx [건너뛸 쪽 예: 1,2]
(글꼴, 크기, 굵게, 색)마다 몇 번 쓰였는지, 어느 쪽에 있는지, 예시 글을 많이 쓰인 순서로 보여 준다.
사용자가 준 덱을 고치거나 그 덱 스타일로 새 장을 만들 때 먼저 돌려서 deck_tools.STYLE 과 맞는지 확인한다."""
import sys
from collections import defaultdict
from pptx import Presentation
from pptx.oxml.ns import qn

prs = Presentation(sys.argv[1])
skip = {int(x) for x in sys.argv[2].split(",")} if len(sys.argv) > 2 else set()
seen = defaultdict(list)


def walk(shapes, si):
    for sh in shapes:
        if sh.shape_type == 6:
            walk(sh.shapes, si); continue
        if not sh.has_text_frame:
            continue
        for para in sh.text_frame.paragraphs:
            for r in para.runs:
                if not r.text.strip():
                    continue
                rp = r._r.find(qn("a:rPr"))
                lat = rp.find(qn("a:latin")) if rp is not None else None
                face = lat.get("typeface") if lat is not None else "(상속)"
                size = r.font.size.pt if r.font.size else None
                try:
                    color = str(r.font.color.rgb)
                except Exception:
                    color = None
                seen[(face, size, r.font.bold, color)].append((si, r.text.strip()[:18]))


for i, s in enumerate(prs.slides, 1):
    if i not in skip:
        walk(s.shapes, i)
print("글꼴 | 크기 | 굵게 | 색 | 횟수 | 쪽 | 예시")
for (face, size, bold, color), v in sorted(seen.items(), key=lambda kv: -len(kv[1])):
    pages = ",".join(str(p) for p in sorted({x[0] for x in v}))
    print(f"{face} | {size} | {bold} | {color} | {len(v)} | {pages} | {' / '.join(t for _, t in v[:3])}")


# ---- 선 두께 ----
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
lines = defaultdict(list)


def walk_lines(shapes, si):
    for sh in shapes:
        if sh.shape_type == 6:
            walk_lines(sh.shapes, si); continue
        spPr = sh._element.find(qn("p:spPr"))
        ln = spPr.find(qn("a:ln")) if spPr is not None else None
        if ln is None or ln.find(qn("a:noFill")) is not None or ln.find(qn("a:solidFill")) is None:
            continue
        if sh.width > 12700 and sh.height > 12700:
            continue  # 도형 테두리·아이콘 선은 뺀다
        w = int(ln.get("w")) / 12700 if ln.get("w") else 0.5  # 두께 없음 = 테마 기본 0.5pt
        clr = ln.find(qn("a:solidFill"))[0]
        c = clr.get("val") if clr.tag.endswith("srgbClr") else clr.get("val") + "".join(f"/{x.get('val')}" for x in clr)
        lines[(round(w, 2), c, "가로" if sh.height <= 12700 else "세로")].append(si)


for i, s in enumerate(prs.slides, 1):
    if i not in skip:
        walk_lines(s.shapes, i)
print("\n선 두께 | 색 | 방향 | 횟수 | 쪽")
for (w, c, d), v in sorted(lines.items(), key=lambda kv: -len(kv[1])):
    print(f"{w} | {c} | {d} | {len(v)} | {','.join(str(x) for x in sorted(set(v)))}")
