"""발표자 메모 점검: python check_notes.py deck.pptx [건너뛸 쪽 예: 1,2]
- 메모가 빈 장
- 다른 장과 메모가 똑같은 장(복사해 온 장의 메모가 남은 경우)
- 장표에 있는 숫자가 메모에 없는 경우
"""
import re, sys
from pptx import Presentation

prs = Presentation(sys.argv[1])
skip = {int(x) for x in sys.argv[2].split(",")} if len(sys.argv) > 2 else set()
NUM = re.compile(r"\d[\d,.]*")


def slide_text(s):
    out = []
    for sh in s.shapes:
        if sh.has_text_frame:
            out.append(sh.text_frame.text)
        if sh.shape_type == 6:  # group
            out += [g.text_frame.text for g in sh.shapes if g.has_text_frame]
        if sh.has_table:
            out += [c.text for r in sh.table.rows for c in r.cells]
    return " ".join(out)


notes, problems = {}, 0
for i, s in enumerate(prs.slides, 1):
    if i in skip:
        continue
    n = s.notes_slide.notes_text_frame.text.strip() if s.has_notes_slide else ""
    if not n:
        print(f"{i}쪽: 메모 없음"); problems += 1; continue
    if n in notes:
        print(f"{i}쪽: {notes[n]}쪽과 메모가 똑같음 (복사해 온 메모가 남았는지 확인)"); problems += 1
    notes.setdefault(n, i)
    flat = n.replace(" ", "")
    nums = {m.rstrip(".,") for m in NUM.findall(slide_text(s))}
    miss = sorted(x for x in nums if len(x.replace(",", "")) >= 2 and x not in flat)
    if miss:
        print(f"{i}쪽: 장표 숫자 중 메모에 없는 것 {miss} (그래프 눈금·날짜면 넘어감)"); problems += 1
print("문제 없음" if problems == 0 else f"점검 항목 {problems}개")
