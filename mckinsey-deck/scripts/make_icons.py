"""1번 파일에서 아이콘 묶음을 떼어 아이콘 모음 pptx 를 만든다."""
import copy, sys, re
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
SRC, OUT = sys.argv[1:3]
src = Presentation(SRC)
MAP = {
    7: {'KPI 아이콘 1': 'kpi_people', 'KPI 아이콘 2': 'kpi_org', 'KPI 아이콘 3': 'kpi_trend',
        '장치팀 아이콘': 'chip', '촬영팀 아이콘': 'camera', '로봇팀 아이콘': 'robot',
        '검토팀 아이콘': 'check', '플랫폼팀 아이콘': 'modules', 'AI 리서치팀 아이콘': 'sparkle'},
    9: {'KPI 아이콘 1': 'kpi_person', 'KPI 아이콘 2': 'kpi_calendar', 'KPI 아이콘 3': 'kpi_gear',
        '단계 아이콘 1': 'step_flask', '단계 아이콘 2': 'step_gear', '단계 아이콘 3': 'step_share'},
    10: {'KPI 아이콘 1': 'kpi_steps', 'KPI 아이콘 2': 'kpi_pin', 'KPI 아이콘 3': 'kpi_money'},
    6: {'화살표 (색 변경 가능)': 'arrow_tri'},
}
lib = Presentation(); lib.slide_width, lib.slide_height = Inches(13.333), Inches(7.5)
sl = lib.slides.add_slide(lib.slide_layouts[6])
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
i = 0; nid = 100
for si, m in MAP.items():
    for sh in src.slides[si - 1].shapes:
        if sh.name in m:
            key = m[sh.name]
            el = copy.deepcopy(sh._element)
            xml = etree.tostring(el).decode()
            assert 'r:embed' not in xml and 'r:id' not in xml, key
            # 테마에 기대는 그림자·테두리를 끊는다(다른 파일에 붙여도 모양이 같게)
            for sp in el.iter(P + 'sp'):
                spPr = sp.find(P + 'spPr'); st = sp.find(P + 'style')
                has_fill = any(spPr.find(A + t) is not None for t in ('solidFill', 'noFill', 'gradFill'))
                if st is not None and has_fill:
                    sp.remove(st)
                    if spPr.find(A + 'ln') is None:
                        ln = etree.SubElement(spPr, A + 'ln'); etree.SubElement(ln, A + 'noFill')
                    if spPr.find(A + 'effectLst') is None:
                        etree.SubElement(spPr, A + 'effectLst')
            for c in el.iter(P + 'cNvPr'):
                nid += 1; c.set('id', str(nid))
            el.find(f'.//{P}cNvPr').set('name', 'icon:' + key)
            col, row = i % 8, i // 8
            off = el.find(f'.//{A}xfrm/{A}off')
            off.set('x', str(int(Inches(0.6 + col * 1.55)))); off.set('y', str(int(Inches(0.8 + row * 1.6))))
            sl.shapes._spTree.append(el)
            tb = sl.shapes.add_textbox(Inches(0.4 + col * 1.55), Inches(1.45 + row * 1.6), Inches(1.4), Inches(0.3))
            tb.text_frame.text = key; tb.text_frame.paragraphs[0].runs[0].font.size = Pt(9)
            i += 1
print('icons', i)
lib.save(OUT)
