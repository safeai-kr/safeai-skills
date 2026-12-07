"""예시: '도입 전 → 도입 후' 성과 장 두 가지(kit.py 사용법 견본).

usage: python3 example_before_after.py <결과.pptx> [a|b]
  a  결과 강조형: 도입 전은 회색, 도입 후 열 전체에 연파랑 띠
  b  그림 비교형: 도입 전은 빨강, 도입 후는 파랑, 숫자 옆에 작은 그림 (기본)
내용은 가상의 AI 회사가 기획 절차를 정립한 사례이고, 회사와 숫자는 모두 지어낸 것이다.
"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from kit import *

EYEBROW = '기획 절차 도입 성과'
TITLE = '기획 절차 도입으로 기획서 작성 3주 → 5영업일, 착수 뒤 범위 변경 절반 이하'
KPIS = [('kpi_calendar', '5영업일', '기획서 작성 기간'), ('kpi_gear', '4건', '착수 뒤 범위 변경 (과제 20건 중)'),
        ('kpi_trend', '60% ↑', '초안 작성 속도')]
ROWS = [  # 영역, 지표, 도입 전, 도입 후, 효과, 효과 설명
    ('기간', '기획서 작성 기간', '3주', '5영업일', '착수 시점 앞당김', '표준 양식 한 장으로 작성 기간 단축'),
    ('변경', '착수 뒤 범위 변경 (과제 20건)', '9건', '4건', '다시 만드는 일 감소', '착수 전에 범위와 성공 지표 확정'),
    ('검토', '기획 검토 참여', '1인', '3인', '검토 절차 도입', '기획 · 개발 · 디자인이 함께 검토'),
    ('도구', 'AI 초안 도구 활용', '미사용', '60% ↑', '초안 작성 속도 향상', '이전보다 초안 작성 60% 빠름'),
]
NOTES = ('핵심: 기획 절차를 도입한 뒤 기획서 작성 기간이 3주에서 5영업일로 줄고, 착수 뒤 범위가 바뀐 과제가 20건 중 9건에서 4건으로 줄었음. '
         '성과: ① 기간 3주 → 5영업일 ② 범위 변경 9건 → 4건 ③ 기획 검토 참여 1인 → 3인(기획·개발·디자인) ④ AI 초안 도구로 초안 작성 60% 빠름. '
         '근거: 과제 기록 32건, 변경 요청 214건, 검토 회의록 58회를 대조함. 주의: 시범 적용 2개 팀 기준이며 전사 적용 뒤 다시 측정함. '
         '이 장의 회사와 숫자는 모두 지어낸 예시임.')


def draw_b(prs, page=6):
    """그림 비교형."""
    s = base(prs, EYEBROW, TITLE, page)
    kpi_row(s, KPIS)
    HY = 2.62
    label(s, 0.5, HY, 1.5, 0.3, '영역', 13, True, NAVY)
    text(s, 2.75, HY, 3.2, 0.3, [[R_('도입 전', 13, True, RED), R_('   문제 상태', 10, False, MUTED)]])
    text(s, 6.35, HY, 3.2, 0.3, [[R_('도입 후', 13, True, BLUE), R_('   기획 절차 도입 뒤', 10, False, MUTED)]])
    label(s, 9.9, HY, 2.9, 0.3, '효과', 13, True, NAVY)
    line(s, L, HY + 0.38, W, 0, '000000', 1.75)
    RH, Y0 = 0.74, HY + 0.46
    for i, (area, metric, before, after, eff, eff2) in enumerate(ROWS):
        y = Y0 + i * RH
        cy = y + 0.33
        if i:
            line(s, L, y - 0.04, W, 0, 'D9D9D9', 0.5)
        label(s, 0.5, y + 0.08, 1.55, 0.28, area, 12.5, True, NAVY)
        label(s, 0.5, y + 0.36, 2.2, 0.22, metric, 9)
        text(s, 2.75, y + 0.1, 1.2, 0.46, [[R_(before, 20, True, MUTED if before == '미사용' else RED, 'Pretendard ExtraBold')]])
        text(s, 6.35, y + 0.1, 1.3, 0.46, [[R_(after, 20, True, BLUE, 'Pretendard ExtraBold')]])
        gb, ga = 3.9, 7.65
        if area == '변경':          # 개수: 같은 전체 칸 수로 그린다
            dots(s, gb, cy - 0.055, 20, 9, on=RED, off='E3E7E9', size=0.075, gap=0.022)
            dots(s, ga, cy - 0.055, 20, 4, on=BLUE, off='E3E7E9', size=0.075, gap=0.022)
        elif area == '기간':        # 기간: 길이 막대
            box(s, gb, cy - 0.06, 1.95, 0.12, RED, radius=0.06)
            box(s, ga, cy - 0.06, 1.95, 0.12, 'E3E7E9', radius=0.06)
            box(s, ga, cy - 0.06, 1.95 * 5 / 15, 0.12, BLUE, radius=0.06)
        elif area == '검토':        # 5명 이하 사람: 사람 모양
            person(s, gb, cy - 0.15, RED, 1.15)
            label(s, gb + 0.36, cy - 0.12, 1.7, 0.24, '기획 담당 혼자 확인', 9, False, GRAY)
            for k in range(3):
                person(s, ga + k * 0.3, cy - 0.15, BLUE, 1.15)
            label(s, ga + 0.96, cy - 0.12, 1.3, 0.24, '세 직무가 함께', 9, False, GRAY)
        else:                       # 향상률: 기준 구간 연파랑 + 늘어난 구간 파랑
            box(s, gb, cy - 0.06, 1.22, 0.12, 'E3E7E9', radius=0.06)
            label(s, gb + 1.3, cy - 0.12, 0.6, 0.24, '기준', 9, False, GRAY)
            box(s, ga, cy - 0.06, 1.95, 0.12, BLUE, radius=0.06)
            box(s, ga, cy - 0.06, 1.22, 0.12, BLUE_SOFT, radius=0.06)
        arrow(s, 6.02, cy - 0.1)
        label(s, 9.9, y + 0.08, 2.93, 0.28, eff, 12, True, NAVY)
        label(s, 9.9, y + 0.36, 2.93, 0.22, eff2, 9)
    band(s, Y0 + 4 * RH + 0.16, '진단 근거',
         [('32건', '과제 기록'), ('214건', '변경 요청'), ('58회', '검토 회의록'), ('세 기록을 처음으로 대조', '문제를 숫자로 확인')])
    footnote(s, '주: 시범 적용 2개 팀 기준이며 전사 적용 뒤 다시 측정')
    set_notes(s, NOTES)
    finish(s)
    return s


def draw_a(prs, page=5):
    """결과 강조형."""
    s = base(prs, EYEBROW, TITLE, page)
    kpi_row(s, KPIS)
    HY = 2.62
    head(s, L, HY, W, '성과', '도입 전후 비교', 'plan')
    RH, Y0 = 0.74, HY + 0.82
    BX, BW = 5.4, 2.26
    for i in range(1, 4):
        line(s, L, Y0 + i * RH - 0.04, W, 0, 'D9D9D9', 0.5)
    box(s, BX, HY + 0.42, BW, 0.4 + 4 * RH - 0.06, BLUE_T, radius=0.1)
    for x, t, c, w, al in [(0.5, '구분', INK, 2, 'l'), (3.65, '도입 전', INK, 1.5, 'l'), (BX, '도입 후', BLUE, BW, 'c'), (8.05, '달라진 점', INK, 3, 'l')]:
        label(s, x, HY + 0.5, w, 0.2, t, 9, False, c, align=al)
    for i, (area, metric, before, after, eff, eff2) in enumerate(ROWS):
        y = Y0 + i * RH
        label(s, 0.5, y + 0.08, 1.55, 0.28, area, 12.5, True, NAVY)
        label(s, 0.5, y + 0.36, 2.6, 0.22, metric, 9)
        text(s, 3.65, y + 0.1, 1.2, 0.46, [[R_(before, 16, True, MUTED, 'Pretendard')]])
        label(s, 5.0, y + 0.1, 0.3, 0.46, '→', 12, False, MUTED)
        text(s, BX, y + 0.1, BW, 0.46, [[R_(after, 20, True, BLUE, 'Pretendard ExtraBold')]], align='c')
        label(s, 8.05, y + 0.08, 4.7, 0.28, eff, 12, True, NAVY)
        label(s, 8.05, y + 0.36, 4.7, 0.22, eff2, 9)
    yb = Y0 + 4 * RH + 0.16
    box(s, L, yb, W, 0.55, BLUE_T, radius=0.1)
    label(s, L + 0.2, yb, 1.5, 0.55, '진단 근거', 12, True, BLUE)
    line(s, L + 1.7, yb + 0.15, 0, 0.25, BLUE_LINE, 0.75)
    label(s, L + 1.92, yb, 9, 0.55, '과제 기록 32건 · 변경 요청 214건 · 검토 회의록 58회를 대조해 문제를 처음으로 숫자로 확인', 10.5)
    set_notes(s, NOTES)
    finish(s)
    return s


if __name__ == '__main__':
    out = sys.argv[1]
    prs = new_deck()
    (draw_a if len(sys.argv) > 2 and sys.argv[2] == 'a' else draw_b)(prs)
    prs.save(out)
    print('saved', out)
