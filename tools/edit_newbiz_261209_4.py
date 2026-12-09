import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.dml import MSO_THEME_COLOR as TC
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
src, out = sys.argv[1:3]
p = Presentation(src)
sl = p.slides[5]
for sh in list(sl.shapes):
    if sh.shape_id not in {2, 3, 5}:
        sh._element.getparent().remove(sh._element)

def text(x, y, w, h, runs, anchor=MSO_ANCHOR.TOP, align=None):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    for a in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, a, 0)
    first = True
    for para in runs:
        q = tf.paragraphs[0] if first else tf.add_paragraph(); first = False
        if align: q.alignment = align
        for t, size, bold, color in para:
            r = q.add_run(); r.text = t; f = r.font
            f.size = Pt(size); f.bold = bold; f.name = 'Pretendard'; f.color.theme_color = color
    return tb
def box(x, y, w, h, fill, line=None):
    s = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = 0.08
    s.fill.solid(); s.fill.fore_color.theme_color = fill
    if line: s.line.color.theme_color = line; s.line.width = Pt(1.5)
    else: s.line.fill.background()
    s.shadow.inherit = False
    return s

# 왼쪽: 데이터 수집 (세로 흐름)
LX, LW, Y0, BH, GAP = 0.6, 4.3, 2.45, 0.95, 0.35
text(LX, 1.95, LW, 0.4, [[('데이터 수집', 16, True, TC.TEXT_2)]])
steps = [('예비 교사', '소속 교대·학년, 저장·이용 자료'), ('발령 후 정보 갱신', '발령 학교급, 담당 교과'), ('발령 1년 차', '완성팩·첫 사용 안내·큐레이션 이용 기록')]
for i, (t, b) in enumerate(steps):
    y = Y0 + i * (BH + GAP); hi = i == 2
    box(LX, y, LW, BH, TC.ACCENT_5 if hi else TC.BACKGROUND_2, TC.ACCENT_1 if hi else None)
    text(LX + 0.25, y, LW - 0.5, BH, [[(t, 16, True, TC.ACCENT_1 if hi else TC.TEXT_2)], [(b, 13, False, TC.TEXT_1)]], MSO_ANCHOR.MIDDLE)
    if i < 2:
        text(LX, y + BH, LW, GAP, [[('↓', 16, True, TC.ACCENT_4)]], MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER)
END = Y0 + 3 * BH + 2 * GAP
# 가운데 화살표
text(LX + LW, Y0, 0.9, END - Y0, [[('›', 40, False, TC.ACCENT_4)]], MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER)
# 오른쪽: 데이터 활용 (목록 + 구분선)
RX = LX + LW + 0.9; RW = 12.73 - RX
text(RX, 1.95, RW, 0.4, [[('데이터 활용', 16, True, TC.TEXT_2)]])
uses = [('미이용 선생님 파악', '가입 후 쓰지 않는 선생님께 첫 사용 안내 다시 발송'), ('완성팩 구성 개선', '이용 상위 자료를 기준으로 다음 해 구성'),
        ('첫 사용 안내 개선', '안내 단계별 이탈과 문의 유형 분석'), ('큐레이션 시기 조정', '이용이 몰리는 시기에 맞춰 안내 시점 조정'),
        ('MOU 성과 확인', '교대별 발령 후 이용 현황(YBM 교과서 채택·비채택 학교 구분)을 편집국(MOU 담당)과 공유')]
RH = (END - Y0) / len(uses)
LBW = 2.3
for i, (t, b) in enumerate(uses):
    y = Y0 + i * RH
    ln = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(RX), Inches(y), Inches(RX + RW), Inches(y))
    ln.line.color.theme_color = TC.ACCENT_6; ln.line.width = Pt(0.75)
    text(RX + 0.1, y, LBW, RH, [[(t, 15, True, TC.ACCENT_1)]], MSO_ANCHOR.MIDDLE)
    text(RX + 0.1 + LBW, y, RW - LBW - 0.1, RH, [[(b, 14, False, TC.TEXT_1)]], MSO_ANCHOR.MIDDLE)
ln = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(RX), Inches(END), Inches(RX + RW), Inches(END))
ln.line.color.theme_color = TC.ACCENT_6; ln.line.width = Pt(0.75)
p.save(out); print('saved')
