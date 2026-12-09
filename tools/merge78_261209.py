import sys, re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.dml import MSO_THEME_COLOR as TC
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
src, out = sys.argv[1:3]
p = Presentation(src)

def shape(sl, sid):
    for sh in sl.shapes:
        if sh.shape_id == sid: return sh
    raise KeyError(sid)
def set_text(sh, text):
    par = sh.text_frame.paragraphs[0]; par.runs[0].text = text
    for r in par.runs[1:]: r._r.getparent().remove(r._r)

sl = p.slides[6]
assert '추진 일정' in shape(sl, 3).text_frame.text
def text(x, y, w, h, runs, anchor=MSO_ANCHOR.TOP, align=None):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    for a in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, a, 0)
    first = True
    for para in runs:
        q = tf.paragraphs[0] if first else tf.add_paragraph(); first = False
        if align: q.alignment = align
        q.space_after = Pt(3)
        for t, size, bold, color in para:
            r = q.add_run(); r.text = t; f = r.font
            f.size = Pt(size); f.bold = bold; f.name = 'Pretendard'
            if isinstance(color, str): f.color.rgb = __import__('pptx').dml.color.RGBColor.from_string(color)
            else: f.color.theme_color = color
    return tb
def box(x, y, w, h, fill, line=None):
    s = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = 0.08; s.shadow.inherit = False
    s.fill.solid(); s.fill.fore_color.theme_color = fill
    if line: s.line.color.theme_color = line; s.line.width = Pt(1)
    else: s.line.fill.background()

# 7장 아래: 추진 체계 (8장에서 필요한 말만)
Y = 4.45
ln = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.6), Inches(Y), Inches(12.73), Inches(Y))
ln.line.color.theme_color = TC.ACCENT_6; ln.line.width = Pt(0.75)
text(0.6, Y + 0.15, 6, 0.4, [[('추진 체계', 16, True, TC.TEXT_2), ('    완성팩 화면은 AI 작업공간(v3) 기획 안에서 함께 진행', 12, False, TC.ACCENT_4)]])
BY, BH = Y + 0.7, 1.45
OW = 3.9
box(0.6, BY, OW, BH, TC.ACCENT_1)
text(0.85, BY, OW - 0.5, BH, [[('주관', 12, True, TC.ACCENT_5)], [('스쿨서비스 파트(4명)', 17, True, 'FFFFFF')],
                              [('서비스 기획·화면 설계, 예비 교사 지원, 콘텐츠', 12, False, 'FFFFFF')]], MSO_ANCHOR.MIDDLE)
text(0.6 + OW, BY, 0.6, BH, [[('›', 30, False, TC.ACCENT_4)]], MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER)
depts = [('편집국(MOU 담당)', '교대별 안내 창구, 교내 홍보'), ('편집국', '완성팩 자료 구성·선정 검토'), ('영업', 'Y클라우드 서비스 홍보')]
DX0 = 0.6 + OW + 0.6; DG = 0.2; DW = (12.73 - DX0 - DG * 2) / 3
for i, (t, b) in enumerate(depts):
    x = DX0 + i * (DW + DG)
    box(x, BY, DW, BH, TC.BACKGROUND_1, TC.ACCENT_6)
    text(x + 0.2, BY, DW - 0.4, BH, [[('협업', 11, True, TC.ACCENT_4)], [(t, 15, True, TC.ACCENT_1)], [(b, 12, False, TC.TEXT_1)]], MSO_ANCHOR.MIDDLE)

# 7장 제목
set_text(shape(sl, 3), '5. 추진 일정 · 체계 (2027)')
# 목차: 05 이름 변경, 06 줄 삭제
toc = p.slides[1]
set_text(shape(toc, 27), '추진 일정 · 체계')
for sid in (30, 31, 32, 33, 34):
    e = shape(toc, sid)._element; e.getparent().remove(e)
# 8장 삭제
lst = p.slides._sldIdLst; sid8 = list(lst)[7]
p.part.drop_rel(sid8.rId); lst.remove(sid8)
# 쪽 번호 / 08 → / 07
for s in p.slides:
    for sh in s.shapes:
        if sh.has_text_frame:
            for par in sh.text_frame.paragraphs:
                for r in par.runs:
                    if re.fullmatch(r'\d\d / 08', r.text.strip()): r.text = r.text.replace('/ 08', '/ 07')
p.save(out); print('saved', len(p.slides))
