import sys, copy
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.oxml.ns import qn
from lxml import etree
src, out = sys.argv[1:3]
p = Presentation(src)
sl = p.slides[5]
assert '데이터 수집' in ''.join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame)
keep = {2, 3, 5}  # 머리말, 제목, 쪽 번호
for sh in list(sl.shapes):
    if sh.shape_id not in keep:
        sh._element.getparent().remove(sh._element)

groups = [
    ('데이터 수집', [
        ('예비 교사', '소속 교대·학년, 저장·이용 자료'),
        ('발령 후 정보 갱신', '발령 학교급, 담당 교과'),
        ('발령 1년 차', '완성팩·첫 사용 안내·큐레이션 이용 기록')]),
    ('데이터 활용', [
        ('미이용 선생님 파악', '가입 후 쓰지 않는 선생님께 첫 사용 안내 다시 발송'),
        ('완성팩 구성 개선', '이용 상위 자료를 기준으로 다음 해 구성'),
        ('첫 사용 안내 개선', '안내 단계별 이탈과 문의 유형 분석'),
        ('큐레이션 시기 조정', '이용이 몰리는 시기에 맞춰 안내 시점 조정'),
        ('MOU 성과 확인', '교대별 발령 후 이용 현황(YBM 교과서 채택·비채택 학교 구분)을 편집국(MOU 담당)과 공유')]),
]
tb = sl.shapes.add_textbox(Inches(0.6), Inches(1.95), Inches(12.13), Inches(4.8))
tf = tb.text_frame; tf.word_wrap = True
for a in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, a, 0)
first = True
def para():
    global first
    q = tf.paragraphs[0] if first else tf.add_paragraph(); first = False
    return q
def run(q, text, size, bold, color):
    r = q.add_run(); r.text = text; f = r.font
    f.size = Pt(size); f.bold = bold; f.name = 'Pretendard'; f.color.theme_color = color
    return r
def bullet(q):
    pPr = q._p.get_or_add_pPr(); pPr.set('marL', str(Inches(0.25))); pPr.set('indent', str(-Inches(0.2)))
    bu = etree.SubElement(pPr, qn('a:buChar')); bu.set('char', '•')
for gi, (h, items) in enumerate(groups):
    q = para(); run(q, h, 16, True, MSO_THEME_COLOR.TEXT_2)
    q.space_before = Pt(0 if gi == 0 else 22); q.space_after = Pt(8)
    for lab, desc in items:
        q = para(); bullet(q); q.space_after = Pt(6)
        run(q, lab + ': ', 14, True, MSO_THEME_COLOR.TEXT_2)
        run(q, desc, 14, False, MSO_THEME_COLOR.TEXT_1)
p.save(out); print('saved')
