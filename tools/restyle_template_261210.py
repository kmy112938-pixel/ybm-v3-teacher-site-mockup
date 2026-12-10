"""Y클라우드 2030 전략 장표 템플릿 기준으로 보고서 장표를 다시 입힌다.
usage: python3 restyle.py in.pptx out.pptx <newbiz|personal>
"""
import sys, re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

src, out, kind = sys.argv[1:4]
p = Presentation(src)
N = len(p.slides)

NAVY, INK, TEAL, BRONZE, SUB, GRAY, RULE = '0E2538', '1B2A38', '1F6F7C', '8C7B5C', '5C7080', '8C99A4', 'C9D0D6'
FONT_LATIN, FONT_EA = 'Arial', 'Malgun Gothic'

# 1) 테마 색·글꼴
theme_map = {'dk1': INK, 'dk2': INK, 'lt2': 'F4F6F7', 'accent1': TEAL, 'accent2': '4A9AA4', 'accent3': NAVY,
             'accent4': GRAY, 'accent5': 'E1EEE9', 'accent6': 'DDE1E5', 'hlink': TEAL}
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
master = p.slide_master
theme = master.part.part_related_by(RT.THEME)
tx = theme.blob.decode('utf-8')
for k, v in theme_map.items():
    tx = re.sub(rf'(<a:{k}>\s*<a:srgbClr val=")[0-9A-Fa-f]{{6}}', rf'\g<1>{v}', tx)
tx = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*', rf'\g<1>{FONT_LATIN}', tx)
theme._blob = tx.encode('utf-8')

# 2) 슬라이드 안 직접 지정 색·글꼴
hex_map = {'0050B9': TEAL, '003A8C': NAVY, '006AFF': '4A9AA4', 'E8F0FB': 'E1EEE9', '0B1F45': INK, 'F08300': 'D9822B',
           'D5DAE3': 'DDE1E5', '7D7D7D': GRAY, 'F3F5F9': 'F4F6F7', '222222': INK}
def fix_xml(el):
    for c in el.iter(qn('a:srgbClr')):
        v = c.get('val', '').upper()
        if v in hex_map: c.set('val', hex_map[v])
    for tag, face in ((qn('a:latin'), FONT_LATIN), (qn('a:ea'), FONT_EA), (qn('a:cs'), FONT_LATIN)):
        for f in el.iter(tag):
            if f.get('typeface') in ('Pretendard', 'Noto Sans KR', 'Malgun Gothic'): f.set('typeface', face)
for s in p.slides: fix_xml(s._element)
for l in p.slide_layouts: fix_xml(l._element)
fix_xml(master._element)

I = lambda v: v / 914400
def style(sh, size, color, bold=None):
    for par in sh.text_frame.paragraphs:
        for r in par.runs:
            f = r.font; f.size = Pt(size); f.color.rgb = RGBColor.from_string(color)
            f.name = FONT_LATIN
            if bold is not None: f.bold = bold
            rPr = r._r.get_or_add_rPr()
            ea = rPr.find(qn('a:ea'))
            if ea is None: ea = etree.SubElement(rPr, qn('a:ea'))
            ea.set('typeface', FONT_EA)
def place(sh, x, y, w, h):
    sh.left, sh.top, sh.width, sh.height = Inches(x), Inches(y), Inches(w), Inches(h)
def rect(s, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
    r = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    r.fill.solid(); r.fill.fore_color.rgb = RGBColor.from_string(color); r.line.fill.background(); r.shadow.inherit = False
    return r
def line(s, x, y, w, color, pt=0.75):
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x + w), Inches(y))
    c.line.color.rgb = RGBColor.from_string(color); c.line.width = Pt(pt)
    return c
def textbox(s, x, y, w, h, text, size, color, bold=False, align=None, anchor=MSO_ANCHOR.TOP):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = tb.text_frame
    tf.word_wrap = True; tf.vertical_anchor = anchor
    for a in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, a, 0)
    q = tf.paragraphs[0]; q.text = text
    if align: q.alignment = align
    style(tb, size, color, bold)
    return tb
def to_back(s, sh):
    tree = s.shapes._spTree; tree.remove(sh._element); tree.insert(2, sh._element)
def set_text(sh, text):
    par = sh.text_frame.paragraphs[0]
    if not par.runs: par.add_run()
    par.runs[0].text = text
    for r in par.runs[1:]: r._r.getparent().remove(r._r)
PAGE = re.compile(r'\d\d / \d\d')
def page_box(s):
    for sh in s.shapes:
        if sh.has_text_frame and PAGE.fullmatch(sh.text_frame.text.strip()): return sh

def header(s, idx):
    shs = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    eb = min((sh for sh in shs if I(sh.top) < 0.55), key=lambda sh: sh.top)
    title = next(sh for sh in shs if 0.6 <= I(sh.top) < 0.95 and sh is not eb)
    lead = next((sh for sh in shs if 1.2 <= I(sh.top) < 1.5 and sh.is_placeholder), None)
    place(eb, 0.6, 0.33, 8, 0.2); style(eb, 9, BRONZE, True)
    rect(s, 0.6, 0.56, 0.25, 0.025, NAVY)
    place(title, 0.6, 0.65, 12.13, 0.34); style(title, 18, INK, True)
    if lead is not None:
        place(lead, 0.6, 1.0, 12.13, 0.4); style(lead, 13, SUB, False)
        lead.text_frame.word_wrap = True
    line(s, 0.6, 1.45, 12.13, RULE)
    return title

def page_no(s, i):
    pb = page_box(s)
    if pb is None: pb = textbox(s, 0, 0, 1, 0.25, '', 9, GRAY)
    set_text(pb, f'{i:02d} / {N:02d}')
    place(pb, 11.33, 7.05, 1.17, 0.25); style(pb, 9, GRAY, False)
    for q in pb.text_frame.paragraphs: q.alignment = PP_ALIGN.RIGHT

# 3) 표지
def cover(s):
    bg = s.background.fill; bg.solid(); bg.fore_color.rgb = RGBColor.from_string(NAVY)
    shs = sorted([sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()], key=lambda sh: sh.top)
    eb, title, sub = shs[0], shs[1], shs[2]
    place(eb, 1.0, 1.25, 8, 0.2); style(eb, 9, '9CB0BF', False)
    rect(s, 1.0, 1.5, 0.33, 0.025, '4A9AA4')
    place(title, 1.0, 1.65, 11.3, 0.7); style(title, 40, 'F4F1E8', True)
    rect(s, 1.0, 2.55, 1.0, 0.03, TEAL)
    place(sub, 1.0, 2.76, 10.5, 0.7); style(sub, 16.5, 'E7ECF1', True)
    rect(s, 10.42, 1.33, 2.5, 0.01, '2C4558'); rect(s, 8.23, 6.8, 4.48, 0.03, '2C4558')
    page_no(s, 1)

# 4) 목차
def toc(s, items):
    header(s, 2)
    keep = {sh.shape_id for sh in s.shapes if sh.has_text_frame and (I(sh.top) < 1.0 or PAGE.fullmatch(sh.text_frame.text.strip()))}
    for sh in list(s.shapes):
        if sh.shape_id not in keep: sh._element.getparent().remove(sh._element)
    y0, gap = 1.75, 0.83
    for k, (title, desc, pg) in enumerate(items):
        y = y0 + k * gap
        sq = rect(s, 0.6, y, 0.38, 0.38, TEAL)
        textbox(s, 0.6, y, 0.38, 0.38, f'{k + 1:02d}', 11, 'F2EDE0', True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        textbox(s, 1.19, y + 0.02, 9, 0.3, title, 16.5, INK, True)
        if desc: textbox(s, 1.19, y + 0.35, 9, 0.25, desc, 12, SUB)
        textbox(s, 11.73, y + 0.1, 1.0, 0.25, f'p.{pg:02d}', 12, GRAY, False, PP_ALIGN.RIGHT)
        if k < len(items) - 1: line(s, 0.6, y + gap - 0.15, 12.13, 'E1E5E8')
    page_no(s, 2)

TOCS = {
    'newbiz': [('추진 배경', '', 3), ('서비스 구성', '', 4), ('화면 예시', '', 5), ('데이터 수집 · 활용', '', 6), ('추진 일정 · 체계', '', 7)],
    'personal': [('파트장의 역할과 운영 원칙', '', 3), ('사이트 운영의 고질적 문제', '', 4), ('AI로 일하는 스쿨서비스 파트', '운영 방향 · 추진 과제', 5),
                 ('2027 스쿨서비스 주요 업무', '', 7), ('결론 · 효율화 효과', '', 8)],
}
slides = list(p.slides)
cover(slides[0])
toc(slides[1], TOCS[kind])
for i, s in enumerate(slides[2:], 3):
    header(s, i); page_no(s, i)
p.save(out); print('saved', N)
