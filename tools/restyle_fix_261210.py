import sys
from pptx import Presentation
from pptx.util import Inches, Pt
k, src, dst = sys.argv[1:4]
p = Presentation(src)
if k == 'newbiz':
    s = p.slides[2]
    for sh in s.shapes:
        t = Inches(1.5); b = Inches(6.3)
        if t < sh.top < b:
            sh.top = sh.top - Inches(0.45)
            if sh.name.startswith('bg'):
                sh.height = sh.height + Inches(0.3)
            if sh.shape_id == 25:
                sh.top = sh.top + Inches(0.3)
else:
    s = p.slides[5]
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text in ('기록은 즉시, 분석은 2분기', '대장 1분기 · 매뉴얼 2분기'):
            sh.width = Inches(1.88)
            sh.text_frame.word_wrap = False
            for par in sh.text_frame.paragraphs:
                for r in par.runs: r.font.size = Pt(9.5)
p.save(dst)
