import sys, re
from pptx import Presentation
src, out = sys.argv[1:3]
p = Presentation(src)
def shape(sl, sid):
    for sh in sl.shapes:
        if sh.shape_id == sid: return sh
    raise KeyError(sid)
def set_text(sh, text):
    par = sh.text_frame.paragraphs[0]; par.runs[0].text = text
    for r in par.runs[1:]: r._r.getparent().remove(r._r)
toc = p.slides[1]
assert shape(toc, 27).text_frame.text == '추진 일정 · 분기별 목표'
set_text(shape(toc, 27), '추진 일정 · 체계')
for sid in (30, 31, 32, 33, 34):
    e = shape(toc, sid)._element; e.getparent().remove(e)
n = len(p.slides)
for s in p.slides:
    for sh in s.shapes:
        if sh.has_text_frame:
            for par in sh.text_frame.paragraphs:
                for r in par.runs:
                    if re.fullmatch(r'\d\d / \d\d', r.text.strip()):
                        r.text = re.sub(r'/ \d\d', f'/ {n:02d}', r.text)
p.save(out); print('saved', n)
