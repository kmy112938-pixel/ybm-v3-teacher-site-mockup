import sys
from pptx import Presentation
from pptx.dml.color import RGBColor
src, out = sys.argv[1:3]
p = Presentation(src)
RED = RGBColor(0xE0, 0x1E, 0x1E)
def mark(sl, keys, color=None):
    n = 0
    for sh in sl.shapes:
        if not sh.has_text_frame: continue
        for par in sh.text_frame.paragraphs:
            if any(k in par.text for k in keys):
                for r in par.runs: r.font.color.rgb = color or RED
                n += 1
    assert n >= len(keys), (keys, n)
S = p.slides
mark(S[2], ['발령 학교가 YBM 교과서를 쓰지 않으면', '2,821명'])
mark(S[3], ['첫 1년 큐레이션을 통해', '④ 예비 교사 수업 지원', '목적: 발령 전에 호감', '대상: 교대 재학생·임용 준비생', '교생 실습·임용 수업 실연을'])
mark(S[4], ['첫 사용 안내', '처음 접속하면 무엇부터'])
mark(S[5], ['발령 후 정보 갱신', '소속 교대·학년', '채택·비채택'])
mark(S[6], ['9월 MVP: 예비 교사'])
mark(S[7], ['예비 교사 지원', '교생 실습·임용 실연 자료 구성'], RGBColor(0xFF, 0xD4, 0x00))
# 표지·목차 삭제
lst = p.slides._sldIdLst
for sid in list(lst)[:2]:
    p.part.drop_rel(sid.rId); lst.remove(sid)
p.save(out); print('saved', len(p.slides))
