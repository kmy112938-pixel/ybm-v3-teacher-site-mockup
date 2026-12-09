import sys
from pptx import Presentation
src, img, out = sys.argv[1:4]
p = Presentation(src)
def shape(sl, sid):
    for sh in sl.shapes:
        if sh.shape_id == sid: return sh
def set_para(par, text):
    par.runs[0].text = text
    for r in par.runs[1:]: r._r.getparent().remove(r._r)
# 4장 ④: 저장 자료 승계 줄 삭제
tf = shape(p.slides[3], 18).text_frame
last = tf.paragraphs[-1]; assert '저장한 자료' in last.text; last._p.getparent().remove(last._p)
# 5장 화면 예시: 이미지 교체, 1번 설명 변경
s5 = p.slides[4]
pic = shape(s5, 7); rId = pic._element.blipFill.blip.rEmbed
s5.part.related_part(rId)._blob = open(img, 'rb').read()
t = shape(s5, 11).text_frame
set_para(t.paragraphs[0], '첫 사용 안내'); set_para(t.paragraphs[1], '처음 접속하면 무엇부터 볼지 상단에서 순서대로 안내')
# 7장 MVP: 자료 저장 삭제
tf = shape(p.slides[6], 15).text_frame
q = tf.paragraphs[1]; set_para(q, q.text.replace(', 자료 저장', ''))
p.save(out); print('saved')
