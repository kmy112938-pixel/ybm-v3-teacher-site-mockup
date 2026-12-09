import sys, copy
from pptx import Presentation
from pptx.util import Inches
src, out = sys.argv[1], sys.argv[2]
p = Presentation(src)
S = lambda n: p.slides[n-1]
def shape(sl, sid):
    for sh in sl.shapes:
        if sh.shape_id == sid: return sh
    raise KeyError(sid)
def set_para(par, text):
    runs = par.runs
    runs[0].text = text
    for r in runs[1:]: r._r.getparent().remove(r._r)
def replace_in(sl, old, new):
    n = 0
    for sh in sl.shapes:
        if not sh.has_text_frame: continue
        for par in sh.text_frame.paragraphs:
            full = ''.join(r.text for r in par.runs)
            if old in full:
                if len(par.runs) == 1 or all(old in r.text for r in par.runs[:1]):
                    par.runs[0].text = par.runs[0].text.replace(old, new) if old in par.runs[0].text else full.replace(old, new)
                    if old not in full.replace(old, new) and par.runs[0].text == full.replace(old, new):
                        for r in par.runs[1:]: r._r.getparent().remove(r._r)
                else:
                    set_para(par, full.replace(old, new))
                n += 1
    assert n, old
def set_paras(sh, texts):
    tf = sh.text_frame
    paras = [q for q in tf.paragraphs if q.runs]
    tmpl = paras[0]._p
    # remove all paragraphs
    for q in list(tf.paragraphs): q._p.getparent().remove(q._p)
    for t in texts:
        np_ = copy.deepcopy(tmpl); tf._txBody.append(np_)
    for q, t in zip(tf.paragraphs, texts): set_para(q, t)

# 표지·3장: 띄어쓰기
replace_in(S(1), '쓰게된', '쓰게 된')
replace_in(S(3), '발령  전', '발령 전')
# 3장 문제 4: 근거 한 줄 추가
sh = shape(S(3), 21)
paras = [q for q in sh.text_frame.paragraphs]
new = copy.deepcopy(paras[0]._p); paras[1]._p.addnext(new)
blank = copy.deepcopy(paras[1]._p); new.addnext(blank)
set_para(sh.text_frame.paragraphs[2], '발령 학교가 YBM 교과서를 쓰지 않으면 Y클라우드를 접할 계기가 없음')
# 3장: 2,821 주석을 아래 ※ 주석 묶음으로 옮기고 카드 높이 확보
sl = S(3)
note = shape(sl, 25); ntext = note.text_frame.text.replace('\n', ' ').replace(')(', ') (')
foot = shape(sl, 30)
f0 = foot.text_frame.paragraphs[0]._p; nf = copy.deepcopy(f0); f0.addprevious(nf)
set_para(foot.text_frame.paragraphs[0], ' '.join(ntext.split()))
note._element.getparent().remove(note._element)
foot.top = Inches(6.42); foot.height = Inches(0.62)
for sid in (6, 10, 14, 18): shape(sl, sid).height = Inches(3.98)
for sid in (9, 13, 17, 21): shape(sl, sid).height = Inches(2.5)
# 4장
replace_in(S(4), '첫 1년차 큐레이션', '첫 1년 큐레이션')
replace_in(S(4), '④ 예비 교사 회원', '④ 예비 교사 수업 지원')
set_paras(shape(S(4), 18), [
    '목적: 발령 전에 호감을 쌓아, 발령 학교의 교과서와 관계없이 AI 작업공간 등 특화 서비스로 Y클라우드를 이용하게 함',
    '대상: 교대 재학생·임용 준비생',
    '교생 실습·임용 수업 실연을 YBM 교과서 자료로 준비',
    '예비 교사 때 저장한 자료를 발령 후 첫 수업 준비에 그대로 사용'])
# 5장 화면 예시
replace_in(S(5), '예비 교사 시기 저장 자료를 발령 후 계정에서 이어서 사용', '예비 교사 때 저장한 자료를 발령 후에도 이어서 사용')
# 6장 데이터
replace_in(S(6), '발령 후 계정 전환', '발령 후 정보 갱신')
replace_in(S(6), '가입 교대·학년, 저장 자료', '소속 교대·학년, 저장·이용 자료')
replace_in(S(6), '교대별 가입·이용 현황을 편집국(MOU 담당)과 공유', '교대별 발령 후 이용 현황(YBM 교과서 채택·비채택 학교 구분)을 편집국(MOU 담당)과 공유')
# 7장 일정: 3분기 MVP 범위
sh = shape(S(7), 15)
q0 = sh.text_frame.paragraphs[0]._p; q1 = copy.deepcopy(q0); q0.addnext(q1)
set_para(sh.text_frame.paragraphs[1], '9월 MVP: 예비 교사 수업 준비 자료(교생 실습·임용 실연) 오픈, 자료 저장')
for sid in (19, 20): shape(S(7), sid).top = Inches(4.45)
# 8장 추진 체계
replace_in(S(8), '예비 교사 회원 운영', '예비 교사 지원')
replace_in(S(8), '가입·계정 전환, MOU 교대 안내', '교생 실습·임용 실연 자료 구성, MOU 교대 안내')
p.save(out); print('saved')
