// 업데이트 관리 V1 — 화면
// 원칙: 업무 로직은 서버(엔진)가 판단하고 화면은 표시·처리만 한다. 관리자 기능은 서버 인증(세션) 후에만.
'use strict';
const $ = (s, el = document) => el.querySelector(s);
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const store = { get: (k, d) => { try { return localStorage.getItem(k) ?? d; } catch { return d; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch {} } };
const sstore = { get: (k, d) => { try { return JSON.parse(sessionStorage.getItem(k)) ?? d; } catch { return d; } }, set: (k, v) => { try { sessionStorage.setItem(k, JSON.stringify(v)); } catch {} } };

const ORGS = ['편집팀', '스퀘어네트', '블루가 이북', '블루가 커넥팅북', 'AI랩'];
const CL = { ebook: '이북', digital: '전자저작물', connecting: '커넥팅북' };
const LV = { 초: '초등', 중: '중학', 고: '고등' };
const LVK = { 초등: '초', 중학: '중', 고등: '고' };
const SUBJECTS = {
  초: ['영어', '수학', '사회', '음악', '체육', '보건', '실과', '정보'],
  중: ['영어', '수학', '기술가정', '정보', '체육', '음악', '한문', '보건', '진로와 직업', '선택'],
  고: ['영어', '수학', '정보', '체육', '음악', '한문', '보건'],
};
const ALL_SUBJECTS = [...new Set(Object.values(SUBJECTS).flat())];
const TEAMS = Object.entries(SUBJECTS).flatMap(([lv, subs]) => subs.map((sub) => ({ key: `편집팀:${lv}:${sub}`, lv, sub, label: `편집팀 · ${LV[lv]} ${sub}`, short: `${LV[lv]} ${sub}` })));
const teamOf = (key) => TEAMS.find((t) => t.key === key);
const orgLabel = (o) => (teamOf(o)?.label || o || '전체');
const isTeam = (o) => !!teamOf(o);
const NAME_KINDS = new Set(['deliver', 'stage', 'review', 'finalize', 'prod', 'prod_confirm', 'size', 'cumul', 'json_add', 'json_deploy', 'unmatched']);
const S = {
  state: null, org: store.get('um_org', ''), name: store.get('um_actor', ''), open: null, panelHtml: null, detail: null, nt: null,
  pending: null, pendingMemo: null, actOrg: null, f: sstore.get('um_f', { level: '', subject: '' }), taskTab: '', expand: false,
  admin: { ok: false }, ad: null, adTab: 'status', adEdit: null, adErr: {},
};
if (!ORGS.includes(S.org) && !TEAMS.some((t) => t.key === S.org)) S.org = '';
S.orgSet = store.get('um_org_set', '') === '1';

// ───────── 공통 ─────────
async function get(url) {
  const r = await fetch(url);
  const j = await r.json().catch(() => ({}));
  if (!r.ok) { const e = new Error(j.error || r.statusText); e.status = r.status; e.admin = !!j.admin; throw e; }
  return j;
}
async function post(url, body) {
  const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ...body, actor: { org: S.actOrg || (isTeam(S.org) ? '편집팀' : S.org) || null, name: S.name } }) });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) { const e = new Error(j.error || '처리하지 못했습니다'); e.status = r.status; e.data = j; if (r.status === 401 && j.admin) S.admin.ok = false; throw e; }
  return j;
}
function toast(msg, bad) { const t = $('#toast'); t.textContent = msg; t.className = 'toast on' + (bad ? ' bad' : ''); clearTimeout(S.tt); S.tt = setTimeout(() => (t.className = 'toast'), bad ? 4500 : 3000); }
const fmtSize = (n) => (n == null ? '용량 모름' : n >= 1e6 ? (n / 1048576).toFixed(2) + ' MB' : n >= 1e3 ? (n / 1024).toFixed(1) + ' KB' : n + ' B');
const kst = (iso) => new Date(new Date(iso).getTime() + 9 * 3600e3);
const fmtDT = (iso) => { if (!iso) return ''; const d = kst(iso); return `${d.getUTCMonth() + 1}/${d.getUTCDate()} ${String(d.getUTCHours()).padStart(2, '0')}:${String(d.getUTCMinutes()).padStart(2, '0')}`; };
const fmtD = (iso) => { if (!iso) return ''; const d = kst(iso); return `${d.getUTCMonth() + 1}/${d.getUTCDate()}`; };
const tag = (org) => `<span class="og">${esc(org)}</span>`;
const slotText = (f) => (f.content === 'digital' ? S.state.slots[f.slot]?.label : CL[f.content]);
const jobRow = (id) => S.state.jobs.find((j) => j.id === id);
const odUrl = (path) => { const o = S.state.settings.oneDrive; return o && path ? `${o.site}/_layouts/15/onedrive.aspx?id=${encodeURIComponent(`${o.root}/${path}`)}` : ''; };
const odLink = (path, label = 'OneDrive 폴더 열기', cls = 'btn-sub') => { const u = odUrl(path); return u ? `<a class="${cls}" href="${esc(u)}" target="_blank" rel="noopener">${label}</a>` : ''; };
const subjUrl = (lv, sub) => `#/subject/${encodeURIComponent(lv)}/${encodeURIComponent(sub)}`;
const saveF = () => sstore.set('um_f', S.f);

async function refresh() { S.state = await get('/api/state'); }
async function checkAdmin() { try { S.admin = await get('/api/admin/session'); S.admin.ok = S.admin.admin; } catch { S.admin = { ok: false }; } }

// ───────── 업무 묶기: 교과서·조직별 대표 작업 하나, ZIP 점검은 검수·확정 안으로 ─────────
const CHECK_KINDS = new Set(['size', 'cumul']);
const MAIN_ORDER = ['deliver', 'review', 'finalize', 'prod', 'prod_confirm', 'stage', 'json_add', 'json_deploy', 'assign', 'register', 'conn_upload', 'ebook_upload', 'size', 'cumul'];
const inTeam = (j, tm) => j && j.level === tm.lv && j.subject === tm.sub;
// 범위: org(조직 또는 편집팀 과목) + scope(학교급·과목)
function tasksFor(org, scope) {
  const tm = teamOf(org);
  return S.state.tasks.filter((t) => {
    const j = t.jobId && jobRow(t.jobId);
    if (scope && !inTeam(j, scope)) return false;
    if (!org) return true;
    if (!tm) return t.orgs.includes(org);
    return t.orgs.includes('편집팀') && inTeam(j, tm);
  });
}
function groupJobs(list) {
  const g = new Map();
  for (const t of list) { const k = `${t.jobId || t.id}|${t.orgs[0]}`; if (!g.has(k)) g.set(k, []); g.get(k).push(t); }
  return [...g.values()].map((ts) => {
    const sorted = [...ts].sort((x, y) => MAIN_ORDER.indexOf(x.kind) - MAIN_ORDER.indexOf(y.kind));
    const main = sorted[0];
    const checks = sorted.slice(1).filter((t) => CHECK_KINDS.has(t.kind));
    const others = sorted.slice(1).filter((t) => !CHECK_KINDS.has(t.kind));
    return { main, checks, others, issue: ts.some((t) => isIssue(t) || isRework(t)) };
  }).sort((a, b) => Number(b.issue) - Number(a.issue) || Number(!!b.main.overdue) - Number(!!a.main.overdue) || Number(!!a.main.wait) - Number(!!b.main.wait));
}
// 최종 확정: ZIP 점검(누적·용량)은 '남은 확인'일 뿐 오류가 아님 → 그 외 조건만 오류로 표시
const ZIP_LABELS = ['누적 수정 반영 확인', '업데이트 파일 용량 감소 확인'];
const finalBlockers = (t) => (t.kind === 'finalize' && t.reason ? t.reason.replace(/^확정 불가: /, '').split(', ').filter((x) => !ZIP_LABELS.includes(x)) : []);
const isIssue = (t) => (t.kind === 'finalize' ? finalBlockers(t).length > 0 : !!t.issue);
const isRework = (t) => /수정 요청|다시 수정/.test(t.reason || '');
// 문제 한 줄: 검수 수정 요청이면 '누가·언제 남긴 기록'을 줄 끝에 작은 회색으로(줄을 늘리지 않음)
const exHtml = (x) => (typeof x === 'string' ? esc(x) : `${esc(x.text)} <small class="rq">· ${esc(x.meta)}</small>`);
// 업무 한 건의 문제(빨강)와 참고 정보(회색)를 나눔
function exParts(t, checks = []) {
  const ex = [], sub = [];
  if (t.kind === 'finalize') { const b = finalBlockers(t); if (b.length) ex.push('확정 불가: ' + b.join(', ')); }
  else if (t.req) ex.push({ meta: `${t.req.by || ''} ${fmtD(t.req.at)} 검수 요청`.trim(), text: t.reason.replace(/^수정 요청: /, '') });
  else if (t.reason) (t.issue || isRework(t) ? ex : sub).push(t.reason);
  for (const c of checks) {
    if (c.kind === 'size') ex.push(c.reason);
    if (c.kind === 'cumul' && t.kind === 'finalize') sub.push('이전 수정 내용이 들어갔는지 확인 필요');
  }
  return { ex, sub };
}
function actionOf(t) {
  if (t.wait) return t.path ? odLink(t.path) : '';
  // 펼친 상태면 '닫기'(실제 처리는 펼친 칸 안의 버튼 하나만)
  if (S.open === t.id) return `<button class="btn-ghost" data-task="${esc(t.id)}">닫기</button>`;
  return `<button class="btn-act ${t.blocked && isIssue(t) ? 'off' : ''}" data-task="${esc(t.id)}">${esc(t.button)}</button>`;
}
// 업무 한 줄: 교과서 · [문제(빨강) → 할 일 · 참고(회색)] · 현재 담당 · 버튼
// 간단한 한 건: 할 일(+문제) · 담당 · [버튼]. 처리는 모두 오른쪽 버튼 하나(바로 끝나는 일은 누르면 처리, 입력이 필요한 일은 펼침)
// 파일 올리기는 자동 감지라 버튼 자리에 '파일 기다리는 중'
function simpleRow(t, checks, o = {}) {
  const { ex } = exParts(t, checks);
  const tb = o.noTb ? '' : `<div class="c-tb">${t.jobId ? `<a href="#/job/${t.jobId}">${esc(t.textbook)}</a>` : esc(t.textbook)}</div>`;
  const mine = !S.org || isMine(t.orgs[0]);
  const act = t.wait || !mine ? '' : actionOf(t);
  return `<div class="row sr ${o.noTb ? '' : 'stb'} ${t.wait || !mine ? 'wt' : ''} ${ex.length ? 'issue' : ''} ${S.open === t.id ? 'open' : ''}">
    ${tb}
    <div class="c-do">${ex.length ? `<div class="c-pb">${ex.map(exHtml).join('<br>')}</div>` : ''}<b class="${ex.length ? 'arr' : ''}">${esc(t.label)}</b></div>
    <div class="c-who">${tag(t.orgs[0])}${t.assignee ? `<span class="nm">${esc(t.assignee)}</span>` : ''}</div>
    <div class="c-act">${t.wait ? (window.__TEST__ && t.content ? `<button class="btn-sub" data-testup="${esc(t.jobId)}|${esc(t.content)}">파일 올림</button>` : '<span class="wtx">파일 기다리는 중</span>') : act}</div></div>
    ${S.open === t.id ? `<div class="panel" id="panel">${S.panelHtml || '…'}</div>` : ''}`;
}
function row(t, checks, o = {}) {
  if (o.simple) return simpleRow(t, checks, o);
  const j = t.jobId && jobRow(t.jobId);
  const tb = o.noTb ? '' : `<div class="c-tb">${t.jobId ? `<a href="#/job/${t.jobId}">${esc(t.textbook)}</a>` : esc(t.textbook)}${j && o.showSubj ? `<small>${esc(LV[j.level])} ${esc(j.subject)}</small>` : ''}</div>`;
  const who = `${tag(t.orgs[0])}${t.assignee ? `<span class="nm">${esc(t.assignee)}</span>` : ''}`;
  return `<div class="row ${o.noTb ? 'nt' : ''} ${t.wait || (S.org && !isMine(t.orgs[0])) ? 'wt' : ''} ${isIssue(t) || isRework(t) || checks.some((c) => c.issue && c.kind !== 'cumul') ? 'issue' : ''} ${S.open === t.id ? 'open' : ''}">
    ${tb}${doCell(t, checks)}
    <div class="c-who">${who}</div>
    <div class="c-act">${actionOf(t)}</div></div>
    ${S.open === t.id ? `<div class="panel" id="panel">${S.panelHtml || '…'}</div>` : ''}`;
}
function doCell(t, checks) {
  const { ex, sub } = exParts(t, checks);
  const info = [t.target?.label ? t.target.label + (t.target.at ? ' · ' + fmtDT(t.target.at) : '') : '', ...sub].filter(Boolean);
  return `<div class="c-do">${ex.length ? `<div class="c-pb">${ex.map(exHtml).join('<br>')}</div>` : ''}<b class="${ex.length ? 'arr' : ''}">${esc(t.label)}</b>${info.length ? `<div class="c-in">${info.map(esc).join(' · ')}</div>` : ''}</div>`;
}
const taskList = (gs, o = {}) => gs.map((g) => row(g.main, g.checks, o) + g.others.map((t) => row(t, [], o)).join('')).join('');
const findTask = (id) => [...(S.state?.tasks || []), ...(S.detail?.tasks || [])].find((t) => t.id === id);

// ───────── 상단 ─────────
function drawTop(h) {
  const sel = $('#orgSel');
  if (!sel.dataset.built) {
    sel.innerHTML = `<option value="">전체</option><option>편집팀</option>${['초', '중', '고'].map((lv) => `<optgroup label="편집팀 · ${LV[lv]}">${TEAMS.filter((t) => t.lv === lv).map((t) => `<option value="${esc(t.key)}">${esc(t.short)}</option>`).join('')}</optgroup>`).join('')}${ORGS.filter((o) => o !== '편집팀').map((o) => `<option>${esc(o)}</option>`).join('')}`;
    sel.dataset.built = '1';
  }
  sel.value = S.org;
  $('#me').textContent = S.name ? S.name.slice(-2) : '이름';
  const g = $('#gear');
  g.classList.toggle('on', h.startsWith('/admin'));
  g.classList.toggle('adm', !!S.admin.ok);
  g.title = S.admin.ok ? '관리자 모드' : '관리자';
  $('#gearTxt').textContent = S.admin.ok ? '관리자 모드' : '관리';
  if (window.__TEST__ && !$('#testReset')) g.insertAdjacentHTML('beforebegin', '<button class="btn-sub" id="testReset" data-testreset="1">테스트 처음 상태로</button>');
  // 업체(스퀘어네트·블루가)를 고르면 관리 버튼 숨김(관리자 모드 중이면 표시)
  g.hidden = !S.admin.ok && ['스퀘어네트', '블루가 이북', '블루가 커넥팅북'].includes(S.org);
}

// ───────── 라우팅 ─────────
const pathOf = () => decodeURIComponent(location.hash.slice(1) || '/');
async function route() {
  const h = pathOf();
  S.open = null; S.expand = false;
  if (S.flash && h !== '/job/' + S.flash.jobId) S.flash = null;
  if (h === '/done') { location.hash = '#/admin/done'; return; }
  if (h === '/tasks' || h === '/all') { location.hash = '#/'; return; }
  try {
    await Promise.all([refresh(), checkAdmin()]);
    drawTop(h);
    if (h.startsWith('/job/')) await renderJob(h.slice(5));
    else if (h.startsWith('/subject/')) renderSubjectRoute(h);
    else if (h === '/new') { location.hash = '#/'; return; }
    else if (h.startsWith('/book/')) renderBookRoute(h.slice(6));
    else if (h.startsWith('/admin')) await renderAdmin(h);
    else renderHome();
  } catch (e) { $('#app').innerHTML = `<div class="sec">불러오지 못했습니다: ${esc(e.message)}</div>`; }
  $('#app').scrollTop = 0;
}
async function rerender() {
  await refresh(); const h = pathOf(); drawTop(h);
  if (h.startsWith('/job/')) await renderJob(h.slice(5), true);
  else if (h.startsWith('/admin')) await renderAdmin(h, true);
  else if (h !== '/new' && !h.startsWith('/book/')) redraw();
}
function redraw() {
  const h = pathOf();
  if (h.startsWith('/job/')) drawJob(); else if (h.startsWith('/subject/')) renderSubjectRoute(h); else if (h.startsWith('/admin')) drawAdmin(); else if (h === '/') renderHome();
}

// ───────── 작업 처리 ─────────
async function onTask(id) {
  const t = findTask(id);
  if (!t) return;
  if (S.open === id) { S.open = null; return redraw(); }
  S.actOrg = t.orgs[0]; S.lastLabel = t.label;
  if (NAME_KINDS.has(t.kind) && !S.name) { S.pending = id; return askName(t.orgs[0]); }
  const direct = { deliver: { type: 'deliver' }, stage: { type: 'stage', content: t.content }, prod: { type: 'prod' }, prod_confirm: { type: 'prodConfirm' }, json_deploy: { type: 'jsonDeploy' } }[t.kind];
  if (direct) {
    const r = await doAct({ ...direct, jobId: t.jobId, expect: t.target?.expect });
    const undo = { deliver: { what: 'deliver' }, stage: { what: 'stage', content: t.content }, prod: { what: 'prod' } }[t.kind];
    if (r && undo && !(t.kind === 'stage' && pathOf() === '/job/' + t.jobId)) offerUndo(r.message, { type: 'undo', jobId: t.jobId, ...undo }, t.orgs[0]);
    return;
  }
  S.open = id; S.panelHtml = null; redraw();
  const d = t.jobId ? await get('/api/job/' + t.jobId) : null;
  S.panelHtml = panelFor(t, d); redraw();
  const f = $('#panel input:not([type=radio]):not([type=checkbox]), #panel textarea'); if (f && t.kind !== 'review') f.focus();
}
const doAct = (action) => doPost('/api/act', { action });
// 방금 처리한 완료를 바로 되돌릴 수 있게(10초)
function offerUndo(msg, action, org) {
  S.undo = { action, org };
  const t = $('#toast'); t.innerHTML = `${esc(msg)} <button class="undo" data-undo="1">되돌리기</button>`; t.className = 'toast on act';
  clearTimeout(S.tt); S.tt = setTimeout(() => { t.className = 'toast'; S.undo = null; }, 10000);
}
async function doPost(url, body) {
  try {
    const r = await post(url, body); S.open = null;
    const inlineStage = body.action?.type === 'stage' && pathOf() === '/job/' + r.jobId;
    if (!inlineStage) toast(r.message || '처리되었습니다');
    // 작업 화면에서 처리했으면 '방금 처리한 작업 · 다음 담당'을 업무 칸 위에 표시
    const lab = S.lastLabel; S.lastLabel = null;
    if (inlineStage) S.flash = null;
    else if (lab && r.jobId && pathOf() === '/job/' + r.jobId) S.flash = { jobId: r.jobId, label: lab, next: (r.message.match(/다음: (.+)$/) || [])[1] || (/작업 완료/.test(r.message) ? '작업 완료' : '') };
    await rerender(); return r;
  }
  catch (e) { toast(e.message, true); if (e.status === 401 && e.data?.admin && pathOf().startsWith('/admin')) drawAdmin(); }
}
// 조직을 처음 고를 때 처리자 이름도 함께 받음(처리 버튼 누르는 순간 묻지 않게)
function askNameOnPick() { if (S.org && !S.name) askName(isTeam(S.org) ? '편집팀' : S.org); }
function askName(org) { $('#dim').hidden = false; $('#nameInp').value = S.name; $('#orgInp').value = org || (isTeam(S.org) ? '편집팀' : S.org) || ''; $('#nameInp').focus(); }

// ───────── 처리 화면(행 아래 펼침) ─────────
// 파일 칸: 파일 바로가기와 같은 형식(종류 + 업로드 날짜, 받기 링크 아님)
const fileChip = (f) => `<span class="fl2" title="${esc(f.path || f.name)} · ${fmtSize(f.size)}"><span>${esc(slotText(f))}</span><small>${fmtDT(f.registeredAt)}</small></span>`;
// 검수 칸 단계 제목
const rstep = (n, title, extra = '') => `<div class="rstep"><i>${n}</i><b>${title}</b>${extra}</div>`;
function panelFor(t, d) {
  const cur = (c) => d?.current?.[c] || [];
  switch (t.kind) {
    // 검수: ① 파일 확인 → ② 이전 수정 내용 체크(있을 때) → ③ 결과 선택 → 저장
    case 'review': {
      const zc = zipChecks(d, false, true);
      let n = 0;
      const files = t.reviewContents.map((c) => `<div class="rfl"><span class="rfc">${CL[c]}</span>${c === 'ebook' ? `<span class="fl2"><span>이북 파일</span><small>수정본 ${d.job.ebookRev || ''}</small></span>` : cur(c).map(fileChip).join('')}</div>`).join('');
      return `<form data-form="review" class="rvf">
      <div class="rsec">${rstep(++n, '파일 확인')}${files}</div>
      ${zc ? `<div class="rsec">${rstep(++n, '이전 수정 내용 확인')}${zc}</div>` : ''}
      <div class="rsec">${rstep(++n, '검수 결과 선택')}
      ${t.reviewContents.map((c) => `<div class="rv"><span class="rfc">${CL[c]}</span>
        <div class="seg2 lg"><label><input type="radio" name="r_${c}" value="ok"><span>이상 없음</span></label><label><input type="radio" name="r_${c}" value="fix"><span>수정 필요</span></label></div>
        <div class="fixbox" data-fix="${c}" hidden><textarea class="inp ta" name="n_${c}" rows="2" placeholder="무엇을 고쳐야 하는지 (예: 3단원 학습창 링크 연결 오류 p.52)"></textarea><input class="inp" name="ref_${c}" placeholder="참고 자료 링크 (선택)"></div></div>`).join('')}</div>
      <div class="foot"><button class="btn-primary">검수 저장</button></div></form>`;
    }
    case 'size': { const s = d.size; return `<form data-form="size" data-file="${s.file.id}">${sizeBox(s, d.job)}
      <input class="inp" name="reason" placeholder="확인 결과 (예: 미사용 이미지 정리, 기존 수정 사항 유지 확인)">
      <div class="foot"><button class="btn-primary">확인 완료</button></div></form>`; }
    case 'cumul': { const all = [...d.cumulItems.inherited, ...d.cumulItems.added];
      return `<form data-form="cumul" data-file="${d.cumul.file.id}">
      <div class="checks">${all.length ? all.map((x, i) => `<label><input type="checkbox" name="c${i}"><span class="ver">${esc(x.version)}</span>${esc(x.text)}</label>`).join('') : '<div class="mute">수정 항목 없음</div>'}</div>
      <div class="inline"><input class="inp" name="newItem" placeholder="누락된 수정 사항 추가"><button class="btn-ghost" type="button" data-additem="${d.job.id}">추가</button></div>
      <div class="foot"><button class="btn-primary" ${all.length ? 'disabled' : ''} data-allneeded>반영 확인</button></div></form>`; }
    case 'json_add': return `<form data-form="json_add">
      <div class="kv"><span>식별번호</span><b>${esc(d.tb.code)}</b><span>업데이트 버전</span><b>${esc(d.job.version)}</b></div>
      <input class="inp" name="zipUrl" placeholder="업데이트 파일 URL">
      <div class="foot"><button class="btn-primary">항목 추가</button></div></form>`;
    case 'finalize': {
      const other = d.gate.items.filter((i) => !i.ok && !['size', 'cumul'].includes(i.key));
      return `<form data-form="finalize">${other.length ? gateHtml(other) : ''}${zipChecks(d, true)}<div class="foot"><button class="btn-primary" ${other.length ? 'disabled' : ''}>최종 확정</button></div></form>`;
    }
    case 'assign': return `<form data-form="assign"><input class="inp" name="name" placeholder="편집팀 담당자"><div class="foot"><button class="btn-primary">지정</button></div></form>`;
  }
  return '';
}
const sizeBox = (s, job) => `<div class="cmp"><div><span>${esc(s.prev.version)}</span><b>${fmtSize(s.prev.zipSize)}</b></div><div class="arrow">→</div><div><span>${esc(job.version)}</span><b>${fmtSize(s.file.size)}</b></div><div class="down">−${s.pct}%</div></div>`;
const gateHtml = (items) => `<ul class="gate">${items.map((i) => `<li><span class="mk">!</span><span>${esc(i.label)}${i.fix ? `<em>${esc(i.fix)}</em>` : ''}</span></li>`).join('')}</ul>`;
// 검수·확정 화면 안의 ZIP 점검(용량 감소 확인 · 누적 수정 반영). 확정 시에는 필수
function zipChecks(d, required, bare = false) {
  if (!d || d.cumul.state === 'na') return '';
  const s = d.size, c = d.cumul;
  const done = (txt, by) => `<div class="ckd">✓ ${txt}${by ? ` <span class="w">${esc(by.by?.name || '')} ${fmtDT(by.at)}</span>` : ''}</div>`;
  let h = '';
  if (s.state === 'decrease') h += `<div class="ck"><div class="ckh">업데이트 파일 용량이 줄어든 이유 적기</div>${sizeBox(s, d.job)}<input class="inp" name="sizeReason" placeholder="줄어든 이유 (예: 안 쓰는 이미지 정리)"></div>`;
  else if (s.state === 'acked') h += done(`업데이트 파일 용량이 줄어든 이유 확인함 · ${esc(s.ack.reason)}`, s.ack);
  else if (s.state === 'unknown') h += '<div class="cknote">업데이트 파일 용량 읽는 중 · 다 읽으면 이전 버전과 비교</div>';
  if (c.state === 'pending') {
    const all = [...d.cumulItems.inherited, ...d.cumulItems.added];
    h += `<div class="ck"><div class="ckh">업데이트 파일에 들어갔는지 하나씩 체크 <span class="ckcnt">0/${all.length}</span></div><div class="checks">${all.map((x, i) => `<label><input type="checkbox" name="cu${i}"><span class="ver">${esc(x.version)}</span>${esc(x.text)}</label>`).join('') || '<div class="mute">수정 항목 없음</div>'}</div></div>`;
  } else if (c.state === 'done') h += done(`이전 수정 내용 ${c.check.count ?? ''}건이 업데이트 파일에 들어간 것 확인함`, c.check);
  if (!h) return '';
  return `<div class="cks" data-size="${s.state === 'decrease' ? s.file.id : ''}" data-cumul="${c.state === 'pending' ? c.file.id : ''}">${bare ? '' : '<div class="ckt">확정 전 확인</div>'}${h}</div>`;
}
async function runZipChecks(f, t, required) {
  const box = f.querySelector('.cks');
  if (!box) return true;
  const reason = (f.querySelector('[name=sizeReason]')?.value || '').trim();
  const cbs = [...f.querySelectorAll('.cks .checks input')];
  const allChecked = cbs.every((x) => x.checked);
  if (required && box.dataset.size && !reason) { toast('업데이트 파일 용량이 줄어든 이유를 적어 주세요', true); return false; }
  if (required && box.dataset.cumul && !allChecked) { toast('이전 수정 내용을 모두 체크해 주세요', true); return false; }
  try {
    if (box.dataset.size && reason) await post('/api/act', { action: { type: 'sizeAck', jobId: t.jobId, fileId: box.dataset.size, reason } });
    if (box.dataset.cumul && allChecked) await post('/api/act', { action: { type: 'cumulative', jobId: t.jobId, fileId: box.dataset.cumul } });
  } catch (e) { toast(e.message, true); return false; }
  return true;
}

// ───────── 흐름표: 교과서 × 결과물의 현재 단계 ─────────
const ORG_SHORT = { 편집팀: '편집', 스퀘어네트: '스퀘어', '블루가 이북': '블루가', '블루가 커넥팅북': '블루가', AI랩: 'AI랩' };
const STATE_WORD = { c: '진행', w: '대기', x: '수정 필요', k: '확인 필요' };
const STATE_RANK = { x: 0, k: 1, c: 2, w: 3 };
const colOf = (label) => (/json/i.test(label) ? 'json' : /테스트 서버/.test(label) ? 'test' : /검수/.test(label) ? 'review' : 'make');
function issueOn(j, c) { return S.state.tasks.some((t) => t.jobId === j.id && (t.content === c || (t.reviewContents || []).includes(c)) && (isIssue(t) || isRework(t))); }
// 결과물별 현재 단계: col(칸)·org·label(작업명)·state(c 진행 / w 대기 / x 수정 필요 / k 확인 필요)
function flowPos(j, c) {
  if (!j.targetObj[c]) return null;
  const eb = j.flow.lanes.find((l) => l.content === 'ebook');
  const status = j.contents[c]?.status;
  const st0 = status === '수정 필요' ? 'x' : issueOn(j, c) ? 'k' : 'c';
  if (c === 'ebook') {
    if (!eb.steps[0].done) return { col: 'ebook', org: '블루가 이북', label: j.rounds.ebook > 1 ? '이북 재수정본 업로드' : '이북 수정본 업로드', state: j.rounds.ebook > 1 ? 'x' : 'c' };
    if (!eb.steps[1].done) { const rv = S.state.tasks.some((t) => t.jobId === j.id && t.kind === 'review' && t.reviewContents.includes('ebook')); return { col: 'review', org: '편집팀', label: rv ? '이북·전자저작물 함께 검수' : '전자저작물 반영 후 함께 검수', state: rv ? 'c' : 'w' }; }
    return finPos(j, st0);
  }
  if (j.targetObj.ebook && !eb.steps[0].done) return { col: 'ebook', org: '블루가 이북', label: '이북 수정본 대기', state: 'w' };
  const lane = j.flow.lanes.find((l) => l.content === c);
  const i = lane.steps.findIndex((x) => !x.done);
  if (i >= 0) {
    const s = lane.steps[i], col = colOf(s.label);
    // 업체 제작·블루가 수정 중(파일 미등록)은 대기 — 오류 아님
    const waiting = col === 'make' && /제작|수정본 업로드/.test(s.label) && st0 === 'c';
    return { col, org: s.org, label: `${CL[c]} ${s.label}`, state: waiting ? 'w' : st0 };
  }
  return finPos(j, st0);
}
function finPos(j, st0) {
  const fi = j.flow.fin.findIndex((x) => !x.done);
  const fs = j.flow.fin[fi];
  const othersDone = j.flow.lanes.every((l) => l.steps.every((x) => x.done));
  return { col: fi <= 0 ? 'final' : 'prod', org: fs.org, label: fs.label, state: othersDone ? (st0 === 'x' ? 'k' : st0) : 'w' };
}
// 흐름 칸 글자 = '지금 처리할 작업'의 할 일 이름(행에 이미 있는 결과물 이름은 뺌)
const FIN_KIND = { final: ['finalize'], prod: ['prod', 'prod_confirm'] };
function cellLabel(j, c, pos) {
  const ts = S.state.tasks.filter((t) => t.jobId === j.id && t.org === pos.org);
  const t = FIN_KIND[pos.col] ? ts.find((x) => FIN_KIND[pos.col].includes(x.kind))
    : ts.find((x) => !['size', 'size_unknown', 'meta', 'assign', 'cumul', 'finalize', 'prod', 'prod_confirm'].includes(x.kind) && (x.content === c || (x.reviewContents || []).includes(c)));
  const lb = t?.label || pos.label;
  return lb.startsWith(CL[c] + ' ') ? lb.slice(CL[c].length + 1) : lb;
}
const hasJsonStep = (j) => j.flow.lanes.some((l) => l.steps.some((x) => /json/i.test(x.label)));
const isMine = (org) => !S.org || org === S.org || (isTeam(S.org) && org === '편집팀');
function rowRank(j) { const cs = ['ebook', 'digital', 'connecting'].filter((c) => j.targetObj[c]); return Math.min(...cs.map((c) => STATE_RANK[flowPos(j, c).state] ?? 9)); }
function flowTable(lv, sub, jobs, o = {}) {
  const anyJson = jobs.some(hasJsonStep);
  const cols = [['ebook', '이북'], ['make', '제작'], ['test', '테스트 서버'], ...(anyJson ? [['json', 'JSON 반영']] : []), ['review', '검수'], ['final', '확정'], ['prod', '운영']];
  const row = (j, c, first, span) => {
    const pos = flowPos(j, c);
    const k = cols.findIndex(([key]) => key === pos.col);
    const cells = cols.map(([key], i) => {
      if (key === 'ebook' && !j.targetObj.ebook) return '<td class="na">—</td>';
      if (c === 'ebook' && ['make', 'test', 'json'].includes(key)) return '<td class="na">—</td>';
      if (key === 'json' && (c !== 'digital' || !hasJsonStep(j))) return '<td class="na">—</td>';
      if (i < k) return `<td class="d">${key === 'ebook' && j.ebookRev > 1 ? `✓<small>수정본 ${j.ebookRev}</small>` : '✓'}</td>`;
      if (i === k) {
        const round = c !== 'ebook' && j.rounds[c] > 1 && ['make', 'test', 'review'].includes(pos.col) ? ` · ${j.rounds[c]}회차` : '';
        // 넓은 표(과목별·작업 화면): 조직 + 할 일 이름 / 좁은 홈 표: 조직 약칭 + 상태
        const lb = cellLabel(j, c, pos), wide = !!o.noTitle;
        return `<td class="p ${pos.state} ${S.org && !isMine(pos.org) ? 'o' : ''}" title="${esc(lb)} · ${esc(pos.org)}${esc(round)}"><a href="#/job/${j.id}"><b>${esc(wide ? pos.org : ORG_SHORT[pos.org] || pos.org)}</b><span>${esc(wide && pos.state === 'c' ? lb : STATE_WORD[pos.state])}</span></a></td>`;
      }
      return '<td></td>';
    }).join('');
    return `<tr class="${first ? 'g0' : ''}">${first && !o.noBook ? `<th rowspan="${span}"><a href="#/job/${j.id}">${esc(j.title)}</a></th>` : ''}<td class="fc">${CL[c]}</td>${cells}</tr>`;
  };
  const sorted = o.sort ? [...jobs].sort((a, b) => rowRank(a) - rowRank(b)) : jobs;
  const body = sorted.map((j) => { const cs = ['ebook', 'digital', 'connecting'].filter((c) => j.targetObj[c]); return cs.map((c, i) => row(j, c, i === 0, cs.length)).join(''); }).join('');
  const title = o.noTitle ? '' : `<div class="fth"><a href="${subjUrl(lv, sub)}">${esc(LV[lv])} ${esc(sub)}</a><span class="n">${jobs.length}</span></div>`;
  return `<div class="ft ${o.noBook ? 'nb' : ''}">${title}<table><thead><tr>${o.noBook ? '' : '<th>교과서</th>'}<th></th>${cols.map(([, l]) => `<th>${l}</th>`).join('')}</tr></thead><tbody>${body}</tbody></table></div>`;
}
const flowFilter = (j) => (!S.f.level || LV[j.level] === S.f.level) && (!S.f.subject || j.subject === S.f.subject);
const levelSubjectBar = () => {
  const opts = (name, label, vals) => `<select class="inp sm" data-f="${name}"><option value="">${label}</option>${vals.map((v) => `<option ${S.f[name] === v ? 'selected' : ''}>${esc(v)}</option>`).join('')}</select>`;
  return `<div class="filters">${opts('level', '학교급 전체', ['초등', '중학', '고등'])}${opts('subject', '과목 전체', S.f.level ? SUBJECTS[LVK[S.f.level]] : ALL_SUBJECTS)}</div>`;
};

// ───────── 홈 ─────────
// 전체: 우선 처리(조직별 칸) · 단계표 · 이번 주 목표
// 조직 선택: 내 할 일(문제 포함) 맨 위 · 단계표는 내 차례 교과서만(전체 보기 가능) · 이번 주 목표
function renderHome() {
  if (!S.orgSet) return renderPick();
  const tm = teamOf(S.org);
  if (S.org) return renderOrgHome(tm);
  let active = S.state.jobs.filter((j) => (tm ? inTeam(j, tm) : flowFilter(j)));
  const myJobs = new Set(tasksFor(S.org).map((t) => t.jobId).filter(Boolean));
  const onlyMine = S.org && !tm && !S.ftAll;
  if (onlyMine) active = active.filter((j) => myJobs.has(j.id));
  const groups = tm ? [[tm, active]] : TEAMS.map((t) => [t, active.filter((j) => inTeam(j, t))]).filter(([, js]) => js.length);
  const ft = groups.length && active.length ? `<div class="fts">${groups.map(([t, js]) => flowTable(t.lv, t.sub, js)).join('')}</div>` : `<div class="none0">${onlyMine ? '내 차례인 교과서 없음' : '진행 중인 교과서 없음'}</div>`;
  const top = goalPanel() + priorityBox();
  const allBtn = S.org && !tm ? `<button class="btn-sub" data-ftall="1">${S.ftAll ? '내 차례만 보기' : '전체 교과서 보기'}</button>` : '';
  const flow = `<section class="sec zone"><div class="sech"><h2><i class="zi">≡</i>교과서별 진행현황${onlyMine ? ' <span class="sub">· 내 차례</span>' : ''}</h2>${tm ? '' : levelSubjectBar()}${allBtn}</div>${ft}</section>`;
  $('#app').innerHTML = `${top}${flow}`;
}
// ───────── 편집팀 과목 메인: 교과서 한 권 = 카드 한 장(진행 단계 · 문제 · 할 일 · 버튼) ─────────
const STEP_COLS = [['ebook', '이북'], ['make', '제작'], ['test', '테스트 서버'], ['json', 'JSON 반영'], ['review', '검수'], ['final', '확정'], ['prod', '운영']];
function stepLine(j, c) {
  const pos = flowPos(j, c); if (!pos) return '';
  const cols = STEP_COLS.filter(([k]) => (k !== 'ebook' || j.targetObj.ebook) && !(c === 'ebook' && ['make', 'test', 'json'].includes(k)) && (k !== 'json' || (c === 'digital' && hasJsonStep(j))));
  const k = cols.findIndex(([key]) => key === pos.col);
  const chips = cols.map(([, l], i) => i < k ? `<span class="st d">✓ ${l}</span>` : i === k ? `<span class="st cur ${pos.state}">${l} · ${esc(ORG_SHORT[pos.org] || pos.org)}${pos.state === 'c' ? '' : ' ' + STATE_WORD[pos.state]}</span>` : `<span class="st">${l}</span>`);
  return `<div class="bks"><span class="stc">${CL[c]}</span>${chips.join('<i>›</i>')}</div>`;
}
function bookCard(j) {
  const ts = S.state.tasks.filter((t) => t.jobId === j.id && !['meta', 'size_unknown', 'unmatched'].includes(t.kind));
  const gs = groupJobs(ts);
  const mine = gs.filter((g) => isMine(g.main.orgs[0])), others = gs.filter((g) => !isMine(g.main.orgs[0]));
  const issue = gs.some((g) => g.issue);
  const steps = ['ebook', 'digital', 'connecting'].filter((c) => j.targetObj[c]).map((c) => stepLine(j, c)).join('');
  const oth = others.map((g) => `<div class="bko">${esc(g.main.orgs[0])} 차례 · ${esc(g.main.label)}${g.main.wait ? ' · 파일 기다리는 중' : ''}</div>`).join('');
  return `<div class="bk ${issue ? 'iss' : ''}"><a class="bkh" href="#/job/${j.id}"><b>${esc(j.title)}</b><span class="sub">${esc(['ebook', 'digital', 'connecting'].filter((c) => j.targetObj[c]).map((c) => CL[c]).join(' · '))}</span>${goalBadge(j.id)}</a>
    ${steps}
    ${mine.length ? `<div class="clist">${taskList(mine, { noTb: true, simple: true })}</div>` : ''}${oth}</div>`;
}
// 조직을 고른 메인(편집팀 과목·편집팀 전체·업체·AI랩 공통): 교과서 카드 2열
// 편집팀 과목은 그 과목 교과서 전부, 그 밖의 조직은 내 차례인 교과서만(전체 교과서 보기로 전부)
function renderOrgHome(tm) {
  const myJobs = new Set(tasksFor(S.org).map((t) => t.jobId).filter(Boolean));
  const jobs = S.state.jobs.filter((j) => (tm ? inTeam(j, tm) : S.ftAll || myJobs.has(j.id)));
  const iss = (j) => S.state.tasks.some((t) => t.jobId === j.id && (isIssue(t) || isRework(t)));
  const sorted = [...jobs].sort((a, b) => Number(myJobs.has(b.id)) - Number(myJobs.has(a.id)) || Number(iss(b)) - Number(iss(a)));
  const mine = groupJobs(tasksFor(S.org));
  const sys = S.org === 'AI랩' && S.state.sysCount ? S.state.sysCount : 0;
  const nIssue = mine.filter((g) => g.issue).length + (sys ? 1 : 0);
  const allBtn = tm ? '' : `<button class="btn-sub" data-ftall="1">${S.ftAll ? '내 차례만 보기' : '전체 교과서 보기'}</button>`;
  // AI랩: 파일 연동 오류는 교과서가 아니라 시스템 관리 카드 한 장으로
  const sysCard = sys ? `<div class="bk iss"><a class="bkh" href="#/admin/errors"><b>시스템 관리</b><span class="sub">파일 연동</span></a>
    <div class="clist"><div class="row sr issue"><div class="c-do"><div class="c-pb">파일 연동 오류 ${sys}건</div><b class="arr">시스템 관리에서 확인</b></div><div class="c-who">${tag('AI랩')}</div><div class="c-act"><a class="btn-act" href="#/admin/errors">열기</a></div></div></div></div>` : '';
  const n = mine.length + (sys ? 1 : 0);
  $('#app').innerHTML = `${goalPanel(tm)}<section class="sec zone"><div class="sech"><h2><i class="zi">✓</i>${esc(orgLabel(S.org))} <span class="n">할 일 ${n}</span></h2>${nIssue ? `<span class="exn">확인 필요 ${nIssue}</span>` : ''}${allBtn}</div>
    ${sorted.length || sysCard ? `<div class="bkc">${sysCard}${sorted.map(bookCard).join('')}</div>` : `<div class="none0">${tm || S.ftAll ? '진행 중인 교과서 없음' : '지금 할 일 없음'}</div>`}</section>`;
}
function renderPick() {
  const btn = (o, label) => { const n = groupJobs(tasksFor(o)).length; return `<button class="pick-b ${n ? '' : 'z'}" data-pickorg="${esc(o)}">${esc(label)}<span>${n}건</span></button>`; };
  $('#app').innerHTML = `<div class="pick"><h1>담당 조직 선택</h1>
    <div class="pick-h">업체</div><div class="pick-g">${ORGS.filter((o) => o !== '편집팀').map((o) => btn(o, o)).join('')}${btn('', '전체')}</div>
    <div class="pick-h">편집팀</div><div class="pick-g sm">${btn('편집팀', '편집팀 전체')}${TEAMS.filter((t) => groupJobs(tasksFor(t.key)).length).map((t) => btn(t.key, t.short)).join('')}</div>
    <select class="inp sm pick-more" id="pickMore"><option value="">다른 편집팀 선택</option>${TEAMS.filter((t) => !groupJobs(tasksFor(t.key)).length).map((t) => `<option value="${esc(t.key)}">${esc(t.short)}</option>`).join('')}</select></div>`;
}
const SHOW_N = 5;
// ① 담당 업무: 오류·수정 요청 먼저, 정상 업무 함께. 전체 조직이면 조직 탭으로 구분
function secTasks(scope) {
  const base = scope ? tasksFor('', scope) : tasksFor(S.org);
  const all = groupJobs(base);
  const multi = !S.org || scope;
  const counts = Object.fromEntries(ORGS.map((o) => [o, all.filter((g) => g.main.orgs[0] === o).length]));
  const tab = multi && S.taskTab && counts[S.taskTab] != null ? S.taskTab : '';
  const gs = tab ? all.filter((g) => g.main.orgs[0] === tab) : all;
  const nIssue = gs.filter((g) => g.issue).length;
  const shown = S.expand ? gs : gs.slice(0, SHOW_N);
  const tabs = multi ? `<div class="otabs"><button class="${tab ? '' : 'on'}" data-ttab="">전체 <b>${all.length}</b></button>${ORGS.filter((o) => counts[o]).map((o) => `<button class="${tab === o ? 'on' : ''}" data-ttab="${esc(o)}">${esc(o)} <b>${counts[o]}</b></button>`).join('')}</div>` : '';
  const sys = !scope && S.state.sysCount && (!S.org || S.org === 'AI랩') ? `<a class="sysl" href="#/admin/errors">시스템 오류 ${S.state.sysCount}</a>` : '';
  const title = scope ? '담당 업무' : S.org ? `${esc(orgLabel(S.org))} 담당 업무` : '담당 업무';
  return `<section class="sec s1 zone"><div class="sech"><h2><i class="zi">✓</i>${title} <span class="n">${gs.length}</span></h2>${nIssue ? `<span class="exn">확인 필요 ${nIssue}</span>` : ''}${tabs}${sys}</div>
    <div class="list">${shown.length ? taskList(shown, { showSubj: !scope, simple: true }) : '<div class="none0">미처리 업무 없음</div>'}</div>
    ${gs.length > SHOW_N ? `<button class="more" data-expand="1">${S.expand ? '접기' : `전체 ${gs.length}건 보기`}</button>` : ''}</section>`;
}
// ───────── 우선 처리: 문제·수정 요청이 생긴 업무를 확인할 조직별로(시스템 오류는 AI랩 칸에서 관리자 화면 연결) ─────────
const PRIO_COLS = [['AI랩', ['AI랩']], ['편집팀', ['편집팀']], ['스퀘어네트', ['스퀘어네트']], ['블루가 이북', ['블루가 이북']], ['블루가 커넥팅북', ['블루가 커넥팅북']]];
function priorityBox(mineHtml = '') {
  const tm = teamOf(S.org);
  const inScope = (t) => { const j = t.jobId && jobRow(t.jobId); if (!j) return !tm; return tm ? inTeam(j, tm) : flowFilter(j); };
  const items = S.state.tasks.filter((t) => (isIssue(t) || isRework(t)) && inScope(t));
  const sys = !tm && S.state.sysCount ? S.state.sysCount : 0;
  if (!items.length && !sys) return ''; // 오류·수정 요청이 없으면 영역 자체를 숨김
  // 위계: 대상(교과서명, 크게) → 문제(빨강) → 할 일(→, 내 칸이면 파랑)
  const item = (t) => {
    const why = t.kind === 'finalize' ? '확정 불가: ' + finalBlockers(t).join(', ')
      : t.kind === 'unmatched' ? (t.reason || '').replace(/^[^·]+/, (m) => (REASON_EASY[m.trim()] || m.trim()) + ' ') : t.reason || '';
    const whyH = t.req ? `<em>${exHtml(exParts(t).ex[0])}</em>` : why ? `<em>${esc(why)}</em>` : '';
    return `<a class="pi" href="#/job/${t.jobId}"><b>${esc(t.textbook)}</b>${whyH}<strong>${esc(t.label)}</strong></a>`;
  };
  const cols = PRIO_COLS.map(([name, orgs]) => {
    const ts = items.filter((t) => orgs.includes(t.orgs[0]));
    const extra = name === 'AI랩' && sys ? `<a class="pi" href="#/admin/errors"><b>파일 연동 오류 ${sys}건</b><strong>시스템 관리에서 확인</strong></a>` : '';
    const n = ts.length + (extra ? 1 : 0);
    const me = S.org && (orgs.includes(S.org) || (name === '편집팀' && isTeam(S.org)));
    return `<div class="pc ${me ? 'mi' : ''} ${n ? '' : 'z'}"><div class="pch">${name}<span>${n || ''}</span></div>${extra}${ts.map(item).join('') || (extra ? '' : '<div class="pz">없음</div>')}</div>`;
  }).join('');
  return `<section class="sec zone prio"><div class="sech"><h2><i class="zi">!</i>우선 처리 <span class="n">${items.length + (sys ? 1 : 0)}</span></h2>${mineHtml}</div><div class="pcs">${cols}</div></section>`;
}
// ───────── 이번 주 목표: AI랩이 쓰는 목표 문장 1줄 + 교과서별 목표 단계·기한 → 목표까지 남은 단계(누가·무엇)를 모든 조직이 봄 ─────────
const GSTAGE = { test: '테스트 서버', review: '검수 완료', final: '최종 확정', prod: '운영 반영' };
const WEEKDAY = ['일', '월', '화', '수', '목', '금', '토'];
const fmtDue = (d) => { if (!d) return ''; const [y, m, dd] = d.split('-').map(Number); const w = new Date(Date.UTC(y, m - 1, dd)).getUTCDay(); return `${m}/${dd}(${WEEKDAY[w]})`; };
const todayKst = () => { const d = kst(new Date().toISOString()); return d.toISOString().slice(0, 10); };
const goalItems = (g) => (g ? g.items || (g.jobIds || []).map((jobId) => ({ jobId, stage: 'test', due: '', note: '' })) : []);
// 목표 단계 달성 여부(완료된 작업은 목록에 없으므로 달성으로 봄)
function stageDone(j, stage) {
  if (!j) return true;
  const lanes = j.flow.lanes.filter((l) => l.content !== 'ebook');
  const laneHas = (re) => lanes.every((l) => l.steps.filter((x) => re.test(x.label)).every((x) => x.done));
  if (stage === 'test') return laneHas(/테스트 서버/);
  if (stage === 'review') return laneHas(/검수/) && j.flow.lanes.every((l) => l.steps.filter((x) => /검수/.test(x.label)).every((x) => x.done));
  if (stage === 'final') return !!j.flow.fin[0]?.done;
  return !!j.flow.fin[1]?.done;
}
// 진행 단계 이름 → 할 일과 같은 사람 말
const FLOW_EASY = { '수정 이북 업로드': '수정한 이북 올리기', '전자저작물과 함께 검수': '검수하기', '수정 이북 업체 전달': '수정 이북 업체에 보내기', '업체 제작 → OneDrive 등록': '업체 결과물 OneDrive에 올리기', '테스트 서버 업로드': '테스트 서버에 올리기', '테스트 서버 반영': '테스트 서버에 올리기', 'bookUpdate.json 반영': 'bookUpdate.json 반영하기', '검수': '검수하기', '수정본 업로드': '수정본 올리기', '최종 확정': '최종 확정하기', '운영 서버 반영': '운영 서버에 반영하기', '운영 결과 확인': '운영 서버 반영 결과 확인' };
const easy = (l) => FLOW_EASY[l] || l;
// 목표 단계까지 남은 단계: [{org, label}] (결과물별 진행 순서 + 확정·운영)
function stepsToGoal(j, stage) {
  if (!j) return [];
  const out = [];
  const cut = { test: /테스트 서버/, review: /검수/ }[stage];
  for (const l of j.flow.lanes) {
    let idx = l.steps.length - 1;
    if (cut) { const k = l.steps.findIndex((x) => cut.test(x.label)); if (k < 0) continue; idx = k; }
    if (stage === 'test' && l.content === 'ebook') { const k = l.steps.findIndex((x) => /업로드/.test(x.label)); if (k < 0) continue; idx = k; }
    l.steps.slice(0, idx + 1).filter((x) => !x.done).forEach((x) => out.push({ org: x.org, label: `${CL[l.content]} ${easy(x.label)}` }));
  }
  if (stage === 'final' || stage === 'prod') j.flow.fin.slice(0, stage === 'final' ? 1 : 2).filter((x) => !x.done).forEach((x) => out.push({ org: x.org, label: easy(x.label) }));
  return out;
}
function goalInfo() {
  const st = S.state, ws = st.week.from;
  const prevWs = new Date(new Date(ws).getTime() - 7 * 864e5).toISOString();
  const g = st.goals.find((x) => x.weekStart === ws), pg = st.goals.find((x) => x.weekStart === prevWs);
  const today = todayKst();
  const row = (it) => { const j = jobRow(it.jobId); const done = stageDone(j, it.stage); return { ...it, j, done, late: !done && !!it.due && it.due < today }; };
  const rows = goalItems(g).map(row);
  const late = goalItems(pg).map(row).filter((x) => x.j && !x.done).map((x) => ({ ...x, late: true, prevWeek: pg.weekStart }));
  return { g, rows, late };
}
const isMyOrg = (org) => S.org && isMine(org);
function goalRow(x) {
  const t = x.j ? x.j.title : '완료된 작업';
  const steps = x.done ? '<span class="gdone">✓ 달성</span>' : stepsToGoal(x.j, x.stage).map((s) => `<span class="gst ${isMyOrg(s.org) ? 'gme' : ''}">${esc(s.org)} · ${esc(s.label)}</span>`).join('<i>→</i>');
  return `<div class="grw ${x.late ? 'late' : ''} ${x.done ? 'dn' : ''}"><a class="gtb" href="${x.j ? '#/job/' + x.jobId : '#/'}">${esc(t)}</a>
    <span class="gtg">→ ${GSTAGE[x.stage] || ''}${x.due ? ` · ${fmtDue(x.due)}` : ''}${x.late ? ' · 지연' : ''}${x.prevWeek ? ' · 지난주 목표' : ''}</span>
    <span class="gsts">${steps}</span>${x.note ? `<span class="gnote">${esc(x.note)}</span>` : ''}</div>`;
}
// 목표 영역(메인 맨 위). 편집팀 과목은 그 과목 교과서만
function goalPanel(tm) {
  const { g, rows, late } = goalInfo();
  const inScope = (x) => !tm || !x.j || inTeam(x.j, tm);
  const r = rows.filter(inScope), l = late.filter(inScope);
  const canEdit = S.admin.ok || S.org === 'AI랩';
  if (!g?.title && !r.length && !l.length) return canEdit ? `<section class="sec zone gpanel"><div class="sech"><h2><i class="zi">◎</i>이번 주 목표 <span class="n">${fmtD(S.state.week.from)}–${fmtD(S.state.week.to)}</span></h2><a class="btn-sub" href="#/admin/goals">목표 작성</a></div></section>` : '';
  const done = r.filter((x) => x.done).length, nLate = r.filter((x) => x.late).length + l.length;
  return `<section class="sec zone gpanel"><div class="sech"><h2><i class="zi">◎</i>이번 주 목표 <span class="n">${fmtD(S.state.week.from)}–${fmtD(S.state.week.to)}</span></h2>
    <span class="gsum"><b>${done}/${r.length}</b> 달성${nLate ? ` · <em>지연 ${nLate}</em>` : ''}</span>${canEdit ? '<a class="lnk" href="#/admin/goals">목표 수정</a>' : ''}</div>
    ${g?.title ? `<div class="gtitle">${esc(g.title)}</div>` : ''}
    <div class="grws">${[...r, ...l].map(goalRow).join('')}</div></section>`;
}
// 교과서 카드에 붙는 이번 주 목표 표시
function goalBadge(jobId) {
  const x = goalInfo().rows.find((y) => y.jobId === jobId);
  if (!x || x.done) return '';
  return `<span class="gbadge ${x.late ? 'late' : ''}">이번 주 목표 · ${GSTAGE[x.stage]}${x.due ? ` · ${fmtDue(x.due)}까지` : ''}</span>`;
}

// ───────── 과목별 진행현황: 업무 요약 → 단계표 → 교과서별 세부 ─────────
function renderSubjectRoute(h) {
  const [, , lv, sub] = h.split('/');
  if (!SUBJECTS[lv] || !SUBJECTS[lv].includes(sub)) { location.hash = '#/'; return; }
  renderSubject(lv, sub);
}
function nextOf(j) {
  const lane = j.flow.lanes.find((l) => l.content === 'digital') || j.flow.lanes.find((l) => l.content === 'connecting');
  const steps = [...lane.steps, ...j.flow.fin];
  const i = steps.findIndex((x) => !x.done);
  const n = i >= 0 ? steps[i + 1] : null;
  return n ? `${n.org} · ${n.label}` : '—';
}
function renderSubject(lv, sub) {
  const scope = { lv, sub };
  const jobs = S.state.jobs.filter((j) => inTeam(j, scope));
  const gs = groupJobs(tasksFor('', scope));
  const nIssue = gs.filter((g) => g.issue).length;
  const switcher = `<div class="filters">${`<select class="inp sm" data-subj="lv">${['초', '중', '고'].map((x) => `<option value="${x}" ${x === lv ? 'selected' : ''}>${LV[x]}</option>`).join('')}</select><select class="inp sm" data-subj="sub">${SUBJECTS[lv].map((x) => `<option ${x === sub ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>`}</div>`;
  const detailRow = (j) => {
    const parts = ['ebook', 'digital', 'connecting'].filter((c) => j.targetObj[c]).map((c) => c === 'ebook' ? `이북 수정본 ${j.ebookRev || '—'}${j.rounds.ebook > 1 ? ` (재수정 ${j.rounds.ebook - 1})` : ''}` : `${CL[c]}${c === 'digital' && j.version ? ' ' + j.version : ''}${j.rounds[c] > 1 ? ` ${j.rounds[c]}회차` : ''}`);
    // 업무 문구 반복 대신 콘텐츠 상태로 요약(재작업 회차·확정 조건·파일 문제)
    const jt = S.state.tasks.filter((t) => t.jobId === j.id);
    const checks = [...new Set([
      ...['ebook', 'digital', 'connecting'].filter((c) => j.targetObj[c] && j.contents[c]?.status === '수정 필요').map((c) => c === 'ebook' ? '이북 재수정' : `${CL[c]} 재작업${j.rounds[c] > 1 ? ` ${j.rounds[c]}회차` : ''}`),
      ...j.issues,
      ...jt.filter((t) => t.kind === 'size').map(() => '업데이트 파일 용량이 줄어든 이유 확인 필요'),
      ...jt.filter((t) => t.kind === 'finalize' && finalBlockers(t).length).map((t) => '확정 불가: ' + finalBlockers(t).join(', ')),
      ...(jt.some((t) => t.kind === 'assign') ? ['편집팀 담당자 미지정'] : []),
    ])];
    const waits = S.state.tasks.filter((t) => t.jobId === j.id && t.kind === 'review').map((t) => `${t.reviewContents.map((c) => CL[c]).join('·')} 검수 대기`);
    const fin = j.prodAt ? `운영 반영 ${fmtD(j.prodAt)}` : j.finalizedAt ? `확정 ${fmtD(j.finalizedAt)} · 운영 반영 전` : '확정 전';
    return `<a class="dr" href="#/job/${j.id}"><b>${esc(j.title)}</b><span>${esc(parts.join(' · '))}</span>
      <span>${checks.length ? checks.map((x) => `<em class="ex">${esc(x)}</em>`).join('') : ''}${waits.map((x) => `<em>${esc(x)}</em>`).join('')}${!checks.length && !waits.length ? '<em class="na">—</em>' : ''}</span>
      <span>${esc(nextOf(j))}</span><span class="${j.finalizedAt ? '' : 'sub'}">${esc(fin)}</span></a>`;
  };
  $('#app').innerHTML = `
    <div class="ph"><h1>${esc(LV[lv])} ${esc(sub)}</h1>
      <div class="sum"><span>진행 중 교과서 <b>${jobs.length}</b></span><span>미처리 업무 <b>${gs.length}</b></span><span class="${nIssue ? 'ex' : ''}">확인 필요 <b>${nIssue}</b></span></div>${switcher}</div>
    <div class="g2s wide">${secTasks(scope)}
    <section class="sec zone"><div class="sech"><h2><i class="zi">≡</i>단계 진행현황</h2></div>${jobs.length ? `<div class="fts one">${flowTable(lv, sub, jobs, { sort: true, noTitle: true })}</div>` : '<div class="none0">진행 중인 교과서 없음</div>'}</section></div>
    ${jobs.length ? `<section class="sec zone"><div class="sech"><h2><i class="zi">▤</i>교과서별 세부</h2></div><div class="dl"><div class="dh"><span>교과서</span><span>수정 대상</span><span>확인 필요 사항</span><span>다음 담당</span><span>확정·운영</span></div>${[...jobs].sort((a, b) => rowRank(a) - rowRank(b)).map(detailRow).join('')}</div></section>` : ''}`;
}

// ───────── 교과서 상세 ─────────
async function renderJob(id, keep) {
  try { S.detail = await get('/api/job/' + id); }
  catch (e) {
    if (e.status === 403) { $('#app').innerHTML = `<section class="sec login"><h2>완료된 작업</h2><div class="sub">관리자 인증 후 볼 수 있습니다</div><div class="foot left"><a class="btn-primary" href="#/admin/done">관리자 인증</a></div></section>`; return; }
    throw e;
  }
  if (!keep) { S.open = null; S.scopeEdit = null; S.infoEdit = null; }
  drawJob();
}
// 교과서 현재 적용 정보(쇄차·버전·최종수정일·편집 담당) — 같은 자리에서 수정
const INFO = [['vendor', '전자저작물 제작 업체'], ['printRun', '쇄차'], ['downloadVersion', '전자저작물 다운로드'], ['updateVersion', '전자저작물 업데이트 파일'], ['lastModified', '최종수정일'], ['editor', '편집팀 담당자']];
const vn = (v) => Number((String(v).match(/\d+/) || [0])[0]);
function infoVals(tb, editor) {
  const i = tb.info || {};
  const lastV = [...(tb.versions || [])].filter((v) => v.version).sort((a, b) => vn(a.version) - vn(b.version)).at(-1)?.version;
  return { author: i.author || '', curriculum: i.curriculum || '', vendor: i.vendor || '', printRun: i.printRun || '', downloadVersion: i.downloadVersion || '', updateVersion: i.updateVersion || lastV || '', lastModified: i.lastModified || '', editor: editor || '' };
}
function infoBar(tb, editor, canEdit = true) {
  const v = infoVals(tb, editor);
  if (S.infoEdit === tb.id) return `<form class="ibar ed" data-form="tbinfo" data-tb="${tb.id}">${[['author', '저자'], ['curriculum', '개정 시기'], ...INFO].map(([k, l]) => `<label>${l}<input class="inp" name="${k}" ${k === 'lastModified' ? 'type="date"' : ''} value="${esc(v[k])}" maxlength="50"></label>`).join('')}
    <div class="btns"><button type="button" class="btn-ghost" data-infocancel="1">취소</button><button class="btn-primary">저장</button></div>${S.infoErr ? `<div class="ferr">${esc(S.infoErr)}</div>` : ''}</form>`;
  return `<div class="ibar">${INFO.map(([k, l]) => `<span><i>${l}</i><b class="${v[k] ? '' : 'na'}">${esc(v[k] ? (k === 'lastModified' ? v[k].replace(/-/g, '.') : v[k]) : k === 'editor' ? '미지정' : '미등록')}</b></span>`).join('')}${canEdit ? `<button class="lnk" data-infoedit="${tb.id}">수정</button>` : ''}</div>`;
}
// 제목: 교과서명(학교급·과목 포함) + (저자, 개정 시기)
const titleH = (tb) => { const p = [tb.info?.author, tb.info?.curriculum].filter(Boolean); return `${esc(tb.title)}${p.length ? ` <span class="auth">(${esc(p.join(', '))})</span>` : ''}`; };
// 수정 대상 체크(이북 선택 시 전자저작물·커넥팅북 잠금 — disabled가 아니라 제출 값에 포함)
const targetChecks = (t) => { const eb = !!t.ebook; const chk = (c, label, lock) => `<label class="${lock ? 'locked' : ''}"><input type="checkbox" name="t_${c}" ${t[c] || lock ? 'checked' : ''} ${lock ? 'aria-disabled="true" data-lock="1"' : ''}><span>${label}</span></label>`; return `<div class="targets">${chk('ebook', '이북', false)}${chk('digital', '전자저작물', eb)}${chk('connecting', '커넥팅북', eb)}</div>`; };
function nextTargets(prev, f) {
  const ebNow = !!f.t_ebook?.checked, prevEb = !!prev.ebook;
  if (!prevEb && ebNow) return { ebook: true, digital: true, connecting: true, beforeEb: { digital: !!prev.digital, connecting: !!prev.connecting } };
  if (prevEb && !ebNow) return { ebook: false, ...(prev.beforeEb || {}) };
  if (!ebNow) return { ebook: false, digital: !!f.t_digital?.checked, connecting: !!f.t_connecting?.checked };
  return prev;
}
const SCOPE_LABEL = { ebook: '이북 수정', digital: '전자저작물 업데이트', connecting: '커넥팅북 수정' };
function scopeSec(d) {
  const j = d.job, se = S.scopeEdit;
  if (se) return `<section class="sec scope"><form data-form="scope"><div class="sech"><h2>이번 수정 대상</h2>${targetChecks(se)}</div>
    <div class="f"><label>이번 수정 사항</label><textarea class="inp ta" name="items" rows="2" placeholder="한 줄에 하나">${esc(se.items)}</textarea></div>
    ${S.scopeErr ? `<div class="ferr">${esc(S.scopeErr)}</div>` : ''}<div class="foot"><button type="button" class="btn-ghost" data-scopecancel="1">취소</button><button class="btn-primary">변경 적용</button></div></form></section>`;
  const chips = ['ebook', 'digital', 'connecting'].filter((c) => j.targets[c]).map((c) => `<span class="chip1">${SCOPE_LABEL[c]}${c === 'digital' && j.version ? ' ' + esc(j.version) : ''}</span>`).join('');
  const items = j.newItems || [];
  // 강약: 무엇을 고치는지(수정 사항) > 어느 콘텐츠(대상) > 영역 이름
  return `<section class="sec scope sc"><div class="sc-b"><div class="sc-l">이번 수정</div>
      ${items.length ? `<div class="sc-main">${items.map((x) => `<b>${esc(x)}</b>`).join('')}</div>` : ''}
      <div class="chips">${chips}</div></div>
    ${d.canEditScope ? '<button class="btn-sub" data-scopeedit="1">범위 변경</button>' : ''}</section>`;
}
// 조직을 골랐는데 이 교과서에 내 일이 없으면, 지금 누구 차례인지 한 줄
function turnLine(gs) {
  if (!S.org || !gs.length || gs.some((g) => isMine(g.main.orgs[0]))) return '';
  const orgs = [...new Set(gs.map((g) => g.main.orgs[0]))];
  return `<div class="turn">지금 내 차례 아님 · <b>${orgs.map(esc).join(', ')}</b> 차례</div>`;
}
// 과거 이력: 파일명 대신 등록 일시로 구분(기록 문구 끝의 '· 파일명' 생략)
const noFileName = (t) => String(t || '').replace(/ · [^·]*\.(zip|json|xlsx?|pdf|hwp)$/i, '');
// 과거 이력 처리 기록: 업무에 필요한 것만
// - 메모(메모 칸에 있음)·회차 시작(수정 요청은 할 일에 표시) 기록은 뺌
// - 같은 때 올라온 파일은 '○○ 파일 N개 올라옴' 한 줄로
const HIST_SKIP = new Set(['comment', 'round_started']);
function histEvents(events) {
  const out = [];
  for (const e of events) {
    if (HIST_SKIP.has(e.type)) continue;
    const text = noFileName(e.text).replace(/^누적 수정 (\d+)건 반영 확인/, '이전 수정 내용 $1건 들어간 것 확인');
    const prev = out[out.length - 1];
    if (e.type === 'file_registered' && prev?.type === 'file_registered' && prev.content === e.content && String(prev.at).slice(0, 16) === String(e.at).slice(0, 16)) { prev.n += 1; prev.text = `${CL[e.content] || ''} 파일 ${prev.n}개 올라옴`; continue; }
    out.push({ ...e, text, n: 1 });
  }
  return out;
}
// 업로드 완료는 처리한 자리에 남김. 현재 파일의 검수가 진행되기 전까지 되돌리기 가능.
function stageDoneRows(d) {
  const j = d.job;
  return ['digital', 'connecting'].map((c) => {
    const milestone = d.handoff?.[c]?.steps.find((s) => s.key === 'stage');
    if (!milestone?.done) return '';
    const st = [...j.staging].reverse().find((s) => !s.cancelled && s.content === c && s.round === j.rounds[c]);
    if (!st) return '';
    const reviewed = j.reviews.some((r) => r.content === c && r.round === st.round && r.at >= st.at);
    return `<div class="stage-done" data-stage-done="${c}"><div><b>${CL[c]} 업로드 완료</b><span>${esc(st.by?.name || '')} · ${fmtDT(st.at)}</span></div>${!reviewed && isMine('스퀘어네트') ? `<button type="button" class="btn-sub" data-stageundo="${c}" data-round="${st.round}" data-fp="${esc(st.fp)}">되돌리기</button>` : ''}</div>`;
  }).join('');
}
function drawJob() {
  const d = S.detail, j = d.job, tb = d.tb, row0 = d.row;
  const targets = ['ebook', 'digital', 'connecting'].filter((c) => j.targets[c]);
  const files = Object.values(d.current).flat();
  const old = d.files.filter((f) => f.supersededBy);
  const items = [...d.cumulItems.inherited, ...d.cumulItems.added];
  const gs = groupJobs(d.tasks.filter((t) => !['meta', 'size_unknown', 'unmatched'].includes(t.kind)));
  // 파일 바로가기: 콘텐츠별 폴더 열기 + 파일 상태(+옛 이북으로 만든 파일이면 빨강) + 최신 파일·검수 결과
  // 파일 칸: 필요한 파일을 항상 다 보여 주고 상태로 구분(이번 회차 ✓ 파랑 · 이전 회차 회색 · 없음 점선 · 문제 빨강)
  const fileSlots = (c, fs) => {
    const slots = c === 'digital' ? [...new Set([...(d.required || []), ...fs.map((f) => f.slot)])] : ['main'];
    return slots.map((slot) => {
      const f = fs.find((x) => (c === 'digital' ? x.slot === slot : true));
      const name = c === 'digital' ? S.state.slots[slot].label : `${CL[c]} 파일`;
      if (!f) {
        const pend = c === 'digital' && (d.pendingSlots || []).includes(slot);
        return `<span class="fl2 none">${esc(name)}${pend ? ' <em>읽는 중</em>' : ''}</span>`;
      }
      const bad = c !== 'ebook' && j.targets.ebook && f.baseEbookRev != null && f.baseEbookRev !== j.ebookRev;
      const st = j.closedAt ? 'ok' : bad ? 'x' : f.round === j.rounds[c] ? 'ok' : 'old';
      const tip = `${f.path} · ${fmtSize(f.size)} · ${fmtDT(f.registeredAt)}${st === 'old' ? ' · 이전 회차 파일' : ''}`;
      // 파일명 대신 최종 업로드 날짜(받기 링크 아님 — 파일은 '폴더 열기'에서)
      return `<span class="fl2 ${st}" title="${esc(tip)}">${st === 'ok' ? '<i>✓</i>' : ''}<span>${esc(name)}</span><small>${fmtDT(f.registeredAt)}</small></span>`;
    });
  };
  // 이 콘텐츠의 파일 올리기가 내 일이면 폴더 버튼을 파랑으로(할 일 줄에서 뺀 폴더 열기를 여기로 연결)
  const upMine = (c) => S.org && d.tasks.some((t) => t.wait && t.content === c && isMine(t.orgs[0]));
  const fileBlock = (c) => {
    const fs = d.current[c] || [], r = d.reviews[c], fsd = j.closedAt ? { state: '준비 완료' } : d.fileState[c];
    const base = c !== 'ebook' && j.targets.ebook ? [...new Set(fs.filter((f) => f.baseEbookRev != null).map((f) => f.baseEbookRev))] : [];
    // 강약: 콘텐츠명·파일 상태 > 수정본·기준 이북 > 폴더 열기
    const stc = fsd?.state === '확인 필요' ? 'ex' : fsd?.state === '준비 완료' ? 'ok' : '';
    return `<div class="fg"><div class="fgh"><b class="fcn">${CL[c]}</b><span class="fst ${stc}">${esc(fsd?.state || '')}${fsd?.why ? ' · ' + esc(fsd.why) : ''}</span>${c === 'ebook' && j.ebookRev ? `<span class="sub">수정본 ${j.ebookRev}</span>` : ''}${base.filter((b) => b !== j.ebookRev).map((b) => `<span class="ex">이북 수정본 ${b}로 만든 파일 · 최신은 수정본 ${j.ebookRev}</span>`).join('')}
      ${upMine(c) ? odLink(d.folders[c], '폴더 열고 올리기 ↗', 'btn-primary sm') : odLink(d.folders[c], '폴더 열기 ↗')}</div>
      ${r ? `<div class="rvr ${r.result === 'fix' ? 'ex' : ''}">검수 ${r.result === 'ok' ? '완료' : '수정 필요 · ' + esc(r.note)}${r.valid ? '' : ' (이전 파일)'} · ${esc(r.by?.name || '')} ${fmtDT(r.at)}</div>` : ''}
      <div class="fl2s">${fileSlots(c, fs).join('')}</div></div>`;
  };
  const fl = S.flash && S.flash.jobId === j.id ? `<div class="flash"><span class="mk">✓</span><div><b>${esc(S.flash.label)} 완료</b>${S.flash.next ? `<span>다음: ${esc(S.flash.next)}</span>` : ''}</div></div>` : '';
  const memos = (j.comments || []).filter((c) => !c.deletedAt);
  const back = j.closedAt ? `<a href="#/admin/done">완료 이력</a>` : `<a href="#/">진행 현황</a><span class="gt">›</span><a href="${subjUrl(tb.level, tb.subject)}">${esc(LV[tb.level])} ${esc(tb.subject)}</a>`;
  const editor = j.assignees['편집팀'] || '';
  $('#app').innerHTML = `
  <div class="crumb">${back}</div>
  <div class="ph"><h1>${titleH(tb)}</h1></div>
  ${infoBar(tb, editor, !j.closedAt)}
  <!-- 1행: 지금 처리할 작업 | 전체 작업 흐름 (할 일과 진행 위치를 한 눈에) / 2행: 이번 수정·메모 | 파일 바로가기 -->
  ${j.closedAt ? '' : `<div class="dgrid eqh">
    <div class="dcol"><section class="card"><h3>지금 처리할 작업</h3>${fl}${turnLine(gs)}
        ${d.issues.filter((i) => i.kind === 'refinalize').map((i) => `<div class="exline">${esc(i.text)}</div>`).join('')}
        <div class="clist">${stageDoneRows(d)}${gs.length ? taskList(gs, { noTb: true, simple: true }) : '<div class="none0">미처리 작업 없음</div>'}</div></section></div>
    <div class="dcol"><section class="card jflow"><h3>전체 작업 흐름</h3><div class="fts one">${flowTable(tb.level, tb.subject, [row0], { noTitle: true, noBook: true })}</div></section></div>
  </div>`}
  <div class="dgrid">
    <div class="dcol">
      ${scopeSec(d)}
      <section class="card"><h3>메모${memos.length ? ` <span class="n">${memos.length}</span>` : ''}</h3>
        ${memos.map((c) => `<div class="mm">${tag(c.org || '')}<b>${esc(c.name || '')}</b><span class="mt">${esc(c.text)}</span><span class="w">${fmtDT(c.at)}</span>${j.closedAt ? '' : `<button class="lnk del" data-delmemo="${esc(c.id)}">삭제</button>`}</div>`).join('')}
        ${j.closedAt ? '' : '<form class="mf" data-form="memo"><input class="inp" id="memoInp" name="text" placeholder="메모 입력" autocomplete="off"><button class="btn-ghost">등록</button></form>'}</section>
    </div>
    <div class="dcol">
      <section class="card"><h3>파일 바로가기</h3>${targets.map(fileBlock).join('')}</section>
    </div>
  </div>
  <details class="more-d"><summary>과거 이력</summary><div class="card hist">
    <div><div class="sub-h">처리 기록</div>${histEvents(d.events).map((e) => `<div class="lr"><span class="w">${fmtDT(e.at)}</span>${e.actor.kind === 'system' ? tag('자동') : tag(e.actor.org || '')}<span>${esc(e.text)}</span>${e.actor.name ? `<span class="w">${esc(e.actor.name)}</span>` : ''}</div>`).join('')}</div>
    <div>
    ${tb.versions?.length ? `<div class="sub-h">이전 버전</div>${[...tb.versions].reverse().map((v) => `<div class="lr"><span class="ver">${esc(v.version)}</span>${esc((v.items || []).join(' / ') || '수정 항목 없음')}${v.zipSize != null ? `<span class="w">업데이트 파일 ${fmtSize(v.zipSize)}</span>` : ''}</div>`).join('')}` : ''}
    ${items.length ? `<div class="sub-h">누적 수정 ${items.length}건</div>${items.map((x) => `<div class="lr"><span class="ver">${esc(x.version)}</span>${esc(x.text)}</div>`).join('')}` : ''}
    <div class="sub-h">OneDrive 폴더</div>${Object.entries(d.folders).map(([c, p]) => `<div class="lr"><span class="k">${CL[c]}</span><code>${esc(p)}</code></div>`).join('')}
    ${files.length ? `<div class="sub-h">현재 파일 상세</div>${files.map((f) => `<div class="lr"><span class="w">${fmtDT(f.registeredAt)}</span>${esc(CL[f.content])} ${esc(f.content === 'digital' ? S.state.slots[f.slot].label : '')} · ${fmtSize(f.size)} · ${f.round}회차${f.baseEbookRev ? ' · 이북 수정본 ' + f.baseEbookRev + '로 만듦' : ''}</div>`).join('')}` : ''}
    ${old.length ? `<div class="sub-h">이전 파일</div>${old.map((f) => `<div class="lr"><span class="w">${fmtDT(f.registeredAt)}</span>${esc(CL[f.content])} ${esc(f.content === 'digital' ? S.state.slots[f.slot].label : '')} · ${fmtSize(f.size)} · ${f.round}회차</div>`).join('')}` : ''}
    ${tb.infoLog?.length ? `<div class="sub-h">교과서 정보 변경</div>${[...tb.infoLog].reverse().map((l) => `<div class="lr"><span class="w">${fmtDT(l.at)}</span><span>${l.changes.map((x) => `${esc(INFO_NAME[x.key] || x.key)} ${esc(x.from || '—')} → ${esc(x.to || '—')}`).join(' · ')}</span><span class="w">${esc(l.by?.name || '')}</span></div>`).join('')}` : ''}
    </div>
  </div></details>`;
}
const INFO_NAME = { author: '저자', curriculum: '개정 시기', vendor: '전자저작물 제작 업체', printRun: '쇄차', downloadVersion: '전자저작물 다운로드', updateVersion: '전자저작물 업데이트 파일', lastModified: '최종수정일' };
async function sendMemo(text) {
  if (!S.name || !S.org && !S.memoOrg) { S.pendingMemo = text; return askName(S.org); }
  S.actOrg = (isTeam(S.org) ? '편집팀' : S.org) || S.memoOrg;
  try { await post('/api/act', { action: { type: 'comment', jobId: S.detail.job.id, text } }); await rerender(); $('#memoInp')?.focus(); }
  catch (e) { toast(e.message, true); }
}
// 이름이 필요한 동작은 이름 입력 후 이어서 실행
function needName(fn, org) { if (S.name) return fn(); S.pendingFn = fn; askName(org || S.org); }
async function saveInfo(tbId, info, editor) {
  S.actOrg = (isTeam(S.org) ? '편집팀' : S.org) || S.memoOrg || '편집팀';
  try { await post('/api/textbook', { textbookId: tbId, info, editor }); S.infoEdit = null; S.infoErr = null; toast('저장됨'); await rerender(); if (pathOf().startsWith('/book/')) renderNew(); }
  catch (e) { S.infoErr = e.message; redrawPage(); }
}
const redrawPage = () => (pathOf().startsWith('/job/') ? drawJob() : renderNew());

// ───────── 수정 시작: 교과서 검색 → 교과서 화면에서 이번 수정 대상 선택 ─────────
const newTbOf = () => S.nt?.tbId && S.state.textbooks.find((t) => t.id === S.nt.tbId);
function followUps(t) {
  if (t.ebook) return ['블루가 이북 수정본 업로드', '편집팀 업체 전달 → 업체 제작 → 스퀘어네트 테스트 서버', '블루가 커넥팅북 수정 → 스퀘어네트 반영', '편집팀 검수 → 확정 → 운영 반영'];
  const out = [];
  if (t.digital) out.push('편집팀 업체 결과물 등록 → 스퀘어네트 테스트 서버');
  if (t.connecting) out.push('블루가 커넥팅북 수정 → 스퀘어네트 반영');
  if (out.length) out.push('편집팀 검수 → 확정 → 운영 반영');
  return out;
}
// 교과서 화면: 이번 회차 작업이 진행 중이면 그 작업 화면으로, 아니면 수정 시작
function renderBookRoute(id) {
  const tb = S.state.textbooks.find((t) => t.id === id);
  if (!tb) { location.hash = '#/'; return; }
  const cur = tb.activeJobs.find((a) => a.folderKey === S.state.settings.cycle);
  if (cur) { location.replace('#/job/' + cur.id); return; }
  if (!S.nt || S.nt.tbId !== id) S.nt = { tbId: id, targets: {}, errors: {} };
  renderNew();
}
function renderNew() {
  if (!S.nt) S.nt = { targets: {}, errors: {} };
  const n = S.nt, tb = newTbOf();
  if (!tb) { location.hash = '#/'; return; }
  const er = n.errors || {};
  const hist = tb ? tb.hasHistory : false;
  const kind = n.kind || (tb ? (hist ? '수정' : '신규') : '신규');
  const t = n.targets, eb = !!t.ebook;
  const cycle = n.cycle ?? S.state.settings.cycle;
  const dup = tb && tb.activeJobs.find((a) => a.folderKey === cycle);
  const other = tb ? tb.activeJobs.filter((a) => a.folderKey !== cycle) : [];
  const version = t.digital || eb ? (tb ? tb.nextVersion : 'V1') : '—';
  const inherited = tb ? tb.versions.reduce((a, v) => a + (v.items || []).length, 0) : 0;
  const E = (k) => (er[k] ? `<div class="ferr">${esc(er[k])}</div>` : '');
  let step = 0; const no = () => ++step;
  const summary = [
    ['교과서', tb.title],
    ['수정 대상', eb ? '이북 · 전자저작물 · 커넥팅북' : ['digital', 'connecting'].filter((c) => t[c]).map((c) => CL[c]).join(' · ') || '—'],
    ['업데이트 버전', version],
    ['회차', cycle || '—'],
  ];
  const fu = followUps(eb ? { ebook: true } : t);
  const head = `<div class="crumb"><a href="#/">진행 현황</a><span class="gt">›</span><a href="${subjUrl(tb.level, tb.subject)}">${esc(LV[tb.level])} ${esc(tb.subject)}</a></div>
       <div class="ph"><h1>${titleH(tb)}</h1>${other.length ? `<span class="meta">다른 회차 진행 중 · ${other.map((a) => `<a class="lnk" href="#/job/${a.id}">${esc(a.folderKey)}</a>`).join(', ')}</span>` : ''}</div>
       ${infoBar(tb, tb.lastAssignee)}`;
  $('#app').innerHTML = `${head}
  <form class="nreg" data-form="register" autocomplete="off">
    <div class="sec nform">
      <div class="sech"><h2>이번 수정 시작</h2></div>
      <div class="nst"><div class="nsh"><i>${no()}</i>작업 범위</div>
        <div class="nrow"><div class="seg2">${['신규', '수정'].map((k) => `<label class="${k === '신규' && hist ? 'dis' : ''}"><input type="radio" name="kind" value="${k}" ${kind === k ? 'checked' : ''} ${k === '신규' && hist ? 'disabled' : ''}><span>${k === '신규' ? '신규 교과서' : '기존 교과서 수정'}</span></label>`).join('')}</div>
          ${targetChecks(t)}</div>
        ${E('kind')}${E('targets')}
        ${kind === '수정' ? `<div class="f"><label>이번 수정 사항${inherited ? ` <span class="sub">· 이전 버전 ${inherited}건 자동 포함</span>` : ''}</label><textarea class="inp ta" name="items" rows="2" placeholder="한 줄에 하나">${esc(n.items || '')}</textarea></div>` : ''}</div>
      <div class="nst"><div class="nsh"><i>${no()}</i>담당 정보</div>
        <div class="n3">
          <div class="f"><label>수정고시 회차</label><select class="inp ${er.cycle ? 'bad' : ''}" name="cycle">${S.state.settings.cycles.map((c) => `<option ${c === cycle ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>${E('cycle')}</div>
          <div class="f"><label>편집팀 담당자</label><input class="inp" name="assignee" value="${esc(n.assignee ?? tb?.lastAssignee ?? '')}"></div>
          <div class="f"><label>업무 기한 <span class="sub">선택</span></label><input class="inp" type="date" name="due" value="${esc(n.due || '')}">${E('due')}</div>
        </div></div>
    </div>
    <aside class="sec nsum"><div class="nsh"><i>${no()}</i>시작 전 확인</div>
      <div class="kv">${summary.map(([k, v]) => `<span>${k}</span><b>${esc(v)}</b>`).join('')}</div>
      ${fu.length ? `<div class="sub-h">생성될 후속 작업</div><ol class="fu">${fu.map((x) => `<li>${esc(x)}</li>`).join('')}</ol>` : ''}
      ${dup ? `<div class="dupw"><b>같은 회차 작업이 진행 중입니다</b><a class="btn-sub" href="#/job/${dup.id}">진행 중 작업 보기</a></div>` : ''}
      ${er._ ? `<div class="ferr">${esc(er._)}${er._job ? ` <a class="lnk" href="#/job/${er._job}">진행 중 작업 보기</a>` : ''}</div>` : ''}
      <div class="foot"><a class="btn-ghost" href="#/">취소</a><button class="btn-primary" ${dup ? 'disabled' : ''}>수정 시작</button></div>
    </aside>
  </form>
  ${tb?.versions?.length ? `<details class="more-d"><summary>과거 이력</summary><div class="card">${[...tb.versions].reverse().map((v) => `<div class="lr"><span class="ver">${esc(v.version)}</span>${esc((v.items || []).join(' / ') || '수정 항목 없음')}${v.zipSize != null ? `<span class="w">업데이트 파일 ${fmtSize(v.zipSize)}</span>` : ''}</div>`).join('')}</div></details>` : ''}`;
}
function readNew() {
  const f = $('form[data-form=register]'); if (!f) return;
  const fd = new FormData(f), n = S.nt;
  n.targets = nextTargets(n.targets || {}, f);
  n.kind = fd.get('kind') || n.kind; n.cycle = fd.get('cycle') ?? n.cycle; n.assignee = fd.get('assignee') ?? n.assignee; n.items = fd.get('items') ?? n.items; n.due = fd.get('due') ?? n.due;
}
function syncNew() { readNew(); S.nt.errors = {}; renderNew(); }
function validateNew() {
  const n = S.nt, e = {};
  if (!n.tbId) e._ = '교과서를 선택하세요';
  if (!n.targets.ebook && !n.targets.digital && !n.targets.connecting) e.targets = '수정 대상을 선택하세요';
  if (!n.cycle) e.cycle = '수정고시 회차를 선택하세요';
  return e;
}
async function submitNew() {
  readNew();
  const n = S.nt;
  n.errors = validateNew();
  if (Object.keys(n.errors).length) return renderNew();
  const eb = !!n.targets.ebook;
  const tb = newTbOf();
  const kind = n.kind || (tb ? (tb.hasHistory ? '수정' : '신규') : '신규');
  const input = {
    textbookId: n.tbId, kind, cycle: n.cycle, due: n.due || null,
    targets: { ebook: eb, digital: eb || !!n.targets.digital, connecting: eb || !!n.targets.connecting },
    assignee: n.assignee, newItems: kind === '수정' ? (n.items || '').split('\n') : [],
  };
  S.actOrg = '편집팀';
  try {
    const r = await post('/api/jobs', { input });
    S.nt = null; S.flash = { jobId: r.jobId, label: '이번 수정 시작', next: (r.message.match(/다음: (.+)$/) || [])[1] || '' };
    location.hash = '#/job/' + r.jobId;
  } catch (e) {
    const f = e.data?.field; const ok = ['level', 'subject', 'title', 'code', 'approval', 'targets', 'kind', 'cycle', 'due'];
    n.errors = ok.includes(f) ? { [f]: e.message } : { _: e.message, _job: e.data?.jobId };
    renderNew();
  }
}

// ───────── 관리자 ─────────
const AD_TABS = [['errors', '파일 연동 오류'], ['settings', '운영 설정'], ['json', '공통 JSON'], ['goals', '주간 목표'], ['done', '완료 이력'], ['dev', '개발·테스트']];
async function renderAdmin(h, keep) {
  const tab = h.split('/')[2] || 'errors';
  S.adTab = AD_TABS.some(([k]) => k === tab) ? tab : 'errors';
  if (!keep) { S.adEdit = null; S.adErr = {}; }
  if (!S.admin.ok) return drawLogin();
  try { S.ad = await get('/api/admin/state'); }
  catch (e) { if (e.status === 401) { S.admin.ok = false; drawTop(pathOf()); return drawLogin(); } throw e; }
  drawAdmin();
}
function drawLogin(msg) {
  $('#app').innerHTML = `<section class="sec login"><h2>관리자 인증</h2>
    <form data-form="login"><input class="inp ${msg ? 'bad' : ''}" type="password" name="password" placeholder="관리자 비밀번호" autocomplete="current-password">${msg ? `<div class="ferr">${esc(msg)}</div>` : ''}
    <div class="foot"><a class="btn-ghost" href="#/">취소</a><button class="btn-primary">확인</button></div></form></section>`;
  $('[name=password]').focus();
}
function drawAdmin() {
  if (!S.admin.ok || !S.ad) return drawLogin();
  const a = S.ad, nErr = a.errors.meta.length + a.errors.size.length + a.errors.unmatched.length;
  const tabs = AD_TABS.filter(([k]) => k !== 'dev' || a.dev).map(([k, l]) => `<a class="${S.adTab === k ? 'on' : ''}" href="#/admin/${k}">${l}${k === 'errors' && nErr ? ` <b class="ex">${nErr}</b>` : ''}${k === 'done' ? ` <span class="n">${a.doneJobs.length}</span>` : ''}</a>`).join('');
  const body = { settings: adSettings, errors: adErrors, json: adJson, goals: adGoals, done: adDone, dev: adDev }[S.adTab]();
  $('#app').innerHTML = `<div class="ph"><h1>시스템 관리</h1><button class="btn-ghost sm2" data-adlogout="1">관리자 모드 종료</button></div>
    <nav class="adtabs">${tabs}</nav>${body}`;
}
const ERR_KIND = { meta: '파일 정보를 못 읽음', size: '업데이트 파일 용량을 못 읽음', unmatched: '어느 작업 파일인지 모름' };
// 파일 연결 실패 사유(감지 기록 값) → 화면용 쉬운 말
const REASON_EASY = { '교과서 식별 실패': '같은 이름의 교과서 없음', '폴더 위치 확인 불가': '폴더 위치가 다름', '학교급 폴더 불일치': '학교급 폴더가 다름', '완료된 작업 폴더': '이미 끝난 작업 폴더', '수정고시 회차 불명확': '회차 폴더가 다름', '진행 중인 작업 없음': '진행 중인 작업 없음', '콘텐츠 폴더 확인 불가': '콘텐츠 폴더 이름이 다름', '수정 대상이 아닌 콘텐츠': '이번 수정 대상이 아님', '파일 구분 폴더 확인 불가': '파일 종류 폴더 이름이 다름' };
function errState(x) {
  if (x.kind === 'unmatched') return { text: '자동 연결 안 됨', act: "맞는 작업에 연결 · 관계없는 파일이면 '연결 안 함'" };
  if (x.gone) return { text: '파일이 없어짐', act: '올린 곳에 다시 올려 달라고 요청' };
  if (x.paused) return { text: `자동으로 다시 읽기 멈춤 (${x.count}번 실패)`, act: "파일 확인 후 '다시 읽기'" };
  return { text: `자동으로 다시 읽는 중${x.count ? ` (${x.count}/8번)` : ''}${x.nextAt ? ' · 다음 ' + fmtDT(x.nextAt) : ''}`, act: '기다리면 됨' };
}
// 설정: 읽기 전용 → [변경] → 값 입력 → [변경 확인](이전→새 값·영향) → [저장]
function setRow(key, label, view, editor, impact) {
  const ed = S.adEdit?.key === key ? S.adEdit : null;
  const err = S.adErr[key];
  if (!ed) return `<div class="st-r"><span class="k">${label}</span><div class="v">${view}</div>${editor ? `<button class="btn-sub" data-setedit="${key}">변경</button>` : ''}</div>`;
  if (ed.step === 'confirm') return `<div class="st-r ed"><span class="k">${label}</span><div class="v"><div class="chg"><span class="sub">${esc(ed.fromText)}</span> → <b>${esc(ed.toText)}</b></div>${impact ? `<div class="sub">${impact}</div>` : ''}${err ? `<div class="ferr">${esc(err)}</div>` : ''}</div><div class="btns"><button class="btn-ghost" data-setcancel="1">취소</button><button class="btn-primary" data-setsave="1">저장</button></div></div>`;
  return `<div class="st-r ed"><span class="k">${label}</span><div class="v">${editor}${err ? `<div class="ferr">${esc(err)}</div>` : ''}</div><div class="btns"><button class="btn-ghost" data-setcancel="1">취소</button><button class="btn-primary" data-setconfirm="${key}">변경 확인</button></div></div>`;
}
function adSettings() {
  const a = S.ad, s = a.settings, od = s.oneDrive || {};
  const ed = S.adEdit || {};
  return `<div class="g2s"><div><section class="sec"><div class="sech"><h2>운영 설정</h2></div>
    ${setRow('cycle', '현재 수정고시 회차', esc(s.cycle), `<select class="inp" name="set_cycle">${s.cycles.map((c) => `<option ${c === (ed.value ?? s.cycle) ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>`, '작업 등록 기본값만 바뀜 · 진행 중 작업·파일 이력 영향 없음')}
    ${setRow('addCycle', '회차 목록', s.cycles.map((c) => `<span class="chip0">${esc(c)}</span>`).join(' '), `<input class="inp" name="set_addCycle" placeholder="예: 2027년 6월 수정고시 최종파일" value="${esc(ed.key === 'addCycle' ? ed.value || '' : '')}">`, 'OneDrive 회차 폴더 이름과 같아야 자동 연결됨')}
    ${setRow('oneDrive', 'OneDrive 웹 주소', `<code>${esc(od.site || '—')}</code><code>${esc(od.root || '—')}</code>`, `<input class="inp" name="set_odSite" value="${esc(ed.key === 'oneDrive' ? ed.value?.site : od.site || '')}"><input class="inp" name="set_odRoot" value="${esc(ed.key === 'oneDrive' ? ed.value?.root : od.root || '')}">`, '폴더 열기 링크만 바뀜 · 파일 감지·기존 파일 이력 영향 없음 · 주소 형식만 확인(실제 열림은 브라우저에서 확인)')}
    ${setRow('jsonOwnerOrg', 'bookUpdate.json 담당 조직', `${esc(s.jsonOwnerOrg)} <span class="sub">· 스퀘어네트 협의 전</span>`, `<select class="inp" name="set_jsonOwnerOrg">${['AI랩', '스퀘어네트'].map((o) => `<option ${o === (ed.value ?? s.jsonOwnerOrg) ? 'selected' : ''}>${o}</option>`).join('')}</select>`, '진행 중 JSON 업무의 담당 조직이 바로 바뀜')}
  </section>
  ${a.settingsLog.length ? `<details class="more-d"><summary>변경 기록 ${a.settingsLog.length}건</summary><div class="card">${a.settingsLog.map((l) => `<div class="lr"><span class="w">${fmtDT(l.at)}</span><b>${esc(SET_LABEL[l.key] || l.key)}</b><span class="sub">${esc(l.from ?? '')}</span>→<span>${esc(l.to ?? '')}</span><span class="w">${esc(l.by?.name || '')}</span></div>`).join('')}</div></details>` : ''}
  </div><div><section class="sec"><div class="sech"><h2>관리자 비밀번호</h2>${a.auth.weak ? '<span class="exn">초기 비밀번호 사용 중</span>' : ''}</div>
    ${a.auth.source === 'env' ? '<div class="sub">서버 환경변수(ADMIN_PASSWORD)로 지정됨</div>' : `<form data-form="pw" class="pwf"><input class="inp" type="password" name="old" placeholder="현재 비밀번호" autocomplete="current-password"><input class="inp" type="password" name="new" placeholder="새 비밀번호 (10자 이상, 영문·숫자)" autocomplete="new-password"><button class="btn-ghost">변경</button></form>${S.adErr.password ? `<div class="ferr">${esc(S.adErr.password)}</div>` : ''}`}
  </section></div></div>`;
}
const SET_LABEL = { cycle: '현재 수정고시 회차', addCycle: '회차 추가', oneDrive: 'OneDrive 웹 주소', jsonOwnerOrg: 'bookUpdate.json 담당 조직', '주간 목표': '주간 목표' };
function adErrors() {
  const a = S.ad, errs = [...a.errors.unmatched, ...a.errors.meta, ...a.errors.size];
  const r = (x) => {
    const st = errState(x);
    const btn = x.kind === 'unmatched' ? `<button class="btn-sub" data-link="${x.id}">연결</button>` : x.gone ? '' : `<button class="btn-sub" ${x.kind === 'meta' ? `data-refetch-m="${x.id}"` : `data-refetch-f="${x.id}"`}>다시 읽기</button>`;
    return `<tr><td><span class="ex">${ERR_KIND[x.kind]}</span>${x.kind === 'unmatched' ? `<small>${esc(REASON_EASY[x.reason] || x.reason)}</small>` : ''}</td>
      <td><b>${esc(x.textbook || x.textbookTitle || '교과서 모름')}</b><code>${esc(x.path)}</code>${x.hint ? `<small>${esc(x.hint)}</small>` : ''}</td>
      <td>${fmtDT(x.at || x.detectedAt)}</td><td>${esc(st.text)}</td><td>${esc(st.act)}</td><td>${btn}</td></tr>
      ${S.adLink === x.id ? `<tr><td colspan="6"><div class="panel">${unmatchedPanel(x)}</div></td></tr>` : ''}`;
  };
  const ls = a.drive.lastScan;
  return `<section class="sec"><div class="sech"><h2>파일 연동 오류 <span class="n">${errs.length}</span></h2>${ls?.error ? `<span class="exn">OneDrive 연결 안 됨 · ${fmtDT(ls.at)}</span>` : ''}</div>
    ${errs.length ? `<table class="tb"><thead><tr><th>문제</th><th>파일</th><th>생긴 때</th><th>지금 상태</th><th>할 일</th><th></th></tr></thead><tbody>${errs.map(r).join('')}</tbody></table>` : '<div class="none0">없음</div>'}
    ${a.errors.resolved.length ? `<details class="pad1"><summary class="sub">해결 이력 ${a.errors.resolved.length}건</summary>${a.errors.resolved.map((x) => `<div class="lr"><span class="w">${fmtDT(x.at)}</span><span>${esc(x.text)}</span></div>`).join('')}</details>` : ''}</section>`;
}
function unmatchedPanel(u) {
  const active = S.ad.activeJobs;
  const cands = u.candidates?.length ? active.filter((j) => u.candidates.includes(j.id)) : active;
  const rest = active.filter((j) => !cands.includes(j));
  const opt = (j) => `<option value="${j.id}">${esc(j.title)}</option>`;
  return `<form data-form="unmatched" data-u="${u.id}">
    <div class="row3">
      <select class="inp" name="jobId">${cands.map(opt).join('')}${rest.length ? `<optgroup label="다른 작업">${rest.map(opt).join('')}</optgroup>` : ''}</select>
      <select class="inp" name="content">${['ebook', 'digital', 'connecting'].map((c) => `<option value="${c}" ${u.content === c || (!u.content && u.path.includes('/' + CL[c] + '/')) ? 'selected' : ''}>${CL[c]}</option>`).join('')}</select>
      <select class="inp" name="slot">${Object.entries(S.ad.slots).filter(([k]) => k !== 'main').map(([k, v]) => `<option value="${k}">${esc(v.label)}</option>`).join('')}</select>
    </div>
    <div class="foot"><button class="btn-ghost" type="button" data-ignore="${u.id}">연결 안 함</button><button class="btn-primary">연결</button></div></form>`;
}
function adJson() {
  const a = S.ad, cj = a.commonJson;
  const by = (x) => esc(x?.name || '');
  return `<section class="sec"><div class="sech"><h2>인정교과서 공통 JSON <span class="n">${cj.entries.length}</span></h2></div>
    ${cj.entries.length ? `<table class="tb"><thead><tr><th>대상 교과서</th><th>식별번호</th><th>업데이트 버전</th><th>ZIP URL</th><th>항목 반영</th><th>서버 반영</th></tr></thead><tbody>
    ${cj.entries.map((e) => `<tr><td><b>${esc(e.textbookTitle)}</b></td><td>${esc(e.textbookCode)}</td><td>${esc(e.version)}</td><td><code>${esc(e.zipUrl)}</code></td><td>${fmtDT(e.addedAt)} <small>${by(e.addedBy)}</small></td><td>${e.deployedAt ? fmtDT(e.deployedAt) : '<b class="ex">반영 전</b>'}</td></tr>`).join('')}</tbody></table>` : '<div class="none0">없음</div>'}</section>`;
}
// 주간 목표 작성(AI랩): 목표 문장 1줄 + 교과서별 목표 단계·기한·메모. 후보는 진행 중이고 아직 목표 단계 전인 교과서
function adGoals() {
  const a = S.ad, ws = S.state.week.from;
  if (!S.gd || S.gd.ws !== ws) { const g = a.goals.find((x) => x.weekStart === ws); S.gd = { ws, title: g?.title || '', items: goalItems(g).map((x) => ({ stage: 'test', due: '', note: '', ...x })) }; }
  const d = S.gd, err = S.adErr.goalTitle;
  const used = new Set(d.items.map((x) => x.jobId));
  const cands = S.state.jobs.filter((j) => !used.has(j.id) && !stageDone(j, 'test'));
  const row = (x, i) => { const j = jobRow(x.jobId); return `<tr><td><b>${esc(j ? j.title : '완료된 작업')}</b></td>
    <td><select class="inp sm" name="st_${i}">${Object.entries(GSTAGE).map(([k, v]) => `<option value="${k}" ${x.stage === k ? 'selected' : ''}>${v}</option>`).join('')}</select></td>
    <td><input class="inp sm" type="date" name="du_${i}" value="${esc(x.due || '')}"></td>
    <td><input class="inp sm" name="no_${i}" maxlength="80" value="${esc(x.note || '')}"></td>
    <td><button type="button" class="lnk" data-gdel="${i}">빼기</button></td></tr>`; };
  return `<section class="sec"><div class="sech"><h2>이번 주 목표 <span class="n">${fmtD(ws)}–${fmtD(S.state.week.to)}</span></h2></div>
    <form data-form="goal" class="gform">
      <label class="f"><span class="fl">목표</span><input class="inp lg ${err ? 'bad' : ''}" name="title" maxlength="80" value="${esc(d.title)}" placeholder="예: 초등 영어 5·6 전자저작물 2학기 수정분 서버 반영 완료">${err ? `<div class="ferr">${esc(err)}</div>` : ''}</label>
      <table class="tb gtab"><thead><tr><th>교과서</th><th>목표 단계</th><th>기한</th><th>메모</th><th></th></tr></thead><tbody>${d.items.map(row).join('') || '<tr><td colspan="5" class="sub">교과서를 추가하세요</td></tr>'}</tbody></table>
      <div class="gadd"><select class="inp sm" id="gAddSel"><option value="">교과서 추가</option>${cands.map((j) => `<option value="${j.id}">${esc(j.title)}</option>`).join('')}</select><button type="button" class="btn-sub" data-gadd="1">추가</button></div>
      <div class="foot left"><button class="btn-primary">저장</button></div></form></section>`;
}
// 목표 작성 칸 값을 초안(S.gd)에 담기(교과서 추가·빼기로 다시 그려도 입력값 유지)
function readGoalForm() {
  const f = $('form[data-form=goal]'); if (!f || !S.gd) return;
  const fd = new FormData(f);
  S.gd.title = fd.get('title') || '';
  S.gd.items = S.gd.items.map((x, i) => ({ ...x, stage: fd.get('st_' + i) || x.stage, due: fd.get('du_' + i) || '', note: fd.get('no_' + i) || '' }));
}
function adDone() {
  const rows = S.ad.doneJobs;
  return `<section class="sec"><div class="sech"><h2>완료 이력 <span class="n">${rows.length}</span></h2></div>
    ${rows.length ? `<table class="tb"><thead><tr><th>교과서</th><th>학교급·과목</th><th>회차</th><th>버전</th><th>수정 대상</th><th>완료</th></tr></thead><tbody>${rows.map((j) => `<tr><td><a href="#/job/${j.id}"><b>${esc(j.title)}</b></a></td><td>${esc(LV[j.level])} ${esc(j.subject)}</td><td>${esc(j.cycle)}</td><td>${esc(j.version || '—')}</td><td>${esc(j.targets.join('·'))}</td><td>${fmtDT(j.closedAt)}</td></tr>`).join('')}</tbody></table>` : '<div class="none0">완료된 작업 없음</div>'}</section>`;
}
function adDev() {
  const a = S.ad; if (!a.dev) return '<section class="sec"><div class="none0">개발 환경에서만 사용</div></section>';
  const jobs = a.activeJobs;
  return `<div class="g2s"><section class="sec"><div class="sech"><h2>샘플 파일 업로드</h2></div>
    <form data-form="sample" class="rowf">
      <select class="inp" name="jobId">${jobs.map((j) => `<option value="${j.id}">${esc(j.title)}</option>`).join('')}</select>
      <select class="inp" name="content"><option value="ebook">이북</option><option value="connecting">커넥팅북</option><option value="digital">전자저작물</option></select>
      <select class="inp" name="slot">${Object.entries(a.slots).filter(([k]) => k !== 'main').map(([k, v]) => `<option value="${k}">${esc(v.label)}</option>`).join('')}</select>
      <select class="inp" name="variant"><option value="new">새 파일</option><option value="same">동일 파일</option><option value="partial">업로드 중</option></select>
      <input class="inp" name="size" type="number" placeholder="크기(바이트)">
      <button class="btn-primary">업로드</button></form></section>
    <section class="sec"><div class="sech"><h2>임의 오류</h2></div>
      <form data-form="devfail" class="rowf"><select class="inp" name="jobId">${jobs.filter((j) => j.digital).map((j) => `<option value="${j.id}">${esc(j.title)}</option>`).join('')}</select>
      <button class="btn-ghost" name="t" value="metaFail">메타데이터 조회 실패</button><button class="btn-ghost" name="t" value="sizeFail">ZIP 크기 조회 실패</button></form>
      <div class="foot left"><button class="btn-ghost" data-sample="unknown">식별 불가 위치 업로드</button><button class="btn-ghost" data-sample="release">조회 실패 해제</button></div></section>
    <section class="sec"><div class="sech"><h2>테스트 데이터 초기화</h2></div><div class="foot left"><button class="btn-ghost danger" data-sample="reset">초기화</button></div></section></div>`;
}

// ───────── 검색(전체 교과서 → 교과서 화면) ─────────
function drawSearch() {
  const q = $('#q').value.trim().replace(/\s+/g, '').toLowerCase(), box = $('#sres');
  if (!q) { box.hidden = true; return; }
  const list = S.state.textbooks.filter((t) => t.title.replace(/\s+/g, '').toLowerCase().includes(q) || t.code.toLowerCase().includes(q)).slice(0, 8);
  box.innerHTML = list.length ? list.map((t) => { const j = S.state.jobs.find((x) => t.activeJobs.some((a) => a.id === x.id)); return `<a href="#/book/${t.id}"><b>${esc(t.title)}</b><span>${esc(LV[t.level])} ${esc(t.subject)}</span><span class="sub">${esc(j ? j.stage : '수정 작업 없음')}</span></a>`; }).join('') : '<div class="none">검색 결과 없음</div>';
  box.hidden = false;
}

// ───────── 이벤트 ─────────
document.addEventListener('submit', async (e) => {
  const f = e.target.closest('form');
  if (!f) return;
  e.preventDefault();
  if (f.id === 'nameForm') {
    const v = $('#nameInp').value.trim(), og = $('#orgInp').value;
    if (!v || !og) return toast('이름과 소속 조직을 입력하세요', true);
    S.name = v; store.set('um_actor', v); S.memoOrg = og; S.actOrg = S.actOrg || og;
    $('#dim').hidden = true; drawTop(pathOf());
    if (S.pendingMemo) { const m = S.pendingMemo; S.pendingMemo = null; return sendMemo(m); }
    if (S.pending) { const p = S.pending; S.pending = null; onTask(p); }
    if (S.pendingFn) { const fn = S.pendingFn; S.pendingFn = null; fn(); }
    return;
  }
  const kind = f.dataset.form, fd = new FormData(f);
  if (kind === 'login') {
    try { await post('/api/admin/login', { password: fd.get('password') }); S.admin.ok = true; drawTop(pathOf()); return renderAdmin(pathOf()); }
    catch (er) { return drawLogin(er.message); }
  }
  if (kind === 'pw') {
    try { await post('/api/admin/password', { old: fd.get('old'), new: fd.get('new') }); S.adErr = {}; toast('비밀번호 변경됨'); return renderAdmin(pathOf(), true); }
    catch (er) { S.adErr = { password: er.message }; return drawAdmin(); }
  }
  if (kind === 'register') return submitNew();
  if (kind === 'tbinfo') {
    const info = {}; for (const k of ['author', 'curriculum', 'printRun', 'downloadVersion', 'updateVersion', 'lastModified']) info[k] = (fd.get(k) || '').trim();
    const editor = (fd.get('editor') || '').trim(), id = f.dataset.tb;
    return needName(() => saveInfo(id, info, editor));
  }
  if (kind === 'scope') {
    const se = S.scopeEdit, jobId = S.detail.job.id;
    if (!se.ebook && !se.digital && !se.connecting) { S.scopeErr = '수정 대상을 선택하세요'; return drawJob(); }
    const items = (fd.get('items') || '').split('\n');
    return needName(async () => {
      S.actOrg = (isTeam(S.org) ? '편집팀' : S.org) || S.memoOrg || '편집팀';
      try { await post('/api/act', { action: { type: 'setTargets', jobId, targets: { ebook: !!se.ebook, digital: !!se.ebook || !!se.digital, connecting: !!se.ebook || !!se.connecting }, items } }); S.scopeEdit = null; S.scopeErr = null; S.flash = null; toast('수정 범위 변경됨'); await rerender(); }
      catch (er) { S.scopeErr = er.message; drawJob(); }
    });
  }
  if (kind === 'goal') {
    readGoalForm(); S.adErr = {};
    if (!S.gd.title.trim() && S.gd.items.length) { S.adErr.goalTitle = '목표 문장을 입력하세요'; return drawAdmin(); }
    S.actOrg = 'AI랩';
    const r = await doPost('/api/admin/goals', { weekStart: S.state.week.from, title: S.gd.title, items: S.gd.items });
    if (r) S.gd = null;
    return;
  }
  if (kind === 'unmatched') { S.actOrg = 'AI랩'; S.adLink = null; return doAct({ type: 'linkUnmatched', unmatchedId: f.dataset.u, jobId: fd.get('jobId'), content: fd.get('content'), slot: fd.get('slot') }); }
  if (kind === 'sample') return doPost('/api/admin/sample', { type: 'upload', jobId: fd.get('jobId'), content: fd.get('content'), slot: fd.get('slot'), variant: fd.get('variant'), size: fd.get('size') });
  if (kind === 'devfail') return doPost('/api/admin/sample', { type: e.submitter?.value, jobId: fd.get('jobId') });
  if (kind === 'memo') { const v = fd.get('text').trim(); if (v) sendMemo(v); return; }
  if (kind === 'assignHead') { S.actOrg = '편집팀'; return doAct({ type: 'assign', jobId: S.detail.job.id, org: '편집팀', name: fd.get('name') }); }
  const t = findTask(S.open);
  if (!t) return;
  if (kind === 'review') {
    const results = {};
    for (const c of t.reviewContents) {
      const r = fd.get('r_' + c);
      if (!r) return toast(`${CL[c]} 검수 결과를 선택하세요`, true);
      results[c] = { result: r, note: fd.get('n_' + c) || '', ref: fd.get('ref_' + c) || '' };
    }
    if (!(await runZipChecks(f, t, false))) return;
    return doAct({ type: 'review', jobId: t.jobId, results, expect: t.target?.expect });
  }
  if (kind === 'size') return doAct({ type: 'sizeAck', jobId: t.jobId, fileId: f.dataset.file, reason: fd.get('reason') });
  if (kind === 'cumul') return doAct({ type: 'cumulative', jobId: t.jobId, fileId: f.dataset.file });
  if (kind === 'json_add') return doAct({ type: 'jsonAdd', jobId: t.jobId, zipUrl: fd.get('zipUrl') });
  if (kind === 'finalize') { if (!(await runZipChecks(f, t, true))) return; return doAct({ type: 'finalize', jobId: t.jobId, expect: t.target?.expect }); }
  if (kind === 'assign') return doAct({ type: 'assign', jobId: t.jobId, org: '편집팀', name: fd.get('name') });
});
document.addEventListener('change', (e) => {
  const r = e.target;
  if (r.id === 'pickMore' && r.value) { S.org = r.value; S.orgSet = true; store.set('um_org', S.org); store.set('um_org_set', '1'); drawTop(pathOf()); renderHome(); return askNameOnPick(); }
  if (r.id === 'orgSel') {
    S.org = r.value; store.set('um_org', S.org); store.set('um_org_set', '1'); S.orgSet = true; S.open = null; S.taskTab = '';
    drawTop(pathOf());
    if (pathOf().startsWith('/subject/') && !isTeam(S.org)) return redraw();
    if (pathOf() !== '/') { location.hash = '#/'; return; }
    return redraw();
  }
  if (r.dataset.f) { S.f[r.dataset.f] = r.value; if (r.dataset.f === 'level') S.f.subject = ''; saveF(); return redraw(); }
  if (r.dataset.subj) {
    const cur = pathOf().split('/'); let lv = cur[2] || teamOf(S.org)?.lv, sub = cur[3] || teamOf(S.org)?.sub;
    if (r.dataset.subj === 'lv') { lv = r.value; sub = SUBJECTS[lv].includes(sub) ? sub : SUBJECTS[lv][0]; } else sub = r.value;
    location.hash = subjUrl(lv, sub); return;
  }
  if (r.name?.startsWith('r_')) { const box = $(`[data-fix="${r.name.slice(2)}"]`); if (box) { box.hidden = r.value !== 'fix'; if (r.value === 'fix') box.querySelector('textarea').focus(); } }
  if (r.type === 'checkbox' && r.closest('.cks .ck')) { const box = r.closest('.ck'), cbs = [...box.querySelectorAll('.checks input')], cnt = box.querySelector('.ckcnt'); if (cnt) { const k = cbs.filter((x) => x.checked).length; cnt.textContent = `${k}/${cbs.length}`; cnt.classList.toggle('ok', k === cbs.length); } }
  if (r.type === 'checkbox' && r.closest('form[data-form=cumul]')) { const f = r.closest('form'); f.querySelector('[data-allneeded]').disabled = ![...f.querySelectorAll('.checks input')].every((x) => x.checked); }
  // 선택 항목만 다시 그림(글 입력란은 값만 저장 — 입력 중 다시 그리면 바로 누른 버튼이 사라짐)
  if (r.closest('form[data-form=scope]') && r.type === 'checkbox') { const f = r.closest('form'); S.scopeEdit = { ...nextTargets(S.scopeEdit, f), items: f.items.value }; return drawJob(); }
  if (r.closest('form[data-form=register]') && r.id !== 'tbSearch') { if (r.type === 'checkbox' || r.type === 'radio' || r.tagName === 'SELECT') syncNew(); else readNew(); }
});
document.addEventListener('input', (e) => {
  if (e.target.id === 'q') drawSearch();
});
document.addEventListener('click', async (e) => {
  if (!e.target.closest('.search')) $('#sres').hidden = true;
  if (e.target.closest('#sres a')) { $('#q').value = ''; $('#sres').hidden = true; }
  // 이북 선택 중 잠긴 콘텐츠는 해제 불가(체크박스는 disabled가 아니어서 제출 값에 그대로 포함)
  const lk = e.target.closest('input[data-lock]'); if (lk) { e.preventDefault(); return; }
  const b = e.target.closest('button');
  if (!b) return;
  if ('pickorg' in b.dataset) { S.org = b.dataset.pickorg; S.orgSet = true; store.set('um_org', S.org); store.set('um_org_set', '1'); drawTop(pathOf()); renderHome(); return askNameOnPick(); }
  if (b.dataset.stageundo) {
    const action = { type: 'undo', what: 'stage', jobId: S.detail.job.id, content: b.dataset.stageundo, expect: { round: Number(b.dataset.round), fp: b.dataset.fp } };
    return needName(() => { S.actOrg = '스퀘어네트'; S.lastLabel = null; S.flash = null; return doAct(action); });
  }
  if (b.dataset.undo) { const u = S.undo; S.undo = null; S.flash = null; $('#toast').className = 'toast'; if (u) { S.actOrg = u.org; return doPost('/api/act', { action: u.action }); } return; }
  if (b.id === 'me') return askName(S.org);
  if (b.id === 'nameCancel') { S.pending = null; S.pendingMemo = null; $('#dim').hidden = true; return; }
  if (b.dataset.task) return onTask(b.dataset.task);
  if ('ttab' in b.dataset) { S.taskTab = b.dataset.ttab; S.expand = false; return redraw(); }
  if (b.dataset.expand) { S.expand = !S.expand; return redraw(); }
  if (b.dataset.ftall) { S.ftAll = !S.ftAll; return renderHome(); }
  if (b.dataset.gadd) { readGoalForm(); const v = $('#gAddSel')?.value; if (v) S.gd.items.push({ jobId: v, stage: 'test', due: '', note: '' }); return drawAdmin(); }
  if (b.dataset.gdel != null) { readGoalForm(); S.gd.items.splice(Number(b.dataset.gdel), 1); return drawAdmin(); }
  // 보기용 HTML 테스트: 업체·블루가가 파일을 올린 것으로 처리 / 처음 상태로
  if (b.dataset.testup) { const [jobId, content] = b.dataset.testup.split('|'); S.actOrg = null; return doAct({ type: 'testUpload', jobId, content }); }
  if (b.dataset.testreset) { if (confirm('테스트로 처리한 내용을 모두 지우고 처음 상태로 돌릴까요?')) window.__resetTest(); return; }
  if (b.dataset.ignore) { S.actOrg = 'AI랩'; S.adLink = null; return doAct({ type: 'ignoreUnmatched', unmatchedId: b.dataset.ignore }); }
  if (b.dataset.link) { S.adLink = S.adLink === b.dataset.link ? null : b.dataset.link; return drawAdmin(); }
  if (b.dataset.additem) { const i = b.closest('form').querySelector('[name=newItem]'); if (!i.value.trim()) return; const id = S.open; await doAct({ type: 'addItem', jobId: b.dataset.additem, text: i.value }); return onTask(id); }
  if (b.dataset.toggle === 'assign') { $('#assignForm').hidden = !$('#assignForm').hidden; return; }
  if (b.dataset.adlogout) { try { await post('/api/admin/logout', {}); } catch {} S.admin.ok = false; S.ad = null; toast('관리자 모드 종료'); location.hash = '#/'; return; }
  if (b.dataset.scan) return doPost('/api/admin/scan', {});
  if (b.dataset.refetchM) return doPost('/api/admin/refetch', { failureId: b.dataset.refetchM });
  if (b.dataset.refetchF) return doPost('/api/admin/refetch', { fileId: b.dataset.refetchF });
  if (b.dataset.drivecheck) { try { S.adCheck = await post('/api/admin/check', {}); } catch (er) { S.adCheck = { ok: false, message: er.message }; } return drawAdmin(); }
  if (b.dataset.setedit) { S.adEdit = { key: b.dataset.setedit, step: 'edit' }; S.adErr = {}; return drawAdmin(); }
  if (b.dataset.setcancel) { S.adEdit = null; S.adErr = {}; return drawAdmin(); }
  if (b.dataset.setconfirm) return setConfirm(b.dataset.setconfirm);
  if (b.dataset.setsave) return setSave();
  if (b.dataset.sample) { if (b.dataset.sample === 'reset' && !confirm('테스트 데이터를 모두 지우고 샘플로 다시 만듭니다')) return; return doPost('/api/admin/sample', { type: b.dataset.sample }); }
  if (b.dataset.infoedit) { S.infoEdit = b.dataset.infoedit; S.infoErr = null; redrawPage(); $('.ibar.ed input')?.focus(); return; }
  if (b.dataset.infocancel) { S.infoEdit = null; S.infoErr = null; return redrawPage(); }
  if (b.dataset.scopeedit) { const j = S.detail.job; S.scopeEdit = { ebook: !!j.targets.ebook, digital: !!j.targets.digital, connecting: !!j.targets.connecting, beforeEb: j.targets.ebook ? { digital: false, connecting: false } : null, items: (j.newItems || []).join('\n') }; S.scopeErr = null; return drawJob(); }
  if (b.dataset.scopecancel) { S.scopeEdit = null; S.scopeErr = null; return drawJob(); }
  if (b.dataset.delmemo) {
    const jobId = S.detail.job.id, commentId = b.dataset.delmemo;
    return needName(async () => { S.lastLabel = null; S.actOrg = (isTeam(S.org) ? '편집팀' : S.org) || S.memoOrg || '편집팀'; const r = await doAct({ type: 'deleteComment', jobId, commentId }); if (r) offerUndo('메모 삭제됨', { type: 'restoreComment', jobId, commentId }, S.actOrg); });
  }
});
function setConfirm(key) {
  const s = S.ad.settings, v = (n) => $(`[name=set_${n}]`)?.value?.trim() ?? '';
  let value, fromText, toText, from;
  if (key === 'cycle') { value = v('cycle'); from = s.cycle; fromText = s.cycle; toText = value; }
  else if (key === 'addCycle') { value = v('addCycle'); from = null; fromText = '(추가)'; toText = value; if (!value) { S.adErr = { addCycle: '회차 이름을 입력하세요' }; return drawAdmin(); } }
  else if (key === 'jsonOwnerOrg') { value = v('jsonOwnerOrg'); from = s.jsonOwnerOrg; fromText = s.jsonOwnerOrg; toText = value; }
  else if (key === 'oneDrive') { value = { site: v('odSite'), root: v('odRoot') }; from = JSON.stringify(s.oneDrive || {}); fromText = `${s.oneDrive?.site || ''}${s.oneDrive?.root || ''}`; toText = `${value.site}${value.root}`; }
  if (fromText === toText) { S.adErr = { [key]: '바뀐 값이 없습니다' }; return drawAdmin(); }
  S.adEdit = { key, step: 'confirm', value, from, fromText, toText }; S.adErr = {}; drawAdmin();
}
async function setSave() {
  const ed = S.adEdit; if (!ed) return;
  try { await post('/api/admin/settings', { key: ed.key, value: ed.value, from: ed.from }); S.adEdit = null; toast('저장됨'); await rerender(); }
  catch (er) { S.adErr = { [ed.key]: er.message }; drawAdmin(); }
}
document.addEventListener('keydown', (e) => {
  if (e.key === '/' && !['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) { e.preventDefault(); $('#q').focus(); }
  if (e.key === 'Enter' && document.activeElement?.id === 'q') { const a = $('#sres a'); if (a) { location.hash = a.getAttribute('href'); $('#q').value = ''; $('#sres').hidden = true; } }
  if (e.key === 'Escape') { $('#sres').hidden = true; if (!$('#dim').hidden) { S.pending = null; $('#dim').hidden = true; } }
});

// ───────── 시작 ─────────
window.addEventListener('hashchange', route);
route();
setInterval(async () => {
  if (S.open || S.adEdit || document.hidden || !$('#dim').hidden || ['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) return;
  if (pathOf() === '/new' || pathOf().startsWith('/book/') || S.infoEdit || S.scopeEdit) return;
  try { await checkAdmin(); await rerender(); } catch {}
}, 15000);
