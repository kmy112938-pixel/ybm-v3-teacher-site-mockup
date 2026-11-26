// 업데이트 통합 관리 V1 — 도메인 엔진
// 저장된 사실(파일·전달·서버 반영·검수·확정 기록)만 보관하고,
// 콘텐츠 상태·담당 업무·확정 가능 여부는 매번 계산한다(파일이 바뀌면 영향받는 업무가 자동으로 다시 열림).

export const CONTENTS = ['ebook', 'digital', 'connecting'];
export const CONTENT_LABEL = { ebook: '이북', digital: '전자저작물', connecting: '커넥팅북' };
export const CONTENT_FOLDER = { ebook: '이북', digital: '전자저작물', connecting: '커넥팅북' };
export const ORGS = ['편집팀', '스퀘어네트', '블루가 이북', '블루가 커넥팅북', 'AI랩'];
export const SLOTS = {
  web_zip: { label: '웹버전 파일', folder: '웹버전' },
  download_zip: { label: '다운로드 파일', folder: '다운로드' },
  update_zip: { label: '업데이트 파일', folder: '업데이트ZIP' },
  update_json: { label: '업데이트 JSON', folder: '업데이트JSON' },
  admin_form: { label: '어드민 대량등록 양식', folder: '대량등록' },
  main: { label: '파일', folder: '' },
};
// 이북 내용을 반영해 만드는 파일(기준 이북 버전을 기록·검사하는 대상)
const EBOOK_BASED_SLOTS = new Set(['web_zip', 'download_zip', 'update_zip', 'main']);
// 처리자 이름이 꼭 필요한 동작(책임 기록). 이름은 입력값일 뿐 인증된 신원이 아님.
export const NAME_REQUIRED = new Set(['deliver', 'stage', 'comment', 'deleteComment', 'restoreComment', 'setTargets','review', 'finalize', 'prod', 'prodConfirm', 'sizeAck', 'cumulative', 'jsonAdd', 'jsonDeploy', 'linkUnmatched']);

export class UserError extends Error { constructor(m, data) { super(m); this.data = data || null; } }
// OneDrive 폴더 구조: {수정고시 회차}/{초등|중학|고등}/{교과서명}/{이북|전자저작물|커넥팅북}/…
export const DEFAULT_CYCLE = '2026년 12월 수정고시 최종파일';
export const LEVEL_FOLDER = { 초: '초등', 중: '중학', 고: '고등' };
// 과목 목록(학교급별 고정)
export const SUBJECTS = {
  초: ['영어', '수학', '사회', '음악', '체육', '보건', '실과', '정보'],
  중: ['영어', '수학', '기술가정', '정보', '체육', '음악', '한문', '보건', '진로와 직업', '선택'],
  고: ['영어', '수학', '정보', '체육', '음악', '한문', '보건'],
};

export function newDb() {
  return {
    schema: 1, seq: 0,
    settings: { jsonOwnerOrg: 'AI랩', cycle: DEFAULT_CYCLE, cycles: [DEFAULT_CYCLE], rootName: null },
    settingsLog: [],
    textbooks: [], jobs: [], files: [],
    unmatched: [], metaFailures: [],
    driveState: {}, handled: {},
    commonJson: { entries: [], deployments: [] },
    events: [], scanLog: [], lastScan: null,
    simulate: { metaFail: [], sizeUnknown: [] },
  };
}

export const nextId = (db, p) => `${p}${++db.seq}`;
const last = (a) => (a && a.length ? a[a.length - 1] : null);
const uniq = (a) => [...new Set(a)];
export const vnum = (v) => (v && /^V(\d+)$/.test(v) ? Number(v.slice(1)) : 0);

function actorOf(ctx) {
  const a = ctx.actor;
  if (!a || a.kind === 'system') return { kind: 'system', org: '시스템', name: null, verified: false };
  return { kind: 'person', org: a.org || null, name: (a.name || '').trim() || null, verified: false };
}

export function log(db, ctx, type, f = {}) {
  const ev = {
    id: nextId(db, 'ev'), at: ctx.now, type, actor: actorOf(ctx),
    jobId: f.jobId || null, content: f.content || null, round: f.round ?? null,
    text: f.text || '', data: f.data || null,
  };
  db.events.push(ev);
  return ev;
}

// ───────── 시간 (한국 시간 기준) ─────────
const KST = 9 * 3600e3;
export function kstDate(iso) { return new Date(new Date(iso).getTime() + KST).toISOString().slice(0, 10); }
export function weekStartKst(iso) {
  const k = new Date(new Date(iso).getTime() + KST);
  const dow = (k.getUTCDay() + 6) % 7; // 월=0
  return new Date(Date.UTC(k.getUTCFullYear(), k.getUTCMonth(), k.getUTCDate() - dow) - KST).toISOString();
}

// ───────── 조회 도우미 ─────────
export const tbOf = (db, job) => db.textbooks.find((t) => t.id === job.textbookId);
export const jobById = (db, id) => db.jobs.find((j) => j.id === id);
export function jobFolder(db, job) { const tb = tbOf(db, job); return `${job.folderKey}/${LEVEL_FOLDER[tb.level]}/${tb.title}`; }
export function contentPath(db, job, c, slot) {
  let p = `${jobFolder(db, job)}/${CONTENT_FOLDER[c]}`;
  if (c === 'digital' && slot && SLOTS[slot]?.folder) p += `/${SLOTS[slot].folder}`;
  return p;
}
export const curFiles = (db, job, c) => db.files.filter((f) => f.jobId === job.id && f.content === c && !f.supersededBy);
const roundHasFiles = (db, job, c) => db.files.some((f) => f.jobId === job.id && f.content === c && f.round === job.rounds[c]);
const roundHasProgress = (job, c) => {
  const r = job.rounds[c];
  return job.staging.some((s) => s.content === c && s.round === r) || job.reviews.some((x) => x.content === c && x.round === r);
};
export const fp = (db, job, c) => curFiles(db, job, c).map((f) => f.id).sort().join(',');
export function jobFp(db, job) {
  return CONTENTS.filter((c) => job.targets[c]).map((c) => `${c}:${fp(db, job, c)}`).join('|') + `|eb:${job.ebookRev || 0}`;
}
// 검수에서 '수정 필요'로 남긴 요청이면 누가·언제 남겼는지(화면에 기록임을 표시)
const reqOf = (ri, reason) => (ri?.reason === '검수 수정 필요' && /^수정 요청: /.test(reason || '') ? { by: ri.by || '', at: ri.at } : null);
export function roundInfo(job, c) {
  return [...job.roundLog].reverse().find((x) => x.content === c && x.round === job.rounds[c]) || null;
}
export function slotLabel(c, slot) { return c === 'digital' ? SLOTS[slot]?.label || slot : CONTENT_LABEL[c] + ' 파일'; }
export function targetsLabel(t) { return CONTENTS.filter((c) => t[c]).map((c) => CONTENT_LABEL[c]); }

// ───────── 수정 대상 규칙 ─────────
export function normalizeTargets(sel = {}) {
  if (sel.ebook) return { ebook: true, digital: true, connecting: true };
  return { ebook: false, digital: !!sel.digital, connecting: !!sel.connecting };
}
export function requiredSlots(db, job) {
  if (!job.targets.digital) return [];
  if (job.kind === '신규') return ['web_zip', 'download_zip', 'admin_form'];
  const s = ['web_zip', 'download_zip', 'update_zip'];
  if (tbOf(db, job).approval === '검정') s.push('update_json');
  return s;
}
export function missingSlots(db, job) {
  const have = new Set(curFiles(db, job, 'digital').map((f) => f.slot));
  return requiredSlots(db, job).filter((s) => !have.has(s));
}
// 파일 정보 조회가 실패 중인 전자저작물 칸(파일은 있을 수 있으므로 누락으로 판정하지 않음)
export function metaPendingSlots(db, job) {
  if (!job.targets.digital) return [];
  return requiredSlots(db, job).filter((slot) => {
    const folder = contentPath(db, job, 'digital', slot) + '/';
    return db.metaFailures.some((m) => !m.resolvedAt && m.path.startsWith(folder));
  });
}
export function baseMismatch(db, job, c) {
  if (!job.targets.ebook || c === 'ebook') return [];
  return curFiles(db, job, c).filter((f) => EBOOK_BASED_SLOTS.has(f.slot) && f.baseEbookRev !== job.ebookRev);
}

// ───────── 회차 ─────────
function startRound(db, ctx, job, c, reason, note) {
  job.rounds[c] += 1;
  job.roundLog.push({ content: c, round: job.rounds[c], at: ctx.now, reason, note: note || '', by: ctx.actor?.name || '' });
  log(db, ctx, 'round_started', { jobId: job.id, content: c, round: job.rounds[c], text: `${CONTENT_LABEL[c]} ${job.rounds[c]}회차 · ${reason}` });
}

// ───────── 파일 등록 (자동 감지·수동 연결 공통) ─────────
export function registerFile(db, ctx, job, content, slot, item, source = 'auto') {
  // 서버 반영·검수가 진행된 회차에서 실제 파일이 바뀌면 새 회차(재반영·재검수)
  if (roundHasProgress(job, content)) startRound(db, ctx, job, content, '파일 변경');
  const prev = curFiles(db, job, content).find((f) => f.slot === slot);
  const f = {
    id: nextId(db, 'f'), jobId: job.id, content, slot, round: job.rounds[content],
    driveId: item.driveId, path: item.path, name: item.name, size: item.size ?? null,
    modifiedAt: item.modifiedAt || null, versionKey: item.versionKey || null,
    registeredAt: ctx.now, source, supersededBy: null, prevId: prev?.id || null, baseEbookRev: null,
  };
  if (job.targets.ebook && content !== 'ebook' && EBOOK_BASED_SLOTS.has(slot)) {
    if (content === 'digital') { const d = last(live(job.deliveries)); f.baseEbookRev = d ? d.ebookRev : job.ebookRev || null; }
    else f.baseEbookRev = job.ebookRev || null;
  }
  if (prev) prev.supersededBy = f.id;
  db.files.push(f);
  log(db, ctx, 'file_registered', {
    jobId: job.id, content, round: f.round,
    text: `${slotLabel(content, slot)} ${prev ? '변경 등록' : '등록'} · ${f.name}`,
    data: { fileId: f.id, path: f.path, size: f.size, source },
  });
  return f;
}

// 이북 새 파일이 등록되면(한 번의 조회 묶음당 1회) 이북 차수를 올리고, 진행 중이던 연계 콘텐츠를 재작업으로 돌림
export function ebookUpdated(db, ctx, job) {
  job.ebookRev = (job.ebookRev || 0) + 1;
  log(db, ctx, 'ebook_rev', { jobId: job.id, content: 'ebook', text: `이북 수정본 ${job.ebookRev} 등록` });
  if (job.ebookRev > 1) {
    for (const c of ['digital', 'connecting']) {
      if (job.targets[c] && (roundHasFiles(db, job, c) || roundHasProgress(job, c))) startRound(db, ctx, job, c, '이북 재수정', `이북 수정본 ${job.ebookRev} 기준으로 다시 반영`);
    }
  }
}

// ───────── 유효성 판정 ─────────
export function stagingValid(db, job, c) {
  const r = job.rounds[c], p = fp(db, job, c);
  return job.staging.some((s) => !s.cancelled && s.content === c && s.round === r && s.fp === p);
}
export function reviewOf(db, job, c) {
  const r = job.rounds[c];
  const rv = [...job.reviews].reverse().find((x) => x.content === c && x.round === r);
  return rv ? { ...rv, valid: rv.fp === fp(db, job, c) } : null;
}
export const reviewOk = (db, job, c) => { const r = reviewOf(db, job, c); return !!(r && r.valid && r.result === 'ok'); };
export const live = (a) => (a || []).filter((x) => !x.cancelled);
export const deliveryValid = (job) => { const d = last(live(job.deliveries)); return !!d && d.ebookRev === job.ebookRev; };

export function versionHistory(db, job) {
  return [...(tbOf(db, job).versions || [])].sort((a, b) => vnum(a.version) - vnum(b.version));
}
export function sizeCheck(db, job) {
  if (job.kind !== '수정' || !job.targets.digital) return { state: 'na' };
  const uz = curFiles(db, job, 'digital').find((f) => f.slot === 'update_zip');
  if (!uz) return { state: 'nofile' };
  const prev = last(versionHistory(db, job).filter((v) => vnum(v.version) < vnum(job.version) && v.zipSize != null));
  if (!prev) return { state: 'noprev', file: uz };
  if (uz.size == null) return { state: 'unknown', file: uz, prev };
  if (uz.size >= prev.zipSize) return { state: 'ok', file: uz, prev, diff: uz.size - prev.zipSize };
  const diff = prev.zipSize - uz.size;
  const pct = Math.round((diff / prev.zipSize) * 1000) / 10;
  const ack = [...job.sizeAcks].reverse().find((a) => a.fileId === uz.id) || null;
  return { state: ack ? 'acked' : 'decrease', file: uz, prev, diff, pct, ack };
}
export function cumulativeItems(db, job) {
  const inherited = [];
  for (const v of versionHistory(db, job)) if (vnum(v.version) < vnum(job.version)) for (const t of v.items || []) inherited.push({ version: v.version, text: t });
  return { inherited, added: (job.newItems || []).map((t) => ({ version: job.version, text: t })) };
}
export function cumulativeCheck(db, job) {
  if (job.kind !== '수정' || !job.targets.digital) return { state: 'na' };
  const uz = curFiles(db, job, 'digital').find((f) => f.slot === 'update_zip');
  if (!uz) return { state: 'nofile' };
  const c = [...job.cumulChecks].reverse().find((x) => x.fileId === uz.id);
  return c ? { state: 'done', check: c, file: uz } : { state: 'pending', file: uz };
}
export const jsonNeeded = (db, job) => job.kind === '수정' && job.targets.digital && tbOf(db, job).approval === '인정';
export const jsonEntry = (db, job) => db.commonJson.entries.find((e) => e.jobId === job.id && e.version === job.version) || null;
export function jsonState(db, job) {
  if (!jsonNeeded(db, job)) return 'na';
  const e = jsonEntry(db, job);
  return !e ? 'none' : e.deployedAt ? 'deployed' : 'added';
}
export const finalizeValid = (db, job) => { const f = last(job.finalizations); return !!f && f.fp === jobFp(db, job); };
export const prodValid = (db, job) => { const p = last(live(job.prods)); return finalizeValid(db, job) && !!p && p.fp === jobFp(db, job); };

export function finalizeGate(db, job) {
  const t = job.targets, items = [];
  for (const c of CONTENTS) if (t[c]) items.push({ key: 'review_' + c, label: `${CONTENT_LABEL[c]} 검수 완료`, ok: reviewOk(db, job, c) });
  if (t.ebook) {
    const mm = [...baseMismatch(db, job, 'digital'), ...baseMismatch(db, job, 'connecting')];
    const conn = curFiles(db, job, 'connecting').length === 0;
    items.push({
      key: 'base', label: `기준 이북 일치 (최신 수정본 ${job.ebookRev || 0})`, ok: mm.length === 0 && !conn && (job.ebookRev || 0) > 0,
      fix: mm.length ? `${uniq(mm.map((f) => CONTENT_LABEL[f.content])).join('·')}이(가) 이전 이북 기준입니다. 최신 이북으로 다시 반영하세요` : '',
    });
  }
  if (t.digital) { const m = missingSlots(db, job), pd = metaPendingSlots(db, job), real = m.filter((x) => !pd.includes(x)); items.push({ key: 'files', label: '필수 파일 등록', ok: !m.length, fix: real.length ? '누락: ' + real.map((x) => SLOTS[x].label).join(', ') : pd.length ? '파일 정보 확인 중' : '' }); }
  if (jsonNeeded(db, job)) { const s = jsonState(db, job); items.push({ key: 'json', label: 'bookUpdate.json 반영', ok: s === 'deployed', fix: s === 'none' ? '공통 JSON 항목 추가 필요' : s === 'added' ? '공통 JSON 서버 반영 필요' : '' }); }
  const cc = cumulativeCheck(db, job);
  if (cc.state !== 'na') items.push({ key: 'cumul', label: '누적 수정 반영 확인', ok: cc.state === 'done', fix: cc.state === 'nofile' ? '업데이트 파일 등록 후 확인' : '누적 수정 항목을 확인하세요' });
  const sc = sizeCheck(db, job);
  if (sc.state === 'decrease' || sc.state === 'acked') items.push({ key: 'size', label: '업데이트 파일 용량 감소 확인', ok: sc.state === 'acked', fix: sc.state === 'decrease' ? `이전 ${sc.prev.version} 대비 ${sc.pct}% 감소 · 확인 사유 기록 필요` : '' });
  return { ok: items.every((i) => i.ok), items };
}

// ───────── 업무 도출 ─────────
export function derive(db, job, now) {
  const tb = tbOf(db, job), t = job.targets;
  const tasks = [], issues = [], contents = {};
  const overdue = !!job.due && !job.closedAt && job.due < kstDate(now);
  const add = (o) => {
    const orgs = o.orgs || [o.org];
    tasks.push({
      id: [job.id, o.kind, o.content || '', o.round ?? ''].join(':'), jobId: job.id, textbook: tb.title,
      assignee: orgs.includes('편집팀') ? job.assignees['편집팀'] || null : null,
      overdue, issue: false, wait: false, ...o, orgs,
    });
  };
  const path = (c, s) => contentPath(db, job, c, s);
  const gate = finalizeGate(db, job);

  if (job.closedAt) {
    for (const c of CONTENTS) if (t[c]) contents[c] = { status: '완료', step: '운영 반영 완료', round: job.rounds[c] };
    return pack();
  }
  const hasEb = t.ebook && curFiles(db, job, 'ebook').length > 0;

  // 이북
  if (t.ebook) {
    const r = job.rounds.ebook, ri = roundInfo(job, 'ebook'), fix = r > 1;
    if (!roundHasFiles(db, job, 'ebook')) {
      contents.ebook = { status: fix ? '수정 필요' : '진행 중', step: '블루가 이북 수정' };
      add({ kind: 'ebook_upload', org: '블루가 이북', content: 'ebook', round: r, wait: true, label: fix ? '이북 다시 고쳐서 OneDrive에 올리기' : '수정한 이북 OneDrive에 올리기', req: reqOf(ri, fix && ri?.note ? `수정 요청: ${ri.note}` : ''), reason: fix && ri?.note ? `수정 요청: ${ri.note}` : '', path: path('ebook') });
    } else if (reviewOk(db, job, 'ebook')) contents.ebook = { status: '완료', step: '검수 완료' };
    else contents.ebook = { status: '진행 중', step: '전자저작물 반영 후 함께 검수' };
  }

  // 전자저작물
  if (t.digital) {
    const r = job.rounds.digital, ri = roundInfo(job, 'digital'), fix = r > 1;
    const allMiss = missingSlots(db, job), pend = metaPendingSlots(db, job), mm = baseMismatch(db, job, 'digital');
    const miss = allMiss.filter((x) => !pend.includes(x));
    const any = curFiles(db, job, 'digital').length > 0;
    const set = (status, step) => (contents.digital = { status, step });
    if (t.ebook && !hasEb) set('대기', '이북 수정 대기');
    else if (t.ebook && !deliveryValid(job)) {
      const re = job.deliveries.length > 0;
      set(re ? '수정 필요' : '진행 중', '수정 이북 업체 전달');
      add({ kind: 'deliver', org: '편집팀', content: 'digital', round: job.ebookRev, label: re ? '새 수정 이북 업체에 다시 보내기' : '수정 이북 업체에 보내기', button: '전달 완료', issue: false, reason: re ? `이북 수정본 ${job.ebookRev} 등록` : '', path: path('ebook') });
    } else if (allMiss.length || mm.length || !roundHasFiles(db, job, 'digital')) {
      const partial = any && miss.length > 0;
      let reason = '';
      if (mm.length) reason = `이전 이북 기준 파일: ${mm.map((f) => SLOTS[f.slot].label).join(', ')}`;
      else if (partial) reason = `누락: ${miss.map((s) => SLOTS[s].label).join(', ')}`;
      else if (pend.length) reason = `파일 정보 확인 중: ${pend.map((x) => SLOTS[x].label).join(', ')}`;
      else if (fix && ri?.note) reason = `수정 요청: ${ri.note}`;
      set(fix || mm.length ? '수정 필요' : '진행 중', fix ? '업체 재작업' : '업체 제작');
      add({ kind: 'register', org: '편집팀', content: 'digital', round: r, wait: true, issue: partial || mm.length > 0, label: fix || mm.length ? '업체 수정본 받아서 OneDrive에 올리기' : '업체 결과물 받아서 OneDrive에 올리기', reason, req: reqOf(ri, reason), path: path('digital'), missing: miss });
      if (partial) issues.push({ kind: 'missing', content: 'digital', text: `필수 파일 누락: ${miss.map((s) => SLOTS[s].label).join(', ')}`, action: '해당 폴더에 올리면 자동 반영됩니다' });
      if (mm.length) issues.push({ kind: 'base', content: 'digital', text: `기준 이북 불일치: ${mm.map((f) => SLOTS[f.slot].label).join(', ')}이(가) 이북 수정본 ${mm[0].baseEbookRev || '?'} 기준`, action: `이북 수정본 ${job.ebookRev} 반영본을 등록하세요` });
    } else if (!stagingValid(db, job, 'digital')) {
      set(fix ? '수정 필요' : '진행 중', '테스트 서버 업로드');
      add({ kind: 'stage', org: '스퀘어네트', content: 'digital', round: r, label: '전자저작물 테스트 서버에 올리기', button: '업로드 완료', path: path('digital') });
    } else if (jsonNeeded(db, job) && jsonState(db, job) !== 'deployed') {
      const js = jsonState(db, job);
      set('진행 중', 'bookUpdate.json 반영');
      add({ kind: js === 'none' ? 'json_add' : 'json_deploy', org: db.settings.jsonOwnerOrg, content: 'digital', round: r, label: js === 'none' ? 'bookUpdate.json에 항목 추가하기' : 'bookUpdate.json 서버에 반영하기', button: js === 'none' ? '항목 추가' : '반영 완료' });
    } else {
      const needEb = t.ebook && roundHasFiles(db, job, 'ebook') && !reviewOk(db, job, 'ebook');
      const needDg = !reviewOk(db, job, 'digital');
      if (needDg || needEb) {
        const list = [needEb && 'ebook', needDg && 'digital'].filter(Boolean);
        set(needDg ? '검수 필요' : '완료', needDg ? '편집팀 검수' : '검수 완료');
        if (needEb) contents.ebook = { status: '검수 필요', step: '전자저작물과 함께 검수' };
        add({ kind: 'review', org: '편집팀', content: 'digital', round: r, label: list.map((c) => CONTENT_LABEL[c]).join('·') + ' 검수하기', button: '검수', reviewContents: list });
      } else set('완료', '검수 완료');
    }
    if (job.kind === '수정') {
      const sc = sizeCheck(db, job);
      if (sc.state === 'decrease') add({ kind: 'size', org: '편집팀', content: 'digital', round: sc.file.id, issue: true, label: '업데이트 파일 용량이 줄어든 이유 확인', button: '확인', reason: `업데이트 파일이 이전 ${sc.prev.version}보다 ${sc.pct}% 작음` });
      if (sc.state === 'unknown') add({ kind: 'size_unknown', orgs: ['AI랩'], content: 'digital', round: sc.file.id, issue: true, label: '업데이트 파일 용량 다시 읽기', button: '다시 읽기', reason: '용량을 못 읽음', fileId: sc.file.id });
      const cc = cumulativeCheck(db, job);
      if (cc.state === 'pending') add({ kind: 'cumul', org: '편집팀', content: 'digital', round: cc.file.id, label: '이전 수정 내용이 들어갔는지 확인', button: '확인' });
    }
  }

  // 커넥팅북
  if (t.connecting) {
    const r = job.rounds.connecting, ri = roundInfo(job, 'connecting'), fix = r > 1;
    const set = (status, step) => (contents.connecting = { status, step });
    if (t.ebook && !hasEb) set('대기', '이북 수정 대기');
    else if (!roundHasFiles(db, job, 'connecting') || baseMismatch(db, job, 'connecting').length) {
      let reason = t.ebook ? `기준: 이북 수정본 ${job.ebookRev}` : '';
      if (ri?.reason === '이북 재수정') reason = `이북 수정본 ${job.ebookRev} 기준으로 다시 수정`;
      else if (fix && ri?.note) reason = `수정 요청: ${ri.note}`;
      set(fix ? '수정 필요' : '진행 중', '블루가 커넥팅북 수정');
      add({ kind: 'conn_upload', org: '블루가 커넥팅북', content: 'connecting', round: r, wait: true, label: fix ? '커넥팅북 다시 고쳐서 OneDrive에 올리기' : '커넥팅북 수정본 OneDrive에 올리기', reason, req: reqOf(ri, reason), path: path('connecting') });
    } else if (!stagingValid(db, job, 'connecting')) {
      set(fix ? '수정 필요' : '진행 중', '테스트 서버 반영');
      add({ kind: 'stage', org: '스퀘어네트', content: 'connecting', round: r, label: '커넥팅북 테스트 서버에 올리기', button: '업로드 완료', path: path('connecting') });
    } else if (!reviewOk(db, job, 'connecting')) {
      set('검수 필요', '편집팀 검수');
      add({ kind: 'review', org: '편집팀', content: 'connecting', round: r, label: '커넥팅북 검수하기', button: '검수', reviewContents: ['connecting'] });
    } else set('완료', '검수 완료');
  }

  // 최종 확정 → 운영 반영 → 운영 확인
  const allRev = CONTENTS.filter((c) => t[c]).every((c) => reviewOk(db, job, c));
  const fv = finalizeValid(db, job), pv = prodValid(db, job);
  if (job.finalizations.length && !fv) issues.push({ kind: 'refinalize', text: '확정 후 파일이 바뀌어 다시 검수·확정해야 합니다', action: '변경된 콘텐츠를 다시 검수한 뒤 재확정하세요' });
  if (allRev) {
    if (!fv) {
      const bad = gate.items.filter((i) => !i.ok);
      add({ kind: 'finalize', org: '편집팀', round: job.finalizations.length + 1, label: '최종 확정하기', button: '최종 확정', issue: bad.length > 0, blocked: bad.length > 0, reason: bad.length ? '확정 불가: ' + bad.map((i) => i.label).join(', ') : '' });
    } else if (!pv) add({ kind: 'prod', org: '스퀘어네트', round: job.finalizations.length, label: '운영 서버에 반영하기', button: '반영 완료' });
    else add({ kind: 'prod_confirm', org: '편집팀', round: job.prods.length, label: '운영 서버 반영 결과 확인', button: '확인 완료' });
  }
  if (!job.assignees['편집팀']) add({ kind: 'assign', orgs: ['AI랩'], issue: true, label: '편집팀 담당자 정하기', button: '지정', reason: '담당자 없음' });

  // 이 작업 폴더의 메타데이터 조회 실패
  const folder = jobFolder(db, job) + '/';
  for (const m of db.metaFailures) if (!m.resolvedAt && m.path.startsWith(folder)) {
    add({ kind: 'meta', orgs: ['AI랩'], round: m.id, issue: true, label: '파일 정보 다시 읽기', button: '다시 읽기', reason: `파일 정보를 못 읽음 · ${m.name}`, failureId: m.id });
  }
  return pack();

  function pack() {
    for (const x of tasks) x.priority = x.issue ? 1 : x.overdue ? 2 : x.wait ? 4 : 3;
    tasks.sort((a, b) => a.priority - b.priority);
    const lead = tasks.find((x) => !x.wait) || tasks[0];
    return {
      job, tb, contents, tasks, issues, gate, overdue,
      done: !!job.closedAt, finalized: !!job.closedAt || finalizeValid(db, job), prodDone: !!job.closedAt || prodValid(db, job),
      stage: job.closedAt ? '완료' : lead ? lead.label : '대기',
      orgs: uniq(tasks.flatMap((x) => x.orgs)),
      attention: tasks.some((x) => x.issue) || issues.length > 0,
    };
  }
}

// 작업과 연결되지 않은 파일(식별 실패 등)도 담당 업무로 노출
export function globalTasks(db) {
  const tasks = [];
  for (const u of db.unmatched) if (!u.resolved) {
    const orgs = ['AI랩'];
    tasks.push({ id: `U:${u.id}`, kind: 'unmatched', orgs, jobId: u.jobId || null, textbook: u.textbookTitle || '교과서 모름', label: '파일을 맞는 작업에 연결', button: '연결', reason: `${u.reason} · ${u.name}`, issue: true, priority: 1, unmatchedId: u.id });
  }
  for (const m of db.metaFailures) if (!m.resolvedAt && !m.jobId) {
    tasks.push({ id: `M:${m.id}`, kind: 'meta', orgs: ['AI랩'], textbook: '교과서 모름', label: '파일 정보 다시 읽기', button: '다시 읽기', reason: `파일 정보를 못 읽음 · ${m.name}`, issue: true, priority: 1, failureId: m.id });
  }
  return tasks;
}

export function allTasks(db, now) {
  const derived = db.jobs.map((j) => derive(db, j, now));
  const tasks = [...globalTasks(db), ...derived.flatMap((d) => d.tasks)];
  tasks.sort((a, b) => a.priority - b.priority);
  return { derived, tasks };
}

// ───────── 금주 진행사항 ─────────
const RECENT_TYPES = new Set(['job_created', 'file_registered', 'file_linked', 'delivered', 'staged', 'reviewed', 'json_added', 'json_deployed', 'finalized', 'prod_done', 'prod_confirmed', 'size_ack', 'cumul_checked']);
export function weekly(db, now, tasks) {
  const from = weekStartKst(now);
  const evs = db.events.filter((e) => e.at >= from && e.at <= now);
  const distinct = (type) => new Set(evs.filter((e) => e.type === type).map((e) => `${e.jobId}|${e.content}|${e.round}`)).size;
  const recent = db.events.filter((e) => RECENT_TYPES.has(e.type)).slice(-10).reverse().map((e) => {
    const j = e.jobId && jobById(db, e.jobId);
    return { at: e.at, text: e.text, org: e.actor.kind === 'system' ? '자동' : e.actor.org, textbook: j ? tbOf(db, j).title : '', jobId: e.jobId, content: e.content };
  });
  const to = new Date(new Date(from).getTime() + 7 * 864e5 - 1).toISOString();
  const inWeek = (at) => at >= from && at <= now;
  // 단위를 섞지 않음: 신규 등록·운영 반영 = 작업 수 / 서버 반영·검수 = 콘텐츠·회차 수(같은 회차 반복은 1건, 취소분 제외)
  const stagedKeys = new Set(db.jobs.flatMap((j) => j.staging.filter((s) => !s.cancelled && inWeek(s.at)).map((s) => `${j.id}|${s.content}|${s.round}`)));
  const prodJobs = new Set(db.jobs.filter((j) => live(j.prods).some((p) => inWeek(p.at))).map((j) => j.id));
  return {
    from, to,
    created: new Set(evs.filter((e) => e.type === 'job_created').map((e) => e.jobId)).size,
    staged: stagedKeys.size, reviewed: distinct('reviewed'), prod: prodJobs.size,
    reviewWaiting: tasks.filter((x) => x.kind === 'review').reduce((n, x) => n + x.reviewContents.length, 0),
    recent,
  };
}

// ───────── 작업 흐름(상세 화면) ─────────
export function flow(db, job) {
  const t = job.targets, lanes = [];
  const S = (label, done, org) => ({ label, done, org });
  if (t.ebook) lanes.push({ content: 'ebook', steps: [S('수정 이북 업로드', roundHasFiles(db, job, 'ebook'), '블루가 이북'), S('전자저작물과 함께 검수', reviewOk(db, job, 'ebook'), '편집팀')] });
  if (t.digital) {
    const st = [];
    if (t.ebook) st.push(S('수정 이북 업체 전달', deliveryValid(job), '편집팀'));
    st.push(S('업체 제작 → OneDrive 등록', roundHasFiles(db, job, 'digital') && !missingSlots(db, job).length && !baseMismatch(db, job, 'digital').length, '편집팀'));
    st.push(S('테스트 서버 업로드', stagingValid(db, job, 'digital'), '스퀘어네트'));
    if (jsonNeeded(db, job)) st.push(S('bookUpdate.json 반영', jsonState(db, job) === 'deployed', db.settings.jsonOwnerOrg));
    st.push(S('검수', reviewOk(db, job, 'digital'), '편집팀'));
    lanes.push({ content: 'digital', steps: st });
  }
  if (t.connecting) lanes.push({ content: 'connecting', steps: [
    S('수정본 업로드', roundHasFiles(db, job, 'connecting') && !baseMismatch(db, job, 'connecting').length, '블루가 커넥팅북'),
    S('테스트 서버 반영', stagingValid(db, job, 'connecting'), '스퀘어네트'),
    S('검수', reviewOk(db, job, 'connecting'), '편집팀'),
  ] });
  const fin = [S('최종 확정', !!job.closedAt || finalizeValid(db, job), '편집팀'), S('운영 서버 반영', !!job.closedAt || prodValid(db, job), '스퀘어네트'), S('운영 결과 확인', !!job.closedAt, '편집팀')];
  if (job.closedAt) for (const l of lanes) for (const s of l.steps) s.done = true;
  return { lanes, fin };
}

// ───────── 작업 등록 ─────────
// 교과서 이력: 완료 버전 · 진행 중 작업 · 지난 작업(버전 배열만으로 신규 판단하지 않음)
export function textbookHistory(db, tb) {
  const jobs = db.jobs.filter((j) => j.textbookId === tb.id);
  return { versions: tb.versions.length, active: jobs.filter((j) => !j.closedAt), jobs: jobs.length, any: tb.versions.length > 0 || jobs.length > 0 };
}
// 처리가 시작된 작업인지(파일 등록·전달·서버 반영·검수·확정 중 하나라도)
export function jobHasProgress(db, job) {
  return db.files.some((f) => f.jobId === job.id) || job.deliveries.length > 0 || job.staging.length > 0 || job.reviews.length > 0 || job.finalizations.length > 0 || (job.cumulChecks || []).length > 0;
}
// 교과서 현재 적용 정보(쇄차·다운로드 버전·업데이트 버전·최종수정일·저자) + 편집팀 담당자. 변경 전후 기록
export const INFO_FIELDS = { author: '저자', curriculum: '개정 시기', vendor: '전자저작물 제작 업체', printRun: '쇄차', downloadVersion: '전자저작물 다운로드', updateVersion: '전자저작물 업데이트 파일', lastModified: '최종수정일' };
export function setTextbookInfo(db, ctx, a) {
  const tb = db.textbooks.find((t) => t.id === a.textbookId);
  if (!tb) throw new UserError('교과서를 찾을 수 없습니다');
  if (!(ctx.actor?.name || '').trim()) throw new UserError('처리자 이름을 입력하세요');
  const by = { org: ctx.actor?.org || null, name: ctx.actor.name.trim() };
  const cur = tb.info || {}, next = {};
  for (const k of Object.keys(INFO_FIELDS)) {
    let v = String(a.info?.[k] ?? cur[k] ?? '').trim();
    if (v.length > 50) throw new UserError(`${INFO_FIELDS[k]}은(는) 50자까지 쓸 수 있어요`, { field: k });
    if (k === 'printRun' && /^\d+$/.test(v)) v += '쇄';
    if (k === 'lastModified' && v && !/^\d{4}-\d{2}-\d{2}$/.test(v)) throw new UserError('최종수정일 형식을 확인하세요', { field: k });
    next[k] = v;
  }
  const changed = Object.keys(INFO_FIELDS).filter((k) => (cur[k] || '') !== next[k]);
  if (changed.length) {
    tb.info = next;
    tb.infoLog = [...(tb.infoLog || []), { at: ctx.now, by, changes: changed.map((k) => ({ key: k, from: cur[k] || '', to: next[k] })) }];
  }
  // 편집팀 담당자: 진행 중 작업이 있으면 그 작업에 지정, 없으면 다음 작업 기본값
  const editor = a.editor === undefined ? null : String(a.editor).trim();
  if (editor !== null) {
    const active = db.jobs.filter((j) => j.textbookId === tb.id && !j.closedAt);
    for (const j of active) if (editor && j.assignees['편집팀'] !== editor) act(db, ctx, { type: 'assign', jobId: j.id, org: '편집팀', name: editor });
    if (editor !== (tb.defaultEditor || '')) tb.defaultEditor = editor;
  }
  return tb;
}
export function nextVersion(db, tb) {
  const used = [...tb.versions.map((v) => vnum(v.version)), ...db.jobs.filter((j) => j.textbookId === tb.id).map((j) => vnum(j.version))];
  return 'V' + (used.length ? Math.max(...used) + 1 : 1);
}
export function createJob(db, ctx, input) {
  let tb = input.textbookId ? db.textbooks.find((x) => x.id === input.textbookId) : null;
  let created = false;
  const F = (field, msg, extra) => new UserError(msg, { field, ...extra });
  if (input.textbookId && !tb) throw F('textbook', '교과서를 찾을 수 없습니다');
  if (!tb) {
    const n = input.textbook || {};
    if (!input.textbook) throw F('textbook', '교과서를 선택하세요');
    const MSG = { level: '학교급을 선택하세요', subject: '과목을 선택하세요', title: '교과서명을 입력하세요', code: '식별번호를 입력하세요', approval: '검정·인정을 선택하세요' };
    for (const k of ['level', 'subject', 'title', 'code', 'approval']) if (!String(n[k] || '').trim()) throw F(k, MSG[k]);
    if (!LEVEL_FOLDER[n.level]) throw F('level', MSG.level);
    if (!SUBJECTS[n.level].includes(n.subject.trim())) throw F('subject', '과목을 목록에서 선택하세요');
    if (!['검정', '인정'].includes(n.approval)) throw F('approval', MSG.approval);
    if (/[\/:*?"<>|]/.test(n.title)) throw F('title', '교과서명에 폴더 이름으로 쓸 수 없는 문자가 있습니다');
    if (db.textbooks.some((x) => x.title === n.title.trim() && x.level === n.level)) throw F('title', '같은 이름의 교과서가 있습니다. 검색해서 선택하세요');
    const code = n.code.trim();
    if (!/^[A-Za-z0-9-]+$/.test(code)) throw F('code', '식별번호는 영문·숫자·하이픈만 사용할 수 있습니다');
    if (db.textbooks.some((x) => x.code === code)) throw F('code', '이미 등록된 식별번호입니다. 검색해서 선택하세요');
    tb = { id: nextId(db, 'tb'), code, level: n.level.trim(), subject: n.subject.trim(), title: n.title.trim(), approval: n.approval, versions: [] };
    created = true;
  }
  // 이북을 고르면 전자저작물·커넥팅북도 반드시 함께(화면 값과 관계없이 서버에서 다시 맞춤)
  const targets = normalizeTargets(input.targets);
  if (!CONTENTS.some((c) => targets[c])) throw F('targets', '수정 대상을 선택하세요');
  // 신규·수정 판단: 버전 이력 + 이 교과서의 기존 작업(진행 중 포함)
  const hist = textbookHistory(db, tb);
  const kind = input.kind || (hist.any ? '수정' : '신규');
  if (!['신규', '수정'].includes(kind)) throw F('kind', '구분을 선택하세요');
  if (kind === '신규' && hist.any) throw F('kind', '이전 버전 또는 진행 이력이 있는 교과서입니다. 기존 교과서 수정으로 등록하세요');
  // 업무 폴더 = 수정고시 회차 폴더. 업데이트 버전(V3 등)은 관리 페이지 안에서만 사용
  const folderKey = String(input.cycle || db.settings.cycle || '').trim();
  if (!folderKey) throw F('cycle', '수정고시 회차를 선택하세요');
  if (/[\/:*?"<>|]/.test(folderKey)) throw F('cycle', '회차 이름에 폴더 이름으로 쓸 수 없는 문자가 있습니다');
  // 같은 교과서·같은 회차의 진행 중 작업만 중복으로 막음(같은 OneDrive 폴더를 쓰므로). 다른 회차의 새 버전은 등록 가능
  const dup = hist.active.find((j) => j.folderKey === folderKey);
  if (dup) throw F('textbook', `이 교과서는 '${folderKey}' 작업이 이미 진행 중입니다`, { jobId: dup.id });
  if (input.due && !/^\d{4}-\d{2}-\d{2}$/.test(input.due)) throw F('due', '기한 형식을 확인하세요');
  if (created) db.textbooks.push(tb);
  const version = targets.digital ? nextVersion(db, tb) : null;
  const prevJob = last(db.jobs.filter((j) => j.textbookId === tb.id));
  const assignee = (input.assignee || '').trim() || tb.defaultEditor || prevJob?.assignees['편집팀'] || '';
  const job = {
    id: nextId(db, 'J'), textbookId: tb.id, kind, version, folderKey, targets, selected: { ...targets },
    due: input.due || null, assignees: { 편집팀: assignee }, assigneeLog: [],
    newItems: (input.newItems || []).map((s) => String(s).trim()).filter(Boolean),
    createdAt: ctx.now, rounds: { ebook: 1, digital: 1, connecting: 1 }, roundLog: [], ebookRev: 0,
    deliveries: [], staging: [], reviews: [], cumulChecks: [], sizeAcks: [], finalizations: [], prods: [], prodConfirms: [], closedAt: null,
  };
  db.jobs.push(job);
  log(db, ctx, 'job_created', { jobId: job.id, text: `업데이트 작업 등록 · ${targetsLabel(targets).join('·')}${version ? ' · ' + version : ''}` });
  return job;
}

// ───────── 담당자 처리 동작 ─────────
export function act(db, ctx, a) {
  if (NAME_REQUIRED.has(a.type) && !(ctx.actor?.name || '').trim()) throw new UserError('처리자 이름을 입력하세요');
  const by = { org: ctx.actor?.org || null, name: (ctx.actor?.name || '').trim() || null };
  const now = ctx.now;
  if (a.type === 'linkUnmatched' || a.type === 'ignoreUnmatched') return unmatchedAction(db, ctx, a, by);
  if (a.type === 'jsonDeploy') return jsonDeploy(db, ctx, by);
  const job = jobById(db, a.jobId);
  if (!job) throw new UserError('작업을 찾을 수 없습니다');
  const tb = tbOf(db, job);
  const d = derive(db, job, now);
  const need = (kind, content) => {
    const task = d.tasks.find((x) => x.kind === kind && (!content || x.content === content));
    if (!task) throw new UserError('이미 처리되었거나 진행 상태가 바뀌었습니다. 화면을 새로 고쳐 확인하세요');
    return task;
  };
  const L = (type, f) => log(db, ctx, type, { jobId: job.id, ...f });
  const ex = a.expect || null;
  const stale = () => { throw new UserError('처리 대상 파일이 바뀌었습니다. 화면을 새로 고친 뒤 다시 확인하세요'); };
  if (ex) {
    if (ex.ebookRev != null && ex.ebookRev !== job.ebookRev) stale();
    if (ex.round != null && a.content && ex.round !== job.rounds[a.content]) stale();
    if (ex.fp != null && a.content && ex.fp !== fp(db, job, a.content)) stale();
    if (ex.jobFp != null && ex.jobFp !== jobFp(db, job)) stale();
  }

  switch (a.type) {
    case 'deliver': {
      need('deliver');
      job.deliveries.push({ ebookRev: job.ebookRev, at: now, by });
      L('delivered', { content: 'digital', round: job.ebookRev, text: `이북 수정본 ${job.ebookRev} 외부 업체 전달` });
      break;
    }
    case 'stage': {
      need('stage', a.content);
      const c = a.content;
      job.staging.push({ content: c, round: job.rounds[c], fp: fp(db, job, c), at: now, by, mode: 'manual' });
      L('staged', { content: c, round: job.rounds[c], text: `${CONTENT_LABEL[c]} 테스트 서버 반영 완료 ` });
      break;
    }
    case 'review': {
      const res = a.results || {};
      const keys = Object.keys(res);
      if (!keys.length) throw new UserError('검수 결과를 선택하세요');
      for (const c of keys) {
        const task = d.tasks.find((x) => x.kind === 'review' && x.reviewContents.includes(c));
        if (!task) throw new UserError(`${CONTENT_LABEL[c] || c}: 이미 처리되었거나 아직 검수할 단계가 아닙니다`);
        const r = res[c];
        if (!['ok', 'fix'].includes(r.result)) throw new UserError('검수 결과를 선택하세요');
        if (r.result === 'fix' && !(r.note || '').trim()) throw new UserError('수정 필요 내용을 입력하세요');
      }
      for (const c of keys) {
        const r = res[c];
        job.reviews.push({ content: c, round: job.rounds[c], fp: fp(db, job, c), result: r.result, note: (r.note || '').trim(), ref: (r.ref || '').trim(), at: now, by });
        L('reviewed', { content: c, round: job.rounds[c], text: `${CONTENT_LABEL[c]} 검수 · ${r.result === 'ok' ? '이상 없음' : '수정 필요: ' + r.note.trim()}` });
        if (r.result === 'fix') startRound(db, ctx, job, c, '검수 수정 필요', r.note.trim());
      }
      break;
    }
    case 'cumulative': {
      const cc = cumulativeCheck(db, job);
      if (cc.state !== 'pending' || cc.file.id !== a.fileId) throw new UserError('업데이트 파일이 바뀌었습니다. 다시 확인하세요');
      const items = cumulativeItems(db, job);
      job.cumulChecks.push({ fileId: cc.file.id, count: items.inherited.length + items.added.length, at: now, by });
      L('cumul_checked', { content: 'digital', text: `누적 수정 ${items.inherited.length + items.added.length}건 반영 확인 · ${cc.file.name}` });
      break;
    }
    case 'sizeAck': {
      const sc = sizeCheck(db, job);
      if (sc.state !== 'decrease' || sc.file.id !== a.fileId) throw new UserError('업데이트 파일이 바뀌었습니다. 다시 확인하세요');
      if (!(a.reason || '').trim()) throw new UserError('확인 사유를 입력하세요');
      job.sizeAcks.push({ fileId: sc.file.id, reason: a.reason.trim(), at: now, by });
      L('size_ack', { content: 'digital', text: `업데이트 파일 용량 감소(${sc.pct}%) 확인 · ${a.reason.trim()}` });
      break;
    }
    case 'jsonAdd': {
      need('json_add');
      const url = (a.zipUrl || '').trim();
      if (!/^https?:\/\/\S+$/.test(url)) throw new UserError('업데이트 파일 URL을 입력하세요 (http/https)');
      db.commonJson.entries.push({ id: nextId(db, 'je'), jobId: job.id, textbookCode: tb.code, textbookTitle: tb.title, version: job.version, zipUrl: url, addedAt: now, addedBy: by, deployedAt: null });
      L('json_added', { content: 'digital', text: `bookUpdate.json 항목 추가 · ${tb.code} ${job.version}` });
      break;
    }
    case 'finalize': {
      const task = need('finalize');
      if (task.blocked) throw new UserError(task.reason);
      job.finalizations.push({ fp: jobFp(db, job), at: now, by });
      L('finalized', { round: job.finalizations.length, text: '최종 확정' });
      break;
    }
    case 'prod': {
      need('prod');
      job.prods.push({ fp: jobFp(db, job), at: now, by });
      L('prod_done', { text: '운영 서버 반영 완료' });
      break;
    }
    case 'prodConfirm': {
      need('prod_confirm');
      job.prodConfirms.push({ fp: jobFp(db, job), at: now, by });
      job.closedAt = now;
      if (job.version) {
        const uz = curFiles(db, job, 'digital').find((f) => f.slot === 'update_zip');
        tb.versions = tb.versions.filter((v) => v.version !== job.version);
        tb.versions.push({ version: job.version, items: [...job.newItems], zipSize: uz?.size ?? null, completedAt: now, jobId: job.id });
      }
      L('prod_confirmed', { text: '운영 반영 결과 확인 · 작업 완료' });
      break;
    }
    case 'assign': {
      const org = a.org || '편집팀', name = (a.name || '').trim();
      if (!name) throw new UserError('담당자 이름을 입력하세요');
      const from = job.assignees[org] || null;
      if (from === name) break;
      job.assignees[org] = name;
      job.assigneeLog.push({ org, from, to: name, at: now, by });
      L('assigned', { text: `${org} 담당자 ${from ? from + ' → ' : ''}${name}` });
      break;
    }
    case 'comment': {
      const text = (a.text || '').trim();
      if (!text) throw new UserError('메모를 입력하세요');
      if (text.length > 500) throw new UserError('메모는 500자까지 쓸 수 있어요');
      job.comments = job.comments || [];
      job.comments.push({ id: nextId(db, 'c'), at: now, org: by.org, name: by.name, text });
      L('comment', { text: `메모 · ${text}` });
      break;
    }
    // 메모 삭제는 기록을 남기고 숨김만(되돌리기 가능)
    case 'deleteComment': case 'restoreComment': {
      const c = (job.comments || []).find((x) => x.id === a.commentId);
      if (!c) throw new UserError('메모를 찾을 수 없습니다');
      if (a.type === 'deleteComment') {
        if (c.deletedAt) throw new UserError('이미 삭제된 메모입니다');
        Object.assign(c, { deletedAt: now, deletedBy: by });
        L('comment_deleted', { text: `메모 삭제 · ${c.text}` });
      } else {
        if (!c.deletedAt) throw new UserError('삭제되지 않은 메모입니다');
        delete c.deletedAt; delete c.deletedBy;
        L('comment_restored', { text: `메모 복구 · ${c.text}` });
      }
      break;
    }
    // 수정 범위 변경: 파일 등록·전달·반영·검수 등 처리가 시작되기 전까지만
    case 'setTargets': {
      if (job.closedAt || jobHasProgress(db, job)) throw new UserError('이미 작업이 진행되어 수정 범위를 바꿀 수 없습니다');
      const t = normalizeTargets(a.targets);
      if (!CONTENTS.some((c) => t[c])) throw new UserError('수정 대상을 선택하세요', { field: 'targets' });
      const before = targetsLabel(job.targets).join('·');
      job.targets = t; job.selected = { ...t };
      job.version = t.digital ? job.version || nextVersion(db, tb) : null;
      if (a.items !== undefined) job.newItems = (a.items || []).map((s) => String(s).trim()).filter(Boolean);
      L('scope_changed', { text: `수정 범위 ${before} → ${targetsLabel(t).join('·')}` });
      break;
    }
    case 'undo': {
      const kind = a.what;
      const pick = (arr) => [...arr].reverse().find((x) => !x.cancelled);
      if (kind === 'deliver') {
        const d = pick(job.deliveries);
        if (!d) throw new UserError('되돌릴 전달 기록이 없습니다');
        if (db.files.some((f) => f.jobId === job.id && f.content === 'digital' && f.registeredAt > d.at)) throw new UserError('이후 업체 결과물이 등록되어 되돌릴 수 없습니다');
        Object.assign(d, { cancelled: true, cancelledAt: now, cancelledBy: by });
        L('undo', { content: 'digital', text: `이북 업체 전달 취소` });
      } else if (kind === 'stage') {
        const c = a.content, r = job.rounds[c];
        const st = [...job.staging].reverse().find((x) => !x.cancelled && x.content === c && x.round === r);
        if (!st) throw new UserError('되돌릴 서버 반영 기록이 없습니다');
        if (job.reviews.some((x) => x.content === c && x.round === r && x.at > st.at)) throw new UserError('이미 검수가 진행되어 되돌릴 수 없습니다');
        Object.assign(st, { cancelled: true, cancelledAt: now, cancelledBy: by });
        L('undo', { content: c, round: r, text: `${CONTENT_LABEL[c]} 테스트 서버 반영 취소` });
      } else if (kind === 'prod') {
        const pr = pick(job.prods);
        if (!pr || job.closedAt) throw new UserError('되돌릴 운영 반영 기록이 없습니다');
        Object.assign(pr, { cancelled: true, cancelledAt: now, cancelledBy: by });
        L('undo', { text: '운영 서버 반영 취소' });
      } else throw new UserError('되돌릴 수 없는 작업입니다');
      break;
    }
    case 'setDue': {
      job.due = a.due || null;
      L('due_set', { text: a.due ? `목표일 ${a.due}` : '목표일 삭제' });
      break;
    }
    case 'addItem': {
      const text = (a.text || '').trim();
      if (!text) throw new UserError('수정 사항을 입력하세요');
      if (job.closedAt) throw new UserError('완료된 작업입니다');
      job.newItems.push(text);
      L('item_added', { content: 'digital', text: `${job.version} 수정 사항 추가 · ${text}` });
      break;
    }
    default: throw new UserError('알 수 없는 동작');
  }
  return job;
}

function jsonDeploy(db, ctx, by) {
  const pending = db.commonJson.entries.filter((e) => !e.deployedAt);
  if (!pending.length) throw new UserError('서버 반영할 항목이 없습니다');
  for (const e of pending) {
    e.deployedAt = ctx.now;
    log(db, ctx, 'json_deployed', { jobId: e.jobId, content: 'digital', text: `bookUpdate.json 서버 반영 · ${e.textbookCode} ${e.version}` });
  }
  db.commonJson.deployments.push({ at: ctx.now, by, entryIds: pending.map((e) => e.id) });
}

function unmatchedAction(db, ctx, a, by) {
  const u = db.unmatched.find((x) => x.id === a.unmatchedId);
  if (!u || u.resolved) throw new UserError('이미 처리된 파일입니다');
  if (a.type === 'ignoreUnmatched') {
    u.resolved = { at: ctx.now, by, ignored: true };
    log(db, ctx, 'unmatched_ignored', { text: `연결하지 않음 · ${u.path}` });
    return null;
  }
  const job = jobById(db, a.jobId);
  if (!job || job.closedAt) throw new UserError('진행 중인 작업을 선택하세요');
  const c = a.content;
  if (!job.targets[c]) throw new UserError('이 작업의 수정 대상이 아닌 콘텐츠입니다');
  const slot = c === 'digital' ? a.slot : 'main';
  if (c === 'digital' && !SLOTS[slot]) throw new UserError('파일 구분을 선택하세요');
  const f = registerFile(db, ctx, job, c, slot, u, 'manual');
  u.resolved = { at: ctx.now, by, jobId: job.id, fileId: f.id };
  db.handled[`${u.driveId}@${u.versionKey}`] = { at: ctx.now, result: 'linked', fileId: f.id };
  log(db, ctx, 'file_linked', { jobId: job.id, content: c, round: f.round, text: `확인 필요 파일 연결 · ${u.name}` });
  if (c === 'ebook') ebookUpdated(db, ctx, job);
  return job;
}
