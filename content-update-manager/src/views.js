// 화면용 데이터 만들기(서버와 보기용 HTML이 같이 씀). 엔진(E)과 db만 사용 — Node 전용 모듈 없음
import * as E from './engine.js';

export function makeViews(getDb, opts = {}) {
  let db;
  const nowIso = () => (opts.now ? opts.now() : new Date().toISOString());
  const DEV = !!opts.dev;
// ───────── 화면용 데이터 ─────────
  function overviewRow(d) {
    const { job, tb } = d;
    return {
      id: job.id, cycle: job.folderKey, title: tb.title, level: tb.level, subject: tb.subject, approval: tb.approval, kind: job.kind, version: job.version,
      targets: E.targetsLabel(job.targets), targetKeys: E.CONTENTS.filter((c) => job.targets[c]),
      stage: d.stage, orgs: d.orgs, finalized: d.finalized, prodDone: d.prodDone, done: d.done,
      attention: d.attention, overdue: d.overdue, due: job.due, assignee: job.assignees['편집팀'] || null,
      contents: d.contents, createdAt: job.createdAt, closedAt: job.closedAt,
      digitalStagedAt: (() => { if (!job.targets.digital) return null; const m = milestones(job, 'digital'); const st = m.steps.find((x) => x.key === 'stage'); return st?.done ? st.at : null; })(),
      lastComment: (job.comments || []).at(-1) || null, commentCount: (job.comments || []).length,
      flow: E.flow(db, job), targetObj: job.targets, ebookRev: job.ebookRev || 0, rounds: job.rounds,
      // 주간 목표 판정용: 전자저작물이 테스트 서버에 처음 반영된 실제 시각(취소분 제외)
      digitalFirstStagedAt: job.targets.digital ? E.live(job.staging).filter((s) => s.content === 'digital').map((s) => s.at).sort()[0] || null : null,
      issues: d.issues.map((i) => i.text),
      finalizedAt: E.finalizeValid(db, job) ? job.finalizations.at(-1).at : null,
      prodAt: E.prodValid(db, job) ? E.live(job.prods).at(-1).at : null,
    };
  }
  // 업무 카드에 바로 받을 파일을 붙임(전달할 이북, 서버에 올릴 파일, 검수할 파일)
  const fileBrief = (f) => ({ id: f.id, name: f.name, size: f.size, slot: f.slot, content: f.content });
  // 결과물(전자저작물·커넥팅북)별 처리 기록: 누가 · 무엇을 · 언제 (현재 유효한 것만 완료로 표시)
  function milestones(job, c) {
    if (!job.targets[c]) return null;
    const last = (a) => (a.length ? a[a.length - 1] : null);
    const latest = (fs) => fs.reduce((a, f) => (!a || f.registeredAt > a.registeredAt ? f : a), null);
    const ms = [];
    if (job.targets.ebook) {
      const eb = latest(E.curFiles(db, job, 'ebook'));
      ms.push({ key: 'ebook', org: '블루가 이북', done: !!eb, at: eb?.registeredAt || null });
      if (c === 'digital') { const d = last(E.live(job.deliveries)), ok = E.deliveryValid(job); ms.push({ key: 'deliver', org: '편집팀', done: ok, at: ok ? d.at : null, name: ok ? d.by?.name : null }); }
    }
    const cf = E.curFiles(db, job, c), r = job.rounds[c];
    const inRound = db.files.some((f) => f.jobId === job.id && f.content === c && f.round === r);
    const ready = inRound && !E.baseMismatch(db, job, c).length && (c !== 'digital' || !E.missingSlots(db, job).length);
    ms.push({ key: c === 'digital' ? 'files' : 'conn', org: c === 'digital' ? '편집팀' : '블루가 커넥팅북', done: ready, at: ready ? latest(cf)?.registeredAt : null });
    const sv = E.stagingValid(db, job, c), stg = [...job.staging].reverse().find((x) => !x.cancelled && x.content === c && x.round === r);
    ms.push({ key: 'stage', org: '스퀘어네트', done: sv, at: sv ? stg.at : null, name: sv ? stg.by?.name : null });
    if (c === 'digital' && E.jsonNeeded(db, job)) { const ok = E.jsonState(db, job) === 'deployed'; ms.push({ key: 'json', org: db.settings.jsonOwnerOrg, done: ok, at: ok ? E.jsonEntry(db, job).deployedAt : null }); }
    const rv = E.reviewOf(db, job, c), rok = !!(rv && rv.valid && rv.result === 'ok');
    ms.push({ key: 'review', org: '편집팀', done: rok, at: rok ? rv.at : null, name: rok ? rv.by?.name : null });
    const f = last(job.finalizations), fv = E.finalizeValid(db, job);
    ms.push({ key: 'final', org: '편집팀', done: fv, at: fv ? f.at : null, name: fv ? f.by?.name : null });
    const p = last(E.live(job.prods)), pv = E.prodValid(db, job);
    ms.push({ key: 'prod', org: '스퀘어네트', done: pv, at: pv ? p.at : null, name: pv ? p.by?.name : null });
    const pc = last(job.prodConfirms);
    ms.push({ key: 'confirm', org: '편집팀', done: !!job.closedAt, at: job.closedAt, name: pc?.by?.name || null });
    if (job.closedAt) {
      // 완료된 작업은 당시 기록으로 채움
      for (const m of ms) if (!m.done) m.done = true;
      const fin = last(job.finalizations), pr = last(E.live(job.prods));
      const mm = (k) => ms.find((x) => x.key === k);
      if (fin) Object.assign(mm('final'), { at: fin.at, name: fin.by?.name });
      if (pr) Object.assign(mm('prod'), { at: pr.at, name: pr.by?.name });
      const st = [...job.staging].reverse().find((x) => x.content === c); if (st) Object.assign(mm('stage'), { at: st.at, name: st.by?.name });
      const rv2 = [...job.reviews].reverse().find((x) => x.content === c && x.result === 'ok'); if (rv2) Object.assign(mm('review'), { at: rv2.at, name: rv2.by?.name });
    }
    // 이번 회차가 '수정 요청'으로 시작했으면 그 기록
    const ri = E.roundInfo(job, c);
    const rework = ri && ri.reason === '검수 수정 필요' ? { at: ri.at, note: ri.note, name: ([...job.reviews].reverse().find((x) => x.content === c && x.result === 'fix')?.by?.name) || null } : null;
    const reEbook = ri && ri.reason === '이북 재수정' ? { at: ri.at } : null;
    return { steps: ms, rework, reEbook };
  }
  // 업무 카드에 '바로 앞 사람이 한 일' 한 줄
  const PREV_KINDS = new Set(['deliver', 'register', 'stage', 'review', 'conn_upload', 'finalize', 'prod', 'prod_confirm', 'json_add', 'json_deploy']);
  function prevOf(job, t) {
    if (!PREV_KINDS.has(t.kind)) return null;
    const c = t.content === 'connecting' ? 'connecting' : job.targets.digital ? 'digital' : 'connecting';
    const m = milestones(job, c);
    if (!m) return null;
    const i = m.steps.findIndex((x) => !x.done);
    const p = i > 0 ? m.steps[i - 1] : null;
    if (m.rework && (t.kind === 'register' || t.kind === 'conn_upload')) return { key: 'rework', org: '편집팀', at: m.rework.at, name: m.rework.name, note: m.rework.note };
    return p && p.done && p.at ? p : null;
  }
  // 완료 버튼이 처리하는 대상: 화면 표시(label·at)와 서버 대조값(expect)
  function targetOf(job, t) {
    const latest = (fs) => fs.reduce((a, f) => (!a || f.registeredAt > a.registeredAt ? f : a), null);
    const last = (a) => (a.length ? a[a.length - 1] : null);
    if (t.kind === 'deliver') { const eb = latest(E.curFiles(db, job, 'ebook')); return { label: `이북 수정본 ${job.ebookRev}${eb ? ' · ' + eb.name : ''}`, at: eb?.registeredAt || null, expect: { ebookRev: job.ebookRev } }; }
    if (t.kind === 'stage') { const fs = E.curFiles(db, job, t.content); return { label: `${job.rounds[t.content]}회차 · 파일 ${fs.length}개`, at: latest(fs)?.registeredAt || null, expect: { round: job.rounds[t.content], fp: E.fp(db, job, t.content) } }; }
    if (t.kind === 'review') return { label: t.reviewContents.map((c) => `${E.CONTENT_LABEL[c]} ${job.rounds[c]}회차`).join(' · '), at: null, expect: { jobFp: E.jobFp(db, job) } };
    if (t.kind === 'finalize') return { label: null, at: null, expect: { jobFp: E.jobFp(db, job) } };
    if (t.kind === 'prod') { const f = last(job.finalizations); return { label: '최종 확정본', at: f?.at || null, expect: { jobFp: E.jobFp(db, job) } }; }
    if (t.kind === 'prod_confirm') { const p = last(E.live(job.prods)); return { label: '운영 반영', at: p?.at || null, expect: { jobFp: E.jobFp(db, job) } }; }
    return null;
  }
  // 콘텐츠별 파일 상태: 준비 전 / 준비 중 / 확인 필요 / 준비 완료
  function fileState(job, c) {
    if (!job.targets[c]) return null;
    const r = job.rounds[c];
    const inRound = db.files.some((f) => f.jobId === job.id && f.content === c && f.round === r);
    const folder = E.contentPath(db, job, c) + '/';
    const metaFail = db.metaFailures.some((m) => !m.resolvedAt && m.path.startsWith(folder));
    const hasEb = E.curFiles(db, job, 'ebook').length > 0;
    if (job.closedAt) return { state: '준비 완료' };
    if (c === 'ebook') return inRound ? { state: '준비 완료' } : { state: '준비 중' };
    if (job.targets.ebook && (!hasEb || (c === 'digital' && !E.deliveryValid(job)))) return { state: '준비 전' };
    if (!inRound && !metaFail) return { state: '준비 중' };
    const miss = c === 'digital' ? E.missingSlots(db, job) : [];
    const pend = c === 'digital' ? E.metaPendingSlots(db, job) : [];
    const real = miss.filter((x) => !pend.includes(x));
    const mm = E.baseMismatch(db, job, c);
    // 실제 누락·기준 불일치만 '확인 필요', 조회 실패는 자동 재조회 중이므로 '준비 중'
    if (real.length || mm.length) return { state: '확인 필요', why: [real.length && '누락: ' + real.map((x) => E.SLOTS[x].label).join(', '), mm.length && '이전 이북 기준 파일'].filter(Boolean).join(' · ') };
    if (pend.length || metaFail) return { state: '준비 중', why: '파일 정보 확인 중' };
    return { state: '준비 완료' };
  }
  function withFiles(t) {
    const job = t.jobId && E.jobById(db, t.jobId);
    if (!job) return t;
    const of = (c) => (job.targets[c] ? E.curFiles(db, job, c) : []);
    let fs = [];
    if (t.kind === 'deliver') fs = of('ebook');
    else if (t.kind === 'stage') fs = of(t.content);
    else if (t.kind === 'review') fs = t.reviewContents.flatMap((c) => (c === 'ebook' ? [] : of(c)));
    else if (t.kind === 'prod') fs = E.CONTENTS.flatMap(of);
    const prev = prevOf(job, t);
    const target = targetOf(job, t);
    return { ...t, ...(fs.length ? { files: fs.map(fileBrief) } : {}), ...(prev ? { prev } : {}), ...(target ? { target } : {}) };
  }
  // 일반 사용자에게 보이지 않는 기술 오류(파일 정보·ZIP 크기 조회 실패, 파일 식별 실패) → 관리자 화면에서 처리
  const SYSTEM_KINDS = new Set(['meta', 'size_unknown', 'unmatched']);
  // 일반 화면 데이터: 진행 중 작업과 업무에 필요한 정보만(완료 이력·연동 로그·설정 원본 제외)
  function buildState() {
    const now = nowIso();
    const { derived, tasks } = E.allTasks(db, now);
    const ws = E.weekStartKst(now), prevWs = new Date(new Date(ws).getTime() - 7 * 864e5).toISOString();
    const sys = tasks.filter((t) => SYSTEM_KINDS.has(t.kind));
    return {
      now, dev: DEV, orgs: E.ORGS, contentLabel: E.CONTENT_LABEL, slots: E.SLOTS, subjects: E.SUBJECTS,
      week: E.weekly(db, now, tasks), tasks: tasks.filter((t) => !SYSTEM_KINDS.has(t.kind)).map(withFiles),
      sysCount: sys.length,
      jobs: derived.filter((d) => !d.done).map(overviewRow).sort((a, b) => (a.createdAt < b.createdAt ? 1 : -1)),
      // 교과서: 누적 ZIP 검수·버전 판단에 필요한 이전 버전 정보는 유지
      textbooks: db.textbooks.map((t) => {
        const h = E.textbookHistory(db, t);
        const lastJob = db.jobs.filter((j) => j.textbookId === t.id).at(-1);
        return { ...t, lastAssignee: t.defaultEditor || lastJob?.assignees['편집팀'] || '',hasHistory: h.any, nextVersion: E.nextVersion(db, t), activeJobs: h.active.map((j) => ({ id: j.id, folderKey: j.folderKey, targets: j.targets, version: j.version })) };
      }),
      goals: (db.goals || []).filter((g) => g.weekStart === ws || g.weekStart === prevWs).map((g) => ({ weekStart: g.weekStart, title: g.title || '', items: g.items || g.jobIds.map((jobId) => ({ jobId, stage: 'test', due: '', note: '' })), jobIds: g.jobIds, setBy: g.setBy?.name || '' })),
      settings: { cycle: db.settings.cycle, cycles: db.settings.cycles, jsonOwnerOrg: db.settings.jsonOwnerOrg, oneDrive: db.settings.oneDrive },
    };
  }
  const SYS_EVENTS = new Set(['meta_failed', 'meta_recovered', 'meta_refetched', 'unmatched', 'scan_failed']);
  function buildJob(id, isAdmin) {
    const job = E.jobById(db, id);
    if (!job) return null;
    if (job.closedAt && !isAdmin) return { forbidden: true };
    const now = nowIso();
    const d = E.derive(db, job, now);
    const files = db.files.filter((f) => f.jobId === id);
    return {
      now, row: overviewRow(d), job, tb: d.tb, fileState: Object.fromEntries(E.CONTENTS.map((c) => [c, fileState(job, c)])), handoff: { digital: milestones(job, 'digital'), connecting: milestones(job, 'connecting') }, contents: d.contents, tasks: d.tasks.map(withFiles), issues: d.issues, gate: d.gate,
      flow: E.flow(db, job), files, current: Object.fromEntries(E.CONTENTS.filter((c) => job.targets[c]).map((c) => [c, E.curFiles(db, job, c)])),
      required: E.requiredSlots(db, job), missing: E.missingSlots(db, job), pendingSlots: E.metaPendingSlots(db, job),
      folders: Object.fromEntries(E.CONTENTS.filter((c) => job.targets[c]).map((c) => [c, E.contentPath(db, job, c)])),
      reviews: Object.fromEntries(E.CONTENTS.filter((c) => job.targets[c]).map((c) => [c, E.reviewOf(db, job, c)])),
      size: E.sizeCheck(db, job), cumul: E.cumulativeCheck(db, job), cumulItems: E.cumulativeItems(db, job),
      json: { state: E.jsonState(db, job), entry: E.jsonEntry(db, job) },
      history: E.versionHistory(db, job),
      events: db.events.filter((e) => e.jobId === id && (isAdmin || !SYS_EVENTS.has(e.type))).slice().reverse(),
      // 파일 정보 확인 중(자동 재조회) 여부만 알림. 상세 오류는 관리자 화면
      canEditScope: !job.closedAt && !E.jobHasProgress(db, job),
      metaPending: db.metaFailures.some((m) => !m.resolvedAt && m.path.startsWith(E.jobFolder(db, job) + '/')),
    };
  }
  
  // ───────── 처리 후 다음 단계 안내 ─────────
  function nextStep(jobId) {
    const job = jobId && E.jobById(db, jobId);
    if (!job) return null;
    const d = E.derive(db, job, nowIso());
    if (d.done) return '작업 완료';
    const t = d.tasks.find((x) => !x.wait) || d.tasks[0];
    return t ? `다음: ${t.label} (${t.orgs.join('·')})` : null;
  }
  const use = (fn) => (...a) => { db = getDb(); return fn(...a); };
  return { buildState: use(buildState), buildJob: use(buildJob), nextStep: use(nextStep), overviewRow: use(overviewRow), derive: use((job, now) => E.derive(db, job, now)) };
}
