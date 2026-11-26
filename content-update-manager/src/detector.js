// OneDrive/SharePoint 파일 감지 → 교과서·작업·콘텐츠 식별 → 자동 등록
// 저장소 어댑터(list/stat)만 바꾸면 로컬 동기화 폴더·Graph API 모두 같은 규칙으로 처리한다.
import { registerFile, ebookUpdated, log, nextId, curFiles, CONTENT_LABEL, SLOTS, jobFolder } from './engine.js';

const FOLDER_CONTENT = { 이북: 'ebook', 전자저작물: 'digital', 커넥팅북: 'connecting' };
const FOLDER_SLOT = Object.fromEntries(Object.entries(SLOTS).filter(([k]) => k !== 'main').map(([k, v]) => [v.folder, k]));
const TEMP_RE = /(^~\$|^\.|\.tmp$|\.partial$|\.crdownload$|\.part$)/i;

// 폴더 규칙: {수정고시 회차}/{초등|중학|고등}/{교과서명}/{이북|전자저작물|커넥팅북}/[전자저작물 파일 구분]/파일
// 감시 루트가 회차 폴더 자체이면(바로 가기 동기화) 루트 폴더 이름을 회차로 본다.
// 교과서는 폴더 이름이 등록된 교과서명(또는 식별번호_교과서명)과 정확히 같을 때만 연결한다. 파일명으로 추정하지 않는다.
const LEVELS = { 초등: '초', 중학: '중', 고등: '고' };
const WHERE = '수정고시 회차 > 학교급(초등·중학·고등) > 교과서명 > 이북·전자저작물·커넥팅북 폴더에 올려주세요';
export function identify(db, path) {
  let seg = path.split('/');
  if (seg[0] in LEVELS && db.settings.rootName) seg = [db.settings.rootName, ...seg];
  const li = seg.findIndex((s, i) => i > 0 && s in LEVELS);
  if (li < 1) return { reason: '폴더 위치 확인 불가', hint: WHERE };
  const cycle = seg.slice(0, li).join('/');
  const [tbF, cF, ...rest] = seg.slice(li + 1);
  if (!rest.length) return { reason: '폴더 위치 확인 불가', hint: WHERE };
  const tb = db.textbooks.find((t) => t.title === tbF || `${t.code}_${t.title}` === tbF);
  if (!tb) return { reason: '교과서 식별 실패', hint: `'${tbF}' 폴더와 이름이 같은 교과서가 없습니다` };
  if (tb.level !== LEVELS[seg[li]]) return { tb, reason: '학교급 폴더 불일치', hint: `${tb.title}은(는) ${seg[li]} 폴더가 아닙니다` };
  const jobs = db.jobs.filter((j) => j.textbookId === tb.id);
  const job = jobs.find((j) => j.folderKey === cycle && !j.closedAt);
  const active = jobs.filter((j) => !j.closedAt);
  if (!job) {
    if (jobs.some((j) => j.folderKey === cycle)) return { tb, reason: '완료된 작업 폴더', hint: `'${cycle}' 작업은 운영 반영까지 끝났습니다. 추가 수정이면 새 작업으로 등록하세요`, candidates: active.map((j) => j.id) };
    if (active.length) return { tb, reason: '수정고시 회차 불명확', hint: `'${cycle}' 폴더에 올라왔지만 진행 중인 작업은 '${active.map((j) => j.folderKey).join(', ')}'입니다`, candidates: active.map((j) => j.id) };
    return { tb, reason: '진행 중인 작업 없음', hint: '먼저 업데이트 작업을 등록하세요', candidates: [] };
  }
  const content = FOLDER_CONTENT[cF];
  if (!content) return { tb, job, reason: '콘텐츠 폴더 확인 불가', hint: `'${cF}' 대신 이북·전자저작물·커넥팅북 폴더를 사용하세요`, candidates: [job.id] };
  if (!job.targets[content]) return { tb, job, content, reason: '수정 대상이 아닌 콘텐츠', hint: `이번 작업 수정 대상에 ${CONTENT_LABEL[content]}이(가) 없습니다`, candidates: [job.id] };
  let slot = 'main';
  if (content === 'digital') {
    slot = rest.length >= 2 ? FOLDER_SLOT[rest[0]] : null;
    if (!slot) return { tb, job, content, reason: '파일 구분 폴더 확인 불가', hint: '웹버전·다운로드·업데이트ZIP·업데이트JSON·대량등록 폴더 중 하나에 넣어주세요', candidates: [job.id] };
  }
  return { tb, job, content, slot };
}

function addUnmatched(db, ctx, it, r) {
  for (const u of db.unmatched) if (!u.resolved && (u.driveId === it.driveId || u.path === it.path)) u.resolved = { at: ctx.now, replaced: true };
  const u = {
    id: nextId(db, 'u'), driveId: it.driveId, path: it.path, name: it.name, size: it.size ?? null,
    modifiedAt: it.modifiedAt, versionKey: it.versionKey, detectedAt: ctx.now,
    reason: r.reason, hint: r.hint || '', textbookId: r.tb?.id || null, textbookTitle: r.tb?.title || null,
    jobId: r.job?.id || null, content: r.content || null, candidates: r.candidates || [], resolved: null,
  };
  db.unmatched.push(u);
  log(db, ctx, 'unmatched', { jobId: u.jobId, text: `확인 필요 파일 · ${r.reason} · ${it.path}` });
}

// 자동 재시도: 실패할수록 간격을 늘리고(1→2→5→10→30→60분), 정해진 횟수를 넘으면 멈춘 뒤 수동 재조회만 받는다.
// 같은 파일의 실패는 한 건으로 묶어 이벤트·업무를 새로 만들지 않는다.
export const RETRY_MIN = [1, 2, 5, 10, 30, 60];
export const RETRY_MAX = 8;
export const nextRetryAt = (now, n) => new Date(new Date(now).getTime() + RETRY_MIN[Math.min(n - 1, RETRY_MIN.length - 1)] * 60e3).toISOString();
function metaFail(db, ctx, it) {
  const ex = db.metaFailures.find((m) => !m.resolvedAt && m.path === it.path);
  if (ex) {
    if (ex.paused || (ex.nextAt && ctx.now < ex.nextAt)) return; // 대기 중이면 시도로 세지 않음
    ex.lastAt = ctx.now; ex.count += 1; ex.error = it.error;
    if (ex.count >= RETRY_MAX) ex.paused = true; else ex.nextAt = nextRetryAt(ctx.now, ex.count);
    return;
  }
  const r = identify(db, it.path);
  const m = { id: nextId(db, 'm'), path: it.path, name: it.name, error: it.error, at: ctx.now, lastAt: ctx.now, count: 1, nextAt: nextRetryAt(ctx.now, 1), paused: false, jobId: r.job?.id || null, resolvedAt: null };
  db.metaFailures.push(m);
  log(db, ctx, 'meta_failed', { jobId: m.jobId, text: `파일 정보 조회 실패 · ${it.path}` });
}

// 한 번의 조회. 같은 파일 버전은 다시 처리하지 않고, 업로드가 끝나지 않은 파일은 다음 조회까지 보류한다.
export async function scan(db, adapter, ctx) {
  const out = { at: ctx.now, seen: 0, registered: 0, pending: 0, unmatched: 0, skipped: 0, failed: 0, items: [] };
  let items;
  try { items = await adapter.list(db.simulate); }
  catch (e) {
    db.lastScan = { ...out, error: e.message };
    log(db, ctx, 'scan_failed', { text: `저장소 조회 실패 · ${e.message}` });
    return db.lastScan;
  }
  const bumps = new Set();
  const failedPaths = new Set();
  const seenPaths = new Set(items.map((x) => x.path));
  for (const it of items) {
    if (TEMP_RE.test(it.name)) continue;
    out.seen++;
    if (it.error) { metaFail(db, ctx, it); failedPaths.add(it.path); out.failed++; continue; }
    // 업로드 완료 판단: 저장소가 미완료로 알려주거나, 직전 조회와 크기·수정시각·버전이 다르면 다음 조회까지 대기
    const sig = `${it.size}|${it.modifiedAt}|${it.versionKey}`;
    const st = db.driveState[it.driveId];
    if (!st || st.sig !== sig || it.complete === false) {
      db.driveState[it.driveId] = { sig, since: ctx.now, path: it.path };
      out.pending++; out.items.push({ path: it.path, result: '업로드 확인 중' });
      continue;
    }
    const key = `${it.driveId}@${it.versionKey}`;
    if (db.handled[key]) { out.skipped++; continue; }
    const r = identify(db, it.path);
    if (!r.slot) {
      addUnmatched(db, ctx, it, r);
      db.handled[key] = { at: ctx.now, result: 'unmatched' };
      out.unmatched++; out.items.push({ path: it.path, result: '확인 필요 · ' + r.reason });
      continue;
    }
    const same = curFiles(db, r.job, r.content).find((f) => f.slot === r.slot && f.versionKey && f.versionKey === it.versionKey);
    if (same) { db.handled[key] = { at: ctx.now, result: 'same', fileId: same.id }; out.skipped++; continue; }
    const f = registerFile(db, ctx, r.job, r.content, r.slot, it, 'auto');
    db.handled[key] = { at: ctx.now, result: 'registered', fileId: f.id };
    out.registered++; out.items.push({ path: it.path, result: '자동 등록' });
    if (r.content === 'ebook') bumps.add(r.job.id);
  }
  for (const id of bumps) ebookUpdated(db, ctx, db.jobs.find((j) => j.id === id));
  // 조회 실패 해제(이력 보존): 다시 읽히면 '복구', 폴더에서 사라졌으면 '파일 없음 확인'으로 구분
  for (const m of db.metaFailures) if (!m.resolvedAt && !failedPaths.has(m.path)) {
    m.resolvedAt = ctx.now;
    m.resolution = seenPaths.has(m.path) ? 'recovered' : 'gone';
    log(db, ctx, 'meta_recovered', { jobId: m.jobId, text: m.resolution === 'gone' ? `파일 없음 확인 · ${m.path}` : `파일 정보 조회 복구 · ${m.path}` });
  }
  db.lastScan = { at: out.at, seen: out.seen, registered: out.registered, pending: out.pending, unmatched: out.unmatched, skipped: out.skipped, failed: out.failed };
  if (out.registered || out.unmatched || out.failed || out.pending) {
    db.scanLog.unshift({ ...db.lastScan, items: out.items.slice(0, 20) });
    db.scanLog = db.scanLog.slice(0, 30);
  }
  return out;
}

// 크기 조회에 실패했던 등록 파일의 메타데이터만 다시 조회(같은 파일 버전일 때만 반영)
export async function refetchFile(db, adapter, ctx, fileId) {
  const f = db.files.find((x) => x.id === fileId);
  if (!f) return { ok: false, message: '파일을 찾을 수 없습니다' };
  const it = await adapter.stat(f.path, db.simulate);
  if (!it) return { ok: false, gone: true, message: 'OneDrive 폴더에 파일이 없습니다(이동·삭제됨)' };
  if (it.error) return { ok: false, message: '아직 파일 정보를 조회할 수 없습니다' };
  if (it.versionKey !== f.versionKey) return { ok: false, message: '파일이 바뀌었습니다. 다음 자동 조회에서 새 파일로 등록됩니다' };
  if (it.size == null) return { ok: false, message: '아직 파일 크기를 조회할 수 없습니다' };
  f.size = it.size;
  log(db, ctx, 'meta_refetched', { jobId: f.jobId, content: f.content, text: `파일 크기 재조회 · ${f.name}` });
  return { ok: true };
}

export { jobFolder };
