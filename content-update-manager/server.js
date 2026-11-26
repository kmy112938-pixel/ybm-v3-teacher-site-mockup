// 업데이트 통합 관리 V1 서버 (Node.js 내장 모듈만 사용)
// 실행: node server.js            → 샘플 모드(data/drive 폴더 감시, 샘플 데이터 자동 생성)
//       DRIVE_ROOT="D:\OneDrive\..." node server.js → 지정 폴더 감시(샘플 동작 비활성)
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as E from './src/engine.js';
import { scan, refetchFile } from './src/detector.js';
import { createLocalAdapter } from './src/adapters/localFolder.js';
import { createGraphAdapter } from './src/adapters/graph.js';
import { seed, sampleAction } from './src/sample.js';
import { createAdmin } from './src/admin.js';
import { makeViews } from './src/views.js';
import { RETRY_MAX, nextRetryAt } from './src/detector.js';

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const DATA_DIR = process.env.DATA_DIR || path.join(ROOT, 'data');
const DB_PATH = path.join(DATA_DIR, 'db.json');
const SAMPLE = !process.env.DRIVE_ROOT && process.env.DRIVE !== 'graph';
const DRIVE_ROOT = process.env.DRIVE_ROOT || path.join(DATA_DIR, 'drive');
const PORT = Number(process.env.PORT || 5510);
const HOST = process.env.HOST || '127.0.0.1'; // 기본은 이 PC에서만 접속
const ACCESS_KEY = process.env.ACCESS_KEY || ''; // 지정 시 접속 링크(?key=)로만 이용
const POLL_SEC = Number(process.env.POLL_SEC || 15);
const adapter = process.env.DRIVE === 'graph' ? createGraphAdapter() : createLocalAdapter(DRIVE_ROOT);
const nowIso = () => new Date().toISOString();
// 개발·테스트 기능(샘플 업로드·임의 오류·초기화)은 샘플 모드이면서 운영 표시(NODE_ENV=production)가 아닐 때만
const DEV = SAMPLE && process.env.NODE_ENV !== 'production';
const admin = createAdmin({ file: process.env.ADMIN_FILE || path.join(ROOT, 'config', 'admin.json'), envPassword: process.env.ADMIN_PASSWORD || '', idleMin: Number(process.env.ADMIN_IDLE_MIN || 30) });

fs.mkdirSync(DATA_DIR, { recursive: true });
let db;
if (fs.existsSync(DB_PATH)) db = JSON.parse(fs.readFileSync(DB_PATH, 'utf8'));
else if (SAMPLE) db = await seed(DRIVE_ROOT, nowIso());
else db = E.newDb();
if (!db.settings.cycle) db.settings.cycle = E.DEFAULT_CYCLE;
// OneDrive 웹 폴더 주소(폴더 열기 링크용). 기본값: 공유받은 '전자책등 수정고시 최종파일' 위치
if (!db.settings.oneDrive) db.settings.oneDrive = { site: 'https://ybmnet-my.sharepoint.com/personal/jindanbee_ybm_co_kr', root: '/personal/jindanbee_ybm_co_kr/Documents/전자책등 수정고시 최종파일' };
// 감시 루트가 수정고시 회차 폴더 자체(바로 가기 동기화)일 때 회차 이름으로 사용
db.settings.rootName = SAMPLE ? null : path.basename(DRIVE_ROOT);
migrate();
function migrate() {
  // 회차 목록(작업 등록은 목록에서만 선택), 설정 변경 기록, 재시도 간격 필드
  db.settings.cycles = [...new Set([...(db.settings.cycles || []), db.settings.cycle, ...db.jobs.map((j) => j.folderKey)])];
  db.settingsLog = db.settingsLog || [];
  for (const m of db.metaFailures) if (!m.resolvedAt && m.paused === undefined) { m.paused = m.count >= RETRY_MAX; m.nextAt = m.paused ? null : nextRetryAt(nowIso(), m.count); }
  for (const f of db.files) if (f.size == null && f.sizePaused === undefined) f.sizePaused = (f.sizeRetry || 0) >= RETRY_MAX;
}
const save =() => { const tmp = DB_PATH + '.tmp'; fs.writeFileSync(tmp, JSON.stringify(db)); fs.renameSync(tmp, DB_PATH); };
save();

// 모든 변경은 한 번에 하나씩(감지·처리 동시 실행 방지)
let chain = Promise.resolve();
const serial = (fn) => { const p = chain.then(fn); chain = p.catch(() => {}); return p; };

// ───────── 화면용 데이터(src/views.js) ─────────
const V = makeViews(() => db, { dev: DEV });
const buildState = V.buildState, buildJob = V.buildJob, nextStep = V.nextStep;
// 관리자 화면 데이터
function buildAdminState() {
  const now = nowIso();
  const openMeta = db.metaFailures.filter((m) => !m.resolvedAt);
  const sizeFails = db.files.filter((f) => f.size == null && !f.supersededBy);
  const tbOfJob = (id) => { const j = id && E.jobById(db, id); return j ? E.tbOf(db, j).title : ''; };
  const doneJobs = db.jobs.filter((j) => j.closedAt).map((j) => V.overviewRow(E.derive(db, j, now))).sort((a, b) => (a.closedAt < b.closedAt ? 1 : -1));
  return {
    now, dev: DEV, sample: SAMPLE,
    auth: { idleMin: admin.idleMin, source: admin.source(), weak: admin.weak() },
    drive: { mode: adapter.kind, root: adapter.kind === 'graph' ? '(미설정)' : DRIVE_ROOT, pollSec: POLL_SEC, lastScan: db.lastScan, lastOk: db.lastOkScan || null, scanLog: db.scanLog.slice(0, 12), autoRegistered: db.events.filter((e) => e.type === 'file_registered' && e.at >= E.weekStartKst(now)).length },
    settings: db.settings, settingsLog: (db.settingsLog || []).slice(-30).reverse(),
    errors: {
      meta: openMeta.map((m) => ({ id: m.id, kind: 'meta', path: m.path, name: m.name, error: m.error, count: m.count, at: m.at, lastAt: m.lastAt, nextAt: m.nextAt, paused: !!m.paused, textbook: tbOfJob(m.jobId) })),
      size: sizeFails.map((f) => ({ id: f.id, kind: 'size', path: f.path, name: f.name, count: f.sizeRetry || 0, at: f.registeredAt, lastAt: f.sizeLastAt || null, nextAt: f.sizeNextAt || null, paused: !!f.sizePaused, gone: !!f.sizeGone, textbook: tbOfJob(f.jobId) })),
      unmatched: db.unmatched.filter((u) => !u.resolved).map((u) => ({ ...u, kind: 'unmatched' })),
      resolved: [
        ...db.metaFailures.filter((m) => m.resolvedAt).map((m) => ({ at: m.resolvedAt, text: `${m.resolution === 'gone' ? '파일 없음 확인' : '파일 정보 조회 복구'} · ${m.path}` })),
        ...db.unmatched.filter((u) => u.resolved && !u.resolved.replaced).map((u) => ({ at: u.resolved.at, text: `${u.resolved.ignored ? '연결 안 함' : '수동 연결'} · ${u.path}` })),
        ...db.events.filter((e) => e.type === 'meta_refetched').map((e) => ({ at: e.at, text: e.text })),
      ].sort((a, b) => (a.at < b.at ? 1 : -1)).slice(0, 30),
    },
    commonJson: { entries: [...db.commonJson.entries].reverse(), deployments: [...db.commonJson.deployments].reverse() },
    goals: db.goals || [],
    activeJobs: db.jobs.filter((j) => !j.closedAt).map((j) => ({ id: j.id, title: E.tbOf(db, j).title, digital: !!j.targets.digital, level: E.tbOf(db, j).level, subject: E.tbOf(db, j).subject, digitalFirstStagedAt: E.live(j.staging).filter((s) => s.content === 'digital').map((s) => s.at).sort()[0] || null })),
    doneJobs,
    slots: E.SLOTS,
  };
}
function createFolders(job) {
  if (!SAMPLE && process.env.CREATE_FOLDERS !== '1') return;
  for (const c of E.CONTENTS) if (job.targets[c]) {
    if (c === 'digital') for (const s of E.requiredSlots(db, job)) fs.mkdirSync(path.join(DRIVE_ROOT, E.contentPath(db, job, c, s)), { recursive: true });
    else fs.mkdirSync(path.join(DRIVE_ROOT, E.contentPath(db, job, c)), { recursive: true });
  }
}

// ───────── HTTP ─────────
const MIME = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.svg': 'image/svg+xml', '.png': 'image/png' };
const send = (res, code, body, type = 'application/json; charset=utf-8', headers = {}) => {
  res.writeHead(code, { 'Content-Type': type, 'Cache-Control': 'no-store', ...headers });
  res.end(typeof body === 'string' || Buffer.isBuffer(body) ? body : JSON.stringify(body));
};
const readBody = (req) => new Promise((ok, no) => {
  let s = '';
  req.on('data', (c) => { s += c; if (s.length > 1e6) req.destroy(); });
  req.on('end', () => { try { ok(s ? JSON.parse(s) : {}); } catch (e) { no(new E.UserError('요청 형식 오류')); } });
});
const cookie = (req, k) => (req.headers.cookie || '').split(';').map((x) => x.trim().split('=')).find(([n]) => n === k)?.[1];
const adminToken = (req) => cookie(req, 'um_admin') || '';
const isAdmin = (req) => admin.check(adminToken(req));
const userErr = (res, e) => send(res, e.data?.locked ? 429 : 400, { error: e.message, ...(e.data || {}) });

const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, 'http://x');
    if (ACCESS_KEY) {
      if (url.searchParams.get('key') === ACCESS_KEY) return send(res, 302, '', 'text/plain', { 'Set-Cookie': `um_key=${ACCESS_KEY}; HttpOnly; SameSite=Strict; Path=/`, Location: '/' });
      if (cookie(req, 'um_key') !== ACCESS_KEY) return send(res, 403, '접근 링크로 접속하세요.', 'text/plain; charset=utf-8');
    }
    if (url.pathname.startsWith('/api/')) return await api(req, res, url);
    let p = url.pathname === '/' ? '/index.html' : url.pathname;
    const file = path.normalize(path.join(ROOT, 'public', p));
    if (!file.startsWith(path.join(ROOT, 'public')) || !fs.existsSync(file)) return send(res, 404, 'not found', 'text/plain');
    send(res, 200, fs.readFileSync(file), MIME[path.extname(file)] || 'application/octet-stream');
  } catch (e) {
    if (e instanceof E.UserError) return userErr(res, e);
    console.error(e);
    send(res, 500, { error: '서버 오류: ' + e.message });
  }
});

// 등록된 파일 내려받기(감시 폴더 안의 파일만). 이전 버전은 같은 경로가 덮어써졌으면 받을 수 없음
// 완료된 작업의 파일은 관리자만(진행 중 작업의 이전 파일은 검수에 필요하므로 일반 사용자도 가능)
function download(req, res, fileId) {
  const f = db.files.find((x) => x.id === fileId);
  if (!f) return send(res, 404, { error: '파일을 찾을 수 없습니다' });
  const fj = E.jobById(db, f.jobId);
  if (fj?.closedAt && !isAdmin(req)) return send(res, 403, { error: '관리자 인증이 필요합니다' });
  const abs = path.resolve(DRIVE_ROOT, f.path);
  if (!abs.startsWith(path.resolve(DRIVE_ROOT) + path.sep) || !fs.existsSync(abs)) return send(res, 404, { error: 'OneDrive 폴더에 파일이 없습니다(이동·삭제됨)' }, 'application/json; charset=utf-8');
  if (f.supersededBy) {
    const cur = db.files.find((x) => x.id === f.supersededBy);
    if (cur && cur.path === f.path) return send(res, 410, { error: '같은 이름으로 새 파일이 올라와 이전 버전은 OneDrive 버전 기록에서 받아야 합니다' });
  }
  const st = fs.statSync(abs);
  res.writeHead(200, {
    'Content-Type': 'application/octet-stream', 'Content-Length': st.size, 'Cache-Control': 'no-store',
    'Content-Disposition': `attachment; filename="download"; filename*=UTF-8''${encodeURIComponent(f.name)}`,
  });
  fs.createReadStream(abs).pipe(res);
}

// 화면이 보고 있던 대상(파일·회차)을 함께 보내야 처리되는 완료 동작(잘못된 회차·바뀐 파일에 대한 완료 거부)
const REQUIRE_EXPECT = new Set(['deliver', 'stage', 'review', 'finalize', 'prod', 'prodConfirm']);
// 관리자만 하는 동작(파일 식별 실패 연결)
const ADMIN_ACTIONS = new Set(['linkUnmatched', 'ignoreUnmatched']);
const SAFE_NAME = /[\/:*?"<>|]/;
const ODSITE = /^https:\/\/[a-z0-9-]+(-my)?\.sharepoint\.com(\/[^\s]*)?$/i;

async function api(req, res, url) {
  const m = req.method, p = url.pathname;
  const adminOk = isAdmin(req);
  if (m === 'GET' && p === '/api/state') return send(res, 200, buildState());
  if (m === 'GET' && p.startsWith('/api/file/')) return download(req, res, p.slice(10));
  if (m === 'GET' && p.startsWith('/api/job/')) {
    const j = buildJob(p.slice(9), adminOk);
    if (!j) return send(res, 404, { error: '작업 없음' });
    return j.forbidden ? send(res, 403, { error: '완료된 작업은 관리자만 볼 수 있습니다', admin: true }) : send(res, 200, j);
  }
  // ── 관리자 인증 ──
  if (m === 'GET' && p === '/api/admin/session') return send(res, 200, { admin: adminOk, configured: admin.configured(), idleMin: admin.idleMin, expiresAt: adminOk ? admin.expiresAt(adminToken(req)) : null });
  if (p.startsWith('/api/admin/') && p !== '/api/admin/login' && p !== '/api/admin/session' && !adminOk) return send(res, 401, { error: '관리자 인증이 필요합니다', admin: true });
  if (m === 'GET' && p === '/api/admin/state') return send(res, 200, buildAdminState());
  if (m !== 'POST') return send(res, 404, { error: 'not found' });
  const body = await readBody(req);
  if (p === '/api/admin/login') {
    const r = admin.login(req.socket.remoteAddress || '-', String(body.password || ''));
    if (r.ok) return send(res, 200, { message: '관리자 모드' }, undefined, { 'Set-Cookie': `um_admin=${r.token}; HttpOnly; SameSite=Strict; Path=/` });
    if (r.notSet) return send(res, 400, { error: '관리자 비밀번호가 설정되지 않았습니다(서버 설정 필요)' });
    if (r.locked) return send(res, 429, { error: `비밀번호를 여러 번 틀려 ${r.waitMin}분 동안 잠겼습니다` });
    return send(res, 401, { error: `비밀번호가 맞지 않습니다 · ${r.left}회 남음` });
  }
  if (p === '/api/admin/logout') { admin.logout(adminToken(req)); return send(res, 200, { message: '관리자 모드 종료' }, undefined, { 'Set-Cookie': 'um_admin=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0' }); }
  if (p === '/api/admin/password') {
    const r = admin.change(adminToken(req), String(body.old || ''), String(body.new || ''));
    return r.ok ? send(res, 200, { message: '비밀번호 변경됨' }) : send(res, 400, { error: r.message, field: 'password' });
  }
  // 예전 관리 API 주소는 관리자 인증 필요
  if (['/api/scan', '/api/refetch', '/api/goals', '/api/settings', '/api/sample'].includes(p) && !adminOk) return send(res, 401, { error: '관리자 인증이 필요합니다', admin: true });
  const ctx = { now: nowIso(), actor: { kind: 'person', org: body.actor?.org || null, name: body.actor?.name || '' } };
  const by = () => ({ org: '관리자', name: (ctx.actor.name || '').trim() || null });
  return serial(async () => {
    let result = {};
    if (p === '/api/jobs') {
      const input = body.input || {};
      if (input.cycle && !db.settings.cycles.includes(String(input.cycle).trim())) throw new E.UserError('등록된 수정고시 회차에서 선택하세요', { field: 'cycle' });
      const job = E.createJob(db, ctx, input);
      createFolders(job);
      result = { jobId: job.id, message: ['수정 시작', nextStep(job.id)].filter(Boolean).join(' · ') };
    } else if (p === '/api/textbook') {
      const tb = E.setTextbookInfo(db, ctx, body);
      result = { textbookId: tb.id, message: '저장됨' };
    } else if (p === '/api/act') {
      const a = body.action || {};
      if (ADMIN_ACTIONS.has(a.type) && !adminOk) return send(res, 401, { error: '관리자 인증이 필요합니다', admin: true });
      if (REQUIRE_EXPECT.has(a.type) && !a.expect) throw new E.UserError('처리 대상 정보가 없습니다. 화면을 새로 고친 뒤 다시 처리하세요');
      const job = E.act(db, ctx, a);
      const jid = job?.id || a.jobId;
      result = { jobId: jid, message: ['처리됨', nextStep(jid)].filter(Boolean).join(' · ') };
    } else if (p === '/api/scan' || p === '/api/admin/scan') {
      const out = await scan(db, adapter, { now: ctx.now });
      if (!out.error) db.lastOkScan = ctx.now;
      await retrySizes(ctx.now);
      result = { message: out.error ? 'OneDrive 연결 안 됨: ' + out.error : `조회 완료 · 신규 등록 ${out.registered}건, 확인 필요 ${out.unmatched}건, 업로드 확인 중 ${out.pending}건` };
    } else if (p === '/api/refetch' || p === '/api/admin/refetch') {
      // 수동 재조회: 자동 재시도가 멈췄어도 즉시 다시 시도
      if (body.fileId) {
        const f = db.files.find((x) => x.id === body.fileId);
        if (f) Object.assign(f, { sizePaused: false, sizeNextAt: null });
        const r = await refetchFile(db, adapter, ctx, body.fileId);
        if (f) { f.sizeLastAt = ctx.now; if (r.gone) f.sizeGone = true; }
        if (!r.ok) throw new E.UserError(r.message);
        result = { message: '다시 읽기 완료 · 용량 확인됨' };
      } else {
        const mf = db.metaFailures.find((x) => x.id === body.failureId);
        if (mf && !mf.resolvedAt) Object.assign(mf, { paused: false, nextAt: null });
        await scan(db, adapter, { now: ctx.now });
        if (mf && !mf.resolvedAt) throw new E.UserError('아직 파일 정보를 못 읽었습니다. 자동으로 다시 읽기 시작했습니다');
        await scan(db, adapter, { now: ctx.now });
        result = { message: mf?.resolution === 'gone' ? '다시 읽기 완료 · 폴더에 파일이 없습니다' : '다시 읽기 완료 · 파일 정보 확인됨' };
      }
    } else if (p === '/api/goals' || p === '/api/admin/goals') {
      // 주간 목표: AI랩이 쓰는 목표 문장 1줄 + 교과서별 목표 단계·기한·메모
      const ws = String(body.weekStart || '');
      if (!/^\d{4}-\d{2}-\d{2}T/.test(ws)) throw new E.UserError('주 정보를 확인하세요');
      const title = String(body.title || '').trim().slice(0, 80);
      const STAGES = ['test', 'review', 'final', 'prod'];
      const seen = new Set();
      const items = (Array.isArray(body.items) ? body.items : (body.jobIds || []).map((jobId) => ({ jobId }))).filter((it) => {
        const j = E.jobById(db, it?.jobId); if (!j || j.closedAt || seen.has(it.jobId)) return false; seen.add(it.jobId); return true;
      }).map((it) => ({ jobId: it.jobId, stage: STAGES.includes(it.stage) ? it.stage : 'test', due: /^\d{4}-\d{2}-\d{2}$/.test(it.due || '') ? it.due : '', note: String(it.note || '').trim().slice(0, 80) }));
      if (!title && items.length) throw new E.UserError('목표 문장을 입력하세요', { field: 'goalTitle' });
      const before = (db.goals || []).find((g) => g.weekStart === ws);
      db.goals = (db.goals || []).filter((g) => g.weekStart !== ws);
      db.goals.push({ weekStart: ws, title, items, jobIds: items.map((x) => x.jobId), setAt: ctx.now, setBy: by() });
      db.settingsLog.push({ at: ctx.now, by: by(), key: '주간 목표', from: before ? `${before.title || ''} ${before.jobIds.length}건`.trim() : '없음', to: `${title} ${items.length}건`.trim() });
      result = { message: `주간 목표 저장 · 교과서 ${items.length}건` };
    } else if (p === '/api/settings' || p === '/api/admin/settings') {
      // 한 번에 한 항목, 변경 전 값을 함께 보내야 저장(다른 사람이 먼저 바꿨으면 거부). 이전 값·처리 시각 기록
      const key = body.key, cur = db.settings;
      const was = { cycle: cur.cycle, addCycle: null, jsonOwnerOrg: cur.jsonOwnerOrg, oneDrive: JSON.stringify(cur.oneDrive || {}) };
      if (!(key in was)) throw new E.UserError('바꿀 설정을 선택하세요');
      if (key !== 'addCycle' && String(body.from ?? '') !== String(was[key] ?? '')) throw new E.UserError('그사이 설정이 바뀌었습니다. 화면을 새로 고친 뒤 다시 확인하세요');
      let to;
      if (key === 'cycle') {
        to = String(body.value || '').trim();
        if (!cur.cycles.includes(to)) throw new E.UserError('등록된 회차에서 선택하세요', { field: 'cycle' });
        cur.cycle = to;
      } else if (key === 'addCycle') {
        to = String(body.value || '').trim();
        if (!to || SAFE_NAME.test(to)) throw new E.UserError('회차 이름에 폴더 이름으로 쓸 수 없는 문자가 있습니다', { field: 'addCycle' });
        if (cur.cycles.includes(to)) throw new E.UserError('이미 있는 회차입니다', { field: 'addCycle' });
        cur.cycles.push(to);
      } else if (key === 'jsonOwnerOrg') {
        to = String(body.value || '');
        if (!['AI랩', '스퀘어네트'].includes(to)) throw new E.UserError('담당 조직을 선택하세요', { field: 'jsonOwnerOrg' });
        cur.jsonOwnerOrg = to;
      } else if (key === 'oneDrive') {
        const site = String(body.value?.site || '').trim().replace(/\/$/, ''), root = String(body.value?.root || '').trim().replace(/\/$/, '');
        if (!ODSITE.test(site)) throw new E.UserError('SharePoint 주소 형식이 아닙니다 (https://….sharepoint.com/…)', { field: 'odSite' });
        if (!root.startsWith('/')) throw new E.UserError('폴더 경로는 /로 시작해야 합니다', { field: 'odRoot' });
        cur.oneDrive = { site, root };
        to = JSON.stringify(cur.oneDrive);
      }
      db.settingsLog.push({ at: ctx.now, by: by(), key, from: was[key], to });
      result = { message: '저장됨' };
    } else if (p === '/api/admin/check') {
      // 감시 폴더 연결 확인(파일 목록 조회만, 기존 이력은 바꾸지 않음)
      try { const items = await adapter.list({}); result = { ok: true, message: `감시 폴더 연결 정상 · 파일 ${items.length}개 확인` }; }
      catch (e) { result = { ok: false, message: '감시 폴더 연결 실패 · ' + e.message }; }
      return send(res, 200, result);
    } else if (p === '/api/sample' || p === '/api/admin/sample') {
      if (!DEV) throw new E.UserError('개발 환경에서만 사용할 수 있습니다');
      if (body.type === 'reset') { const keep = db.settings.oneDrive; db = await seed(DRIVE_ROOT, ctx.now); db.settings.oneDrive = keep; migrate(); result = { message: '샘플 데이터를 다시 만들었습니다' }; }
      else if (body.type === 'metaFail' || body.type === 'sizeFail') {
        const j = E.jobById(db, body.jobId);
        if (!j || !j.targets.digital) throw new E.UserError('전자저작물 작업을 선택하세요');
        const slot = body.type === 'metaFail' ? 'update_json' : 'update_zip';
        const f = E.curFiles(db, j, 'digital').find((x) => x.slot === slot);
        const rel = f ? f.path : `${E.contentPath(db, j, 'digital', slot)}/${slot === 'update_json' ? 'update.json' : 'update.zip'}`;
        db.simulate[body.type === 'metaFail' ? 'metaFail' : 'sizeUnknown'].push(rel);
        if (body.type === 'sizeFail' && f) Object.assign(f, { size: null, sizeRetry: 0, sizePaused: false, sizeNextAt: null });
        await scan(db, adapter, { now: ctx.now });
        result = { message: `임의 오류 발생 · ${rel}` };
      }
      else { const r = await sampleAction(db, DRIVE_ROOT, adapter, body, ctx.now); result = { message: `샘플 동작 완료 · ${r}` }; }
    } else return send(res, 404, { error: 'not found' });
    save();
    send(res, 200, result);
  }).catch((e) => {
    if (e instanceof E.UserError) return userErr(res, e);
    if (e instanceof Error && p.endsWith('/sample')) return send(res, 400, { error: e.message });
    console.error(e); send(res, 500, { error: '서버 오류: ' + e.message });
  });
}

// 크기 미확인 파일 자동 재조회: 실패할수록 간격을 늘리고 정해진 횟수 뒤 멈춤(수동 재조회로 재개). 성공하면 자동 해제
async function retrySizes(now) {
  for (const f of db.files) if (f.size == null && !f.supersededBy && !f.sizePaused && !f.sizeGone) {
    if (f.sizeNextAt && now < f.sizeNextAt) continue;
    const r = await refetchFile(db, adapter, { now }, f.id);
    f.sizeLastAt = now;
    if (r.ok) { f.sizeRetry = 0; f.sizeNextAt = null; continue; }
    if (r.gone) { f.sizeGone = true; continue; }
    f.sizeRetry = (f.sizeRetry || 0) + 1;
    if (f.sizeRetry >= RETRY_MAX) f.sizePaused = true; else f.sizeNextAt = nextRetryAt(now, f.sizeRetry);
  }
}
// 주기적 조회(OneDrive 변경 감지)
setInterval(() => serial(async () => {
  const before = db.events.length;
  const out = await scan(db, adapter, { now: nowIso() });
  if (!out.error) db.lastOkScan = nowIso();
  await retrySizes(nowIso());
  if (db.events.length !== before || db.lastScan) save();
}).catch((e) => console.error('scan', e.message)), POLL_SEC * 1000);

server.listen(PORT, HOST, () => {
  console.log(`업데이트 통합 관리 V1 · http://${HOST === '0.0.0.0' ? 'localhost' : HOST}:${PORT}${ACCESS_KEY ? '/?key=' + ACCESS_KEY : ''}`);
  console.log(`모드: ${SAMPLE ? '샘플' : adapter.kind} · 감시 폴더: ${adapter.root} · 조회 주기 ${POLL_SEC}초`);
});
