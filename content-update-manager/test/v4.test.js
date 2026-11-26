// 4차 검증: 관리자 인증·API 보호·작업 등록 규칙·연동 오류 재시도 — node --test test/
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import * as E from '../src/engine.js';
import { scan, RETRY_MAX } from '../src/detector.js';
import { createLocalAdapter } from '../src/adapters/localFolder.js';
import { writeDriveFile, fileNameFor } from '../src/sample.js';
import { createAdmin } from '../src/admin.js';

const ROOT = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
let clock = Date.parse('2026-11-17T01:00:00Z');
const tick = (min = 10) => new Date((clock += min * 60e3)).toISOString();
const P = (org, name = '홍길동') => ({ now: tick(), actor: { kind: 'person', org, name } });
const V2 = [{ version: 'V1', items: [] }, { version: 'V2', items: ['A 수정'], zipSize: 1000000 }];
function setup() {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'um4-'));
  const db = E.newDb();
  const add = (code, title, versions = []) => db.textbooks.push({ id: E.nextId(db, 'tb'), code, level: '중', subject: '영어', title, approval: '검정', versions });
  add('M1', '중학 영어 1', V2); add('N1', '중학 영어 9', []);
  const ad = createLocalAdapter(root);
  const tb = (code) => db.textbooks.find((t) => t.code === code).id;
  return { root, db, ad, tb };
}

// ───────── 작업 등록 ─────────
test('9·10 이북 선택 시 실제 저장값은 세 콘텐츠 모두 + 후속 업무도 세 콘텐츠 기준', () => {
  const { db, tb } = setup();
  const j = E.createJob(db, P('편집팀'), { textbookId: tb('M1'), targets: { ebook: true } }); // 화면에서 비활성 체크박스가 빠져도
  assert.deepEqual(j.targets, { ebook: true, digital: true, connecting: true });
  assert.deepEqual(j.selected, j.targets, '저장된 선택값도 서버 기준과 일치');
  const d = E.derive(db, j, tick(0));
  assert.deepEqual(Object.keys(d.contents).sort(), ['connecting', 'digital', 'ebook']);
  assert.deepEqual(E.flow(db, j).lanes.map((l) => l.content), ['ebook', 'digital', 'connecting']);
});

test('11 커넥팅북 단독 수정에도 이번 수정 사항 기록', () => {
  const { db, tb } = setup();
  const j = E.createJob(db, P('편집팀'), { textbookId: tb('M1'), targets: { connecting: true }, newItems: ['3단원 활동 링크 수정'] });
  assert.equal(j.version, null);
  assert.deepEqual(j.newItems, ['3단원 활동 링크 수정']);
});

test('12·13 신규/수정 판단은 버전 + 작업 이력, 같은 회차 진행 중 작업만 중복 차단', () => {
  const { db, tb } = setup();
  const j1 = E.createJob(db, P('편집팀'), { textbookId: tb('N1'), targets: { digital: true } });
  assert.equal(j1.kind, '신규', '이력 없는 교과서');
  // 버전 배열은 비어 있지만 진행 중 작업이 있으므로 신규가 아님
  db.settings.cycles.push('2027년 6월 수정고시 최종파일');
  assert.throws(() => E.createJob(db, P('편집팀'), { textbookId: tb('N1'), kind: '신규', targets: { digital: true }, cycle: '2027년 6월 수정고시 최종파일' }), /기존 교과서 수정/);
  const j2 = E.createJob(db, P('편집팀'), { textbookId: tb('N1'), targets: { digital: true }, cycle: '2027년 6월 수정고시 최종파일' });
  assert.equal(j2.kind, '수정', '다른 회차의 새 버전은 등록 가능');
  assert.equal(j2.version, 'V2');
  try { E.createJob(db, P('편집팀'), { textbookId: tb('N1'), targets: { connecting: true } }); assert.fail(); }
  catch (e) { assert.match(e.message, /이미 진행 중/); assert.equal(e.data.jobId, j1.id, '기존 작업으로 이동할 수 있게 작업 번호 반환'); }
});

test('필드별 오류: 신규 교과서 입력 누락은 해당 필드로 알려줌', () => {
  const { db } = setup();
  try { E.createJob(db, P('편집팀'), { textbook: { level: '중', subject: '영어', title: '', code: 'X1', approval: '검정' }, targets: { digital: true } }); assert.fail(); }
  catch (e) { assert.equal(e.data.field, 'title'); }
  assert.equal(db.textbooks.length, 2, '실패한 등록은 교과서를 남기지 않음');
});

// ───────── 교과서 화면(GPT 시안 반영) ─────────
test('수정 범위 변경은 처리 시작 전까지만 · 이북 포함 시 세 콘텐츠 · 버전 재계산', async () => {
  const { db, ad, root, tb } = setup();
  const j = E.createJob(db, P('편집팀'), { textbookId: tb('M1'), targets: { connecting: true } });
  assert.equal(j.version, null);
  E.act(db, P('편집팀'), { type: 'setTargets', jobId: j.id, targets: { ebook: true }, items: ['B 수정'] });
  assert.deepEqual(j.targets, { ebook: true, digital: true, connecting: true });
  assert.equal(j.version, 'V3'); assert.deepEqual(j.newItems, ['B 수정']);
  assert.ok(E.derive(db, j, tick(0)).tasks.some((t) => t.kind === 'ebook_upload'), '후속 업무도 바뀐 범위 기준');
  writeDriveFile(root, `${E.contentPath(db, j, 'ebook')}/${fileNameFor('ebook')}`, 100, 'e', new Date(clock - 3600e3).toISOString());
  await scan(db, ad, { now: tick() }); await scan(db, ad, { now: tick() });
  assert.throws(() => E.act(db, P('편집팀'), { type: 'setTargets', jobId: j.id, targets: { digital: true } }), /진행되어/);
});

test('메모 삭제는 숨김+기록, 되돌리기 가능 / 교과서 현재 정보·편집 담당 저장과 변경 기록', () => {
  const { db, tb } = setup();
  const j = E.createJob(db, P('편집팀'), { textbookId: tb('M1'), targets: { digital: true }, assignee: '김편집' });
  E.act(db, P('편집팀'), { type: 'comment', jobId: j.id, text: '메모1' });
  const c = j.comments[0];
  E.act(db, P('편집팀'), { type: 'deleteComment', jobId: j.id, commentId: c.id });
  assert.ok(c.deletedAt && db.events.some((e) => e.type === 'comment_deleted'));
  E.act(db, P('편집팀'), { type: 'restoreComment', jobId: j.id, commentId: c.id });
  assert.ok(!c.deletedAt);
  const t = E.setTextbookInfo(db, P('편집팀'), { textbookId: tb('M1'), info: { printRun: '2', downloadVersion: 'Ver3', lastModified: '2026-11-19' }, editor: '박편집' });
  assert.equal(t.info.printRun, '2쇄');
  assert.equal(t.infoLog.length, 1);
  assert.equal(j.assignees['편집팀'], '박편집', '진행 중 작업 담당자도 변경');
  assert.throws(() => E.setTextbookInfo(db, P('편집팀'), { textbookId: tb('M1'), info: { lastModified: '11/19' } }), /형식/);
  assert.throws(() => E.setTextbookInfo(db, { now: tick(), actor: { kind: 'person', org: '편집팀', name: '' } }, { textbookId: tb('M1'), info: {} }), /처리자 이름/);
});

// ───────── 연동 오류 재시도 ─────────
test('17·18 조회 실패는 누락 아님 · 같은 오류 반복해도 이벤트·업무 1건 · 간격 증가 후 중단 · 파일 없음 구분', async () => {
  const { db, ad, root, tb } = setup();
  const j = E.createJob(db, P('편집팀'), { textbookId: tb('M1'), targets: { digital: true } });
  const rel = `${E.contentPath(db, j, 'digital', 'update_json')}/update.json`;
  writeDriveFile(root, rel, 100, 'a', new Date(clock - 3600e3).toISOString());
  db.simulate.metaFail.push(rel);
  for (let i = 0; i < 200; i++) await scan(db, ad, { now: tick(1) }); // 15초 주기 200번 ≒ 1분 간격으로 200분
  const m = db.metaFailures.find((x) => x.path === rel);
  assert.ok(m.count <= RETRY_MAX && m.paused, `자동 재시도 ${m.count}회 후 중단`);
  assert.equal(db.events.filter((e) => e.type === 'meta_failed').length, 1, '같은 오류 이벤트 1건');
  assert.equal(E.derive(db, j, tick(0)).tasks.filter((t) => t.kind === 'meta').length, 1, '업무도 1건');
  assert.ok(!E.missingSlots(db, j).length || E.metaPendingSlots(db, j).includes('update_json'), '누락이 아닌 확인 중');
  // 실제 파일이 사라지면 '파일 없음 확인'으로 해제(읽기 실패와 구분)
  db.simulate.metaFail = []; fs.rmSync(path.join(root, rel));
  await scan(db, ad, { now: tick() });
  assert.equal(m.resolution, 'gone');
});

// ───────── 관리자 인증(모듈) ─────────
test('관리자 인증: 해시 저장 · 오류 반복 잠금 · 미사용 만료 · 종료', () => {
  let now = 0;
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'um-adm-')), 'admin.json');
  const a = createAdmin({ file, envPassword: 'test-pass-1', idleMin: 30, now: () => now });
  assert.ok(!fs.existsSync(file), '환경변수 방식은 파일에 쓰지 않음');
  for (let i = 0; i < 4; i++) assert.equal(a.login('ip', 'x').ok, false);
  const lock = a.login('ip', 'x');
  assert.ok(lock.locked, '5회 실패 시 잠김');
  assert.ok(a.login('ip', 'test-pass-1').locked, '잠긴 동안 맞는 비밀번호도 거부');
  now += 6 * 60e3;
  const ok = a.login('ip', 'test-pass-1');
  assert.ok(ok.ok);
  assert.ok(a.check(ok.token));
  now += 31 * 60e3;
  assert.ok(!a.check(ok.token), '30분 미사용 시 만료');
  const t2 = a.login('ip', 'test-pass-1').token;
  a.logout(t2);
  assert.ok(!a.check(t2), '종료 후 접근 해제');
});

// ───────── 서버(API) ─────────
async function startServer(env) {
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'um-srv-'));
  const port = 5600 + Math.floor(Math.random() * 300);
  const p = spawn(process.execPath, [path.join(ROOT, 'server.js')], { env: { ...process.env, PORT: String(port), DATA_DIR: dataDir, ADMIN_PASSWORD: 'srv-pass-123', POLL_SEC: '3600', ...env }, stdio: ['ignore', 'pipe', 'pipe'] });
  await new Promise((ok, no) => { p.stdout.on('data', (d) => String(d).includes('http://') && ok()); p.on('exit', (c) => no(new Error('server exit ' + c))); setTimeout(() => no(new Error('timeout')), 20000); });
  const base = `http://127.0.0.1:${port}`;
  let cookie = '';
  const req = async (method, url, body, useCookie = true) => {
    const r = await fetch(base + url, { method, headers: { 'Content-Type': 'application/json', ...(useCookie && cookie ? { Cookie: cookie } : {}) }, body: body ? JSON.stringify(body) : undefined });
    const sc = r.headers.get('set-cookie'); if (sc && useCookie) cookie = sc.split(';')[0];
    return { status: r.status, body: await r.json().catch(() => ({})) };
  };
  return { p, req, dataDir, stop: () => p.kill() };
}

test('1·5·6·7·8 일반 이용은 로그인 없이, 관리자 기능은 인증 후에만(직접 API 호출 차단)', async () => {
  const s = await startServer({});
  try {
    const st = await s.req('GET', '/api/state');
    assert.equal(st.status, 200, '홈 데이터는 로그인 없이');
    for (const k of ['sysIssues', 'drive', 'unmatched', 'commonJson', 'recentFiles', 'metaFailures']) assert.ok(!(k in st.body), `일반 데이터에 ${k} 없음`);
    assert.ok(st.body.jobs.every((j) => !j.done), '완료 이력은 일반 데이터에 없음');
    assert.ok(st.body.textbooks.some((t) => t.versions.length), '검수에 필요한 이전 버전 정보는 유지');
    const tbFree = st.body.textbooks.find((t) => !t.activeJobs.length);
    const reg = await s.req('POST', '/api/jobs', { input: { textbookId: tbFree.id, targets: { ebook: true }, cycle: st.body.settings.cycle } });
    assert.equal(reg.status, 200, '작업 등록은 로그인 없이');
    const dup = await s.req('POST', '/api/jobs', { input: { textbookId: tbFree.id, targets: { digital: true }, cycle: st.body.settings.cycle } });
    assert.equal(dup.status, 400); assert.equal(dup.body.jobId, reg.body.jobId, '중복이면 기존 작업 번호');
    const badCycle = await s.req('POST', '/api/jobs', { input: { textbookId: tbFree.id, targets: { digital: true }, cycle: '오타 회차' } });
    assert.equal(badCycle.body.field, 'cycle', '목록에 없는 회차 거부');

    for (const [m, u, b] of [['GET', '/api/admin/state'], ['POST', '/api/admin/settings', { key: 'cycle', value: 'x' }], ['POST', '/api/settings', { cycle: 'x' }], ['POST', '/api/sample', { type: 'reset' }], ['POST', '/api/admin/goals', {}], ['POST', '/api/scan', {}], ['POST', '/api/act', { action: { type: 'linkUnmatched' } }]]) {
      assert.equal((await s.req(m, u, b)).status, 401, `${u} 인증 없이 차단`);
    }
    const db = JSON.parse(fs.readFileSync(path.join(s.dataDir, 'db.json'), 'utf8'));
    const closed = db.jobs.find((j) => j.closedAt), closedFile = db.files.find((f) => f.jobId === closed.id);
    assert.equal((await s.req('GET', '/api/job/' + closed.id)).status, 403, '완료 작업 상세 차단');
    assert.equal((await s.req('GET', '/api/file/' + closedFile.id)).status, 403, '완료 작업 파일 차단');
    const active = db.jobs.find((j) => !j.closedAt && db.files.some((f) => f.jobId === j.id && f.supersededBy == null));
    assert.equal((await s.req('GET', '/api/job/' + active.id)).status, 200, '진행 중 작업은 일반 사용자도');
    assert.equal((await s.req('POST', '/api/act', { action: { type: 'stage', jobId: active.id, content: 'digital' }, actor: { org: '스퀘어네트', name: 'a' } })).status, 400, '처리 대상(회차·파일) 없는 완료 요청 거부');

    assert.equal((await s.req('POST', '/api/admin/login', { password: 'wrong' })).status, 401);
    assert.equal((await s.req('POST', '/api/admin/login', { password: 'srv-pass-123' })).status, 200);
    assert.equal((await s.req('GET', '/api/admin/state')).status, 200, '인증 후 관리자 데이터');
    assert.equal((await s.req('GET', '/api/job/' + closed.id)).status, 200, '인증 후 완료 작업 상세');
    // 19 중요 설정은 변경 전 값과 함께 보낸 경우에만 저장 + 기록
    const ad = (await s.req('GET', '/api/admin/state')).body;
    assert.equal((await s.req('POST', '/api/admin/settings', { key: 'jsonOwnerOrg', value: '스퀘어네트' })).status, 400, '확인 단계 없는 즉시 저장 거부');
    assert.equal((await s.req('POST', '/api/admin/settings', { key: 'jsonOwnerOrg', value: '스퀘어네트', from: ad.settings.jsonOwnerOrg })).status, 200);
    const log = (await s.req('GET', '/api/admin/state')).body.settingsLog[0];
    assert.equal(log.from, 'AI랩'); assert.equal(log.to, '스퀘어네트');
    assert.equal((await s.req('POST', '/api/admin/settings', { key: 'oneDrive', value: { site: 'not-a-url', root: '/a' }, from: JSON.stringify(ad.settings.oneDrive) })).body.field, 'odSite', 'OneDrive 주소 형식 확인');
    assert.equal((await s.req('POST', '/api/admin/logout', {})).status, 200);
    assert.equal((await s.req('GET', '/api/admin/state')).status, 401, '종료 후 차단');
  } finally { s.stop(); }
});

test('20 운영 환경(NODE_ENV=production)에는 개발·테스트 기능 없음', async () => {
  const s = await startServer({ NODE_ENV: 'production' });
  try {
    assert.equal((await s.req('GET', '/api/state')).body.dev, false);
    await s.req('POST', '/api/admin/login', { password: 'srv-pass-123' });
    const r = await s.req('POST', '/api/admin/sample', { type: 'reset' });
    assert.equal(r.status, 400, '관리자여도 초기화 불가');
  } finally { s.stop(); }
});
