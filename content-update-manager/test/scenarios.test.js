// 요청서 19장 검증 기준 시나리오 테스트 — node --test test/
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import * as E from '../src/engine.js';
import { scan, identify } from '../src/detector.js';
import { createLocalAdapter } from '../src/adapters/localFolder.js';
import { writeDriveFile, fileNameFor, seed } from '../src/sample.js';

let clock = Date.parse('2026-11-17T01:00:00Z');
const tick = (min = 10) => new Date((clock += min * 60e3)).toISOString();
const P = (org, name = '홍길동') => ({ now: tick(), actor: { kind: 'person', org, name } });

function setup(books = []) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'um-'));
  const db = E.newDb();
  for (const [code, title, approval, versions] of books) db.textbooks.push({ id: E.nextId(db, 'tb'), code, level: '중', subject: '영어', title, approval, versions: versions || [] });
  const ad = createLocalAdapter(root);
  const sync = async () => { const at = tick(); await scan(db, ad, { now: at }); return scan(db, ad, { now: at }); };
  const put = (job, c, slot, size = 1000, tag = Math.random(), name) => writeDriveFile(root, `${E.contentPath(db, job, c, slot)}/${name || fileNameFor(c, slot)}`, size, tag, new Date(clock - 3600e3).toISOString());
  const tasks = (job) => E.derive(db, job, tick(0)).tasks;
  const has = (job, kind, content) => tasks(job).some((t) => t.kind === kind && (!content || t.content === content));
  const act = (org, a) => E.act(db, P(org), a);
  const create = (code, targets, extra = {}) => E.createJob(db, P('편집팀'), { textbookId: db.textbooks.find((t) => t.code === code).id, targets, assignee: '김편집', ...extra });
  return { root, db, ad, sync, put, tasks, has, act, create };
}
const V2 = [['V1', []], ['V2', ['A 수정'], 1000000]].map(([version, items, zipSize]) => ({ version, items, zipSize: zipSize ?? null }));
async function digitalReady(c, job, zip = 1000500, opt = {}) {
  c.put(job, 'digital', 'web_zip'); c.put(job, 'digital', 'download_zip');
  if (job.kind === '신규') c.put(job, 'digital', 'admin_form');
  else { c.put(job, 'digital', 'update_zip', zip); if (!opt.noJson) c.put(job, 'digital', 'update_json'); }
  await c.sync();
}

test('A1·A2·A3·A4 수정 대상 선택과 의존 관계', () => {
  assert.deepEqual(E.normalizeTargets({ digital: true }), { ebook: false, digital: true, connecting: false });
  assert.deepEqual(E.normalizeTargets({ connecting: true }), { ebook: false, digital: false, connecting: true });
  assert.deepEqual(E.normalizeTargets({ ebook: true, digital: false, connecting: false }), { ebook: true, digital: true, connecting: true });
  const c = setup([['M1', '중학 영어 1', '검정', V2], ['M9', '중학 영어 9', '검정', V2]]);
  const j = c.create('M1', { digital: true });
  assert.ok(!c.tasks(j).some((t) => ['ebook_upload', 'conn_upload', 'deliver'].includes(t.kind)), '전자저작물 단독 수정에 이북·커넥팅북 업무 없음');
  const j2 = c.create('M9', { connecting: true });
  assert.throws(() => c.create('M1', { connecting: true }), /이미 진행 중/, '같은 회차 중복 작업 방지');
  assert.ok(c.has(j2, 'conn_upload') && !c.has(j2, 'register'));
});

test('B6~B9 블루가 이북 업로드 → 자동 등록 → 편집팀 전달 / 커넥팅북 병행', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { ebook: true });
  assert.ok(c.has(j, 'ebook_upload') && !c.has(j, 'conn_upload'), '이북 전에는 커넥팅북 대기');
  c.put(j, 'ebook', null);
  const r = await c.sync();
  assert.equal(r.registered, 1);
  assert.equal(j.ebookRev, 1);
  assert.ok(c.has(j, 'deliver'), '편집팀 전달 업무 활성화');
  assert.ok(c.has(j, 'conn_upload'), '커넥팅북 수정 병행 활성화(27)');
  c.put(j, 'connecting', null);
  await c.sync();
  assert.ok(c.has(j, 'stage', 'connecting'), '커넥팅북 업로드 → 스퀘어네트 반영 업무(9)');
  assert.ok(!c.tasks(j).some((t) => t.orgs.includes('AI랩') && t.kind !== 'assign'), '커넥팅북에 AI랩 중계 업무 없음');
});

test('B10·B11·B13 중복 감지·실제 변경·업로드 미완료', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { connecting: true });
  c.put(j, 'connecting', null, 5000, 'x');
  const first = await scan(c.db, c.ad, { now: tick() });
  assert.equal(first.registered, 0, '처음 본 파일은 다음 조회까지 보류(업로드 중일 수 있음)');
  assert.equal(first.pending, 1);
  await c.sync();
  assert.equal(c.db.files.length, 1);
  await c.sync(); await c.sync();
  assert.equal(c.db.files.length, 1, '반복 감지로 중복 등록 없음');
  const abs = path.join(c.root, E.contentPath(c.db, j, 'connecting'), 'connectingbook.zip');
  const t = new Date(); fs.utimesSync(abs, t, t); await c.sync();
  assert.equal(c.db.files.length, 1, '수정시각만 바뀐 같은 내용은 새 이력 아님');
  c.put(j, 'connecting', null, 5000, 'y'); // 같은 크기, 내용만 변경
  await c.sync();
  assert.equal(c.db.files.length, 2, '같은 크기라도 내용이 바뀌면 새 파일 이력');
  assert.ok(c.db.files[0].supersededBy, '이전 이력 보존');
});

test('B12 파일 식별 실패 → 해당 파일만 확인 요청 후 수동 연결', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { ebook: true });
  writeDriveFile(c.root, `${E.DEFAULT_CYCLE}/중학/영어1_최종본/이북/ebook.zip`, 3000, 'z', new Date(clock - 3600e3).toISOString());
  await c.sync();
  assert.equal(c.db.unmatched.length, 1);
  assert.equal(c.db.unmatched[0].reason, '교과서 식별 실패');
  assert.ok(E.globalTasks(c.db).some((t) => t.kind === 'unmatched'));
  assert.equal(j.ebookRev, 0, '자동 연결하지 않음');
  c.act('편집팀', { type: 'linkUnmatched', unmatchedId: c.db.unmatched[0].id, jobId: j.id, content: 'ebook' });
  assert.equal(j.ebookRev, 1);
  assert.ok(c.has(j, 'deliver'));
  assert.equal(identify(c.db, '2027년 3월 수정고시 최종파일/중학/중학 영어 1/이북/a.zip').reason, '수정고시 회차 불명확');
  assert.equal(identify(c.db, `${E.DEFAULT_CYCLE}/고등/중학 영어 1/이북/a.zip`).reason, '학교급 폴더 불일치');
  assert.equal(identify(c.db, `${E.DEFAULT_CYCLE}/중학/a.zip`).reason, '폴더 위치 확인 불가');
  c.db.settings.rootName = E.DEFAULT_CYCLE; // 회차 폴더를 감시 루트로 동기화한 경우
  assert.equal(identify(c.db, '중학/중학 영어 1/이북/a.zip').job.id, j.id);
  c.db.settings.rootName = null;
});

test('C14·C17 신규 교과서는 업데이트 ZIP·JSON 없이 진행', async () => {
  const c = setup([['N1', '고등 정보', '검정', []]]);
  const j = c.create('N1', { digital: true });
  assert.equal(j.kind, '신규');
  assert.deepEqual(E.requiredSlots(c.db, j), ['web_zip', 'download_zip', 'admin_form']);
  await digitalReady(c, j);
  assert.ok(c.has(j, 'stage', 'digital'));
  assert.equal(E.cumulativeCheck(c.db, j).state, 'na');
});

test('C15 기존 수정 검정교과서 JSON 누락 → 서버 반영·검수 제한', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { digital: true });
  await digitalReady(c, j, 1000500, { noJson: true });
  const reg = c.tasks(j).find((t) => t.kind === 'register');
  assert.ok(reg && reg.issue && reg.reason.includes('업데이트 JSON'));
  assert.ok(!c.has(j, 'stage') && !c.has(j, 'review'));
});

test('C16 인정교과서 공통 JSON: 항목 추가와 서버 반영 구분', async () => {
  const c = setup([['A1', '고등 진로 영어', '인정', V2]]);
  const j = c.create('A1', { digital: true });
  assert.ok(!E.requiredSlots(c.db, j).includes('update_json'));
  await digitalReady(c, j, 1000500, { noJson: true });
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'digital' });
  assert.ok(c.has(j, 'json_add') && !c.has(j, 'review'));
  c.act('AI랩', { type: 'jsonAdd', jobId: j.id, zipUrl: 'https://x.test/a.zip' });
  assert.equal(E.jsonState(c.db, j), 'added');
  assert.ok(c.has(j, 'json_deploy') && !c.has(j, 'review'), '항목 추가만으로 검수 진행 안 함');
  c.act('AI랩', { type: 'jsonDeploy' });
  assert.ok(c.has(j, 'review'));
});

test('D18~D23 누적 수정 상속·용량 감소·크기 조회 실패', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { digital: true }, { newItems: ['B 수정'] });
  assert.equal(j.version, 'V3');
  const items = E.cumulativeItems(c.db, j);
  assert.deepEqual(items.inherited.map((x) => x.text), ['A 수정'], 'V2 누적 항목 자동 상속');
  assert.deepEqual(items.added.map((x) => x.text), ['B 수정']);
  await digitalReady(c, j, 962000);
  const s = E.sizeCheck(c.db, j);
  assert.equal(s.state, 'decrease'); assert.equal(s.pct, 3.8);
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'digital' });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { digital: { result: 'ok' } } });
  const fin = c.tasks(j).find((t) => t.kind === 'finalize');
  assert.ok(fin.blocked, '누적 확인·용량 경고 미처리 시 확정 제한(22)');
  assert.throws(() => c.act('편집팀', { type: 'finalize', jobId: j.id }));
  const uz = E.cumulativeCheck(c.db, j).file;
  c.act('편집팀', { type: 'sizeAck', jobId: j.id, fileId: uz.id, reason: '미사용 이미지 정리' });
  assert.ok(c.tasks(j).find((t) => t.kind === 'finalize').blocked, '용량 확인과 누적 확인은 별개(21)');
  c.act('편집팀', { type: 'cumulative', jobId: j.id, fileId: uz.id });
  assert.ok(!c.tasks(j).find((t) => t.kind === 'finalize').blocked);
  // 23: 크기 조회 실패는 감소 오류가 아님
  const c2 = setup([['M2', '중학 영어 2', '검정', V2]]);
  const j2 = c2.create('M2', { digital: true });
  c2.db.simulate.sizeUnknown.push(`${E.contentPath(c2.db, j2, 'digital', 'update_zip')}/update.zip`);
  await digitalReady(c2, j2, 500);
  assert.equal(E.sizeCheck(c2.db, j2).state, 'unknown');
  assert.ok(c2.has(j2, 'size_unknown') && !c2.has(j2, 'size'));
  assert.ok(c2.has(j2, 'cumul'), '누적 확인은 유지');
  // 증가해도 누적 확인 필요
  const c3 = setup([['M3', '중학 영어 3', '검정', V2]]);
  const j3 = c3.create('M3', { digital: true });
  await digitalReady(c3, j3, 1200000);
  assert.equal(E.sizeCheck(c3.db, j3).state, 'ok');
  assert.ok(c3.has(j3, 'cumul'));
});

test('D24 같은 버전 재제작은 회차, 새 버전은 완료 후에만', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { digital: true });
  await digitalReady(c, j);
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'digital' });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { digital: { result: 'fix', note: '링크 오류' } } });
  assert.equal(j.rounds.digital, 2);
  assert.ok(c.has(j, 'register'));
  c.put(j, 'digital', 'update_zip', 1000700);
  await c.sync();
  assert.equal(j.version, 'V3', '재제작해도 V4 생성 안 함');
  assert.ok(c.has(j, 'stage', 'digital'), '수정본 등록 → 스퀘어네트 재반영');
  assert.equal(j.reviews.length, 1, '이전 검수 기록 보존(33)');
});

test('E25~E28 이북 재수정 → 영향 콘텐츠만 재작업, 기준 이북 불일치 확정 제한', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { ebook: true });
  c.put(j, 'ebook', null, 9000, 'e1'); await c.sync();
  c.act('편집팀', { type: 'deliver', jobId: j.id });
  c.put(j, 'connecting', null); await digitalReady(c, j);
  assert.ok(E.curFiles(c.db, j, 'digital').every((f) => f.slot === 'update_json' || f.baseEbookRev === 1));
  for (const x of ['digital', 'connecting']) c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: x });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { ebook: { result: 'ok' }, digital: { result: 'ok' } } });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { connecting: { result: 'ok' } } });
  const uz = E.cumulativeCheck(c.db, j).file; c.act('편집팀', { type: 'cumulative', jobId: j.id, fileId: uz.id });
  assert.ok(c.has(j, 'finalize') && !c.tasks(j).find((t) => t.kind === 'finalize').blocked);
  // 이북 재수정
  c.put(j, 'ebook', null, 9000, 'e2'); await c.sync();
  assert.equal(j.ebookRev, 2);
  assert.equal(j.rounds.digital, 2); assert.equal(j.rounds.connecting, 2); assert.equal(j.rounds.ebook, 2);
  assert.ok(c.has(j, 'deliver') && c.has(j, 'conn_upload') && !c.has(j, 'finalize'));
  const gate = E.finalizeGate(c.db, j);
  assert.ok(!gate.items.find((i) => i.key === 'base').ok, '기준 이북 불일치');
  assert.ok(!E.reviewOk(c.db, j, 'ebook'), '이전 검수를 최신 이북 검수로 인정 안 함');
  assert.equal(j.reviews.length, 3, '기존 검수 이력 보존');
});

test('E29 커넥팅북만 수정 시 다른 콘텐츠 재작업 없음 / F32 수정 필요는 해당 콘텐츠만', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { digital: true, connecting: true });
  await digitalReady(c, j); c.put(j, 'connecting', null); await c.sync();
  for (const x of ['digital', 'connecting']) c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: x });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { digital: { result: 'ok' } } });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { connecting: { result: 'fix', note: '실행 오류' } } });
  assert.equal(j.rounds.digital, 1);
  assert.ok(E.reviewOk(c.db, j, 'digital'), '다른 콘텐츠의 유효 검수 유지');
  assert.ok(c.has(j, 'conn_upload'));
});

test('F30·F31·F34·F35 서버 반영 구분, 최신 파일 검수만 인정, 확정 후 변경 시 재확정', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { digital: true });
  await digitalReady(c, j);
  assert.ok(!E.stagingValid(c.db, j, 'digital'), 'OneDrive 존재 ≠ 서버 반영');
  assert.ok(!c.has(j, 'review'));
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'digital' });
  assert.ok(c.has(j, 'review'), '업로드 완료 → 편집팀 검수 활성화');
  c.act('편집팀', { type: 'review', jobId: j.id, results: { digital: { result: 'ok' } } });
  const uz = E.cumulativeCheck(c.db, j).file; c.act('편집팀', { type: 'cumulative', jobId: j.id, fileId: uz.id });
  c.act('편집팀', { type: 'finalize', jobId: j.id });
  assert.ok(c.has(j, 'prod'));
  c.put(j, 'digital', 'web_zip', 1000, 'changed'); await c.sync();
  assert.ok(!E.finalizeValid(c.db, j), '확정 후 파일 변경 → 확정 무효');
  assert.ok(!c.has(j, 'prod') && c.has(j, 'stage', 'digital'));
  assert.ok(E.derive(c.db, j, tick(0)).issues.some((i) => i.kind === 'refinalize'));
  assert.ok(!E.reviewOk(c.db, j, 'digital'));
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'digital' });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { digital: { result: 'ok' } } });
  c.act('편집팀', { type: 'finalize', jobId: j.id });
  c.act('스퀘어네트', { type: 'prod', jobId: j.id });
  c.act('편집팀', { type: 'prodConfirm', jobId: j.id });
  assert.ok(j.closedAt);
  assert.equal(c.db.textbooks[0].versions.at(-1).version, 'V3', '완료 시 버전 이력 기록');
  assert.equal(c.tasks(j).length, 0, '완료 업무는 목록에서 제거');
});

test('G37·G38·G39 조직 선택은 인증 아님, 중요 작업은 처리자 기록, 자동/사람 구분', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { digital: true });
  await digitalReady(c, j);
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'digital' });
  assert.throws(() => E.act(c.db, { now: tick(), actor: { kind: 'person', org: '편집팀', name: '' } }, { type: 'review', jobId: j.id, results: { digital: { result: 'ok' } } }), /처리자 이름/);
  c.act('편집팀', { type: 'review', jobId: j.id, results: { digital: { result: 'ok' } } });
  const ev = c.db.events.find((e) => e.type === 'reviewed');
  assert.equal(ev.actor.kind, 'person'); assert.equal(ev.actor.verified, false); assert.equal(ev.actor.name, '홍길동');
  assert.equal(c.db.events.find((e) => e.type === 'file_registered').actor.kind, 'system');
  assert.throws(() => c.act('편집팀', { type: 'review', jobId: j.id, results: { digital: { result: 'ok' } } }), /이미 처리/, '같은 처리 반복 불가');
});

test('H43 금주 진행사항 중복 집계 없음 + 샘플 데이터 생성', async () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'um-seed-'));
  const now = new Date().toISOString();
  const db = await seed(root, now);
  assert.equal(db.jobs.length, 12);
  const { tasks } = E.allTasks(db, now);
  const w = E.weekly(db, now, tasks);
  const ws = E.weekStartKst(now);
  const staged = db.jobs.flatMap((j) => j.staging.filter((s) => s.at >= ws).map((s) => `${j.id}|${s.content}|${s.round}`));
  assert.equal(w.staged, new Set(staged).size);
  assert.ok(tasks.some((t) => t.kind === 'unmatched'));
  assert.ok(tasks.some((t) => t.kind === 'size'));
  assert.ok(tasks.some((t) => t.kind === 'meta'));
  assert.ok(tasks.some((t) => t.kind === 'finalize'));
  assert.ok(tasks.some((t) => t.kind === 'prod'));
  assert.ok(db.jobs.some((j) => j.closedAt));
});

test('2차: 처리 대상 대조(expect)와 되돌리기(undo)', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { ebook: true });
  c.put(j, 'ebook', null, 9000, 'e1'); await c.sync();
  // 이북 수정본 1을 보고 있다가 그사이 수정본 2가 올라오면 전달 처리 거부
  c.put(j, 'ebook', null, 9000, 'e2'); await c.sync();
  assert.throws(() => c.act('편집팀', { type: 'deliver', jobId: j.id, expect: { ebookRev: 1 } }), /바뀌었습니다/);
  c.act('편집팀', { type: 'deliver', jobId: j.id, expect: { ebookRev: 2 } });
  assert.ok(E.deliveryValid(j));
  // 잘못 누른 전달 되돌리기 → 전달 업무 다시 열림, 기록은 보존
  c.act('편집팀', { type: 'undo', jobId: j.id, what: 'deliver' });
  assert.ok(!E.deliveryValid(j) && c.has(j, 'deliver'));
  assert.equal(j.deliveries.length, 1); assert.ok(j.deliveries[0].cancelled);
  // 서버 반영: 파일이 바뀐 뒤의 완료는 거부, 검수 전이면 되돌리기 가능
  c.act('편집팀', { type: 'deliver', jobId: j.id });
  c.put(j, 'connecting', null); await c.sync();
  const fpOld = E.fp(c.db, j, 'connecting');
  c.put(j, 'connecting', null, 1000, 'changed'); await c.sync();
  assert.throws(() => c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'connecting', expect: { round: j.rounds.connecting, fp: fpOld } }), /바뀌었습니다/);
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'connecting', expect: { round: j.rounds.connecting, fp: E.fp(c.db, j, 'connecting') } });
  assert.ok(c.has(j, 'review', 'connecting'));
  c.act('스퀘어네트', { type: 'undo', jobId: j.id, what: 'stage', content: 'connecting' });
  assert.ok(c.has(j, 'stage', 'connecting') && !c.has(j, 'review', 'connecting'));
  // 검수가 진행된 뒤에는 서버 반영 되돌리기 불가
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'connecting' });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { connecting: { result: 'ok' } } });
  assert.throws(() => c.act('스퀘어네트', { type: 'undo', jobId: j.id, what: 'stage', content: 'connecting' }), /되돌릴 수 없습니다/);
});

test('3차: 조회 실패는 누락 아님 · 전달/반영 처리자 필수 · 운영 반영 되돌리기 · 오래된 요청 거부', async () => {
  const c = setup([['M1', '중학 영어 1', '검정', V2]]);
  const j = c.create('M1', { digital: true });
  c.db.simulate.metaFail.push(`${E.contentPath(c.db, j, 'digital', 'update_json')}/update.json`);
  await digitalReady(c, j);
  const reg = c.tasks(j).find((t) => t.kind === 'register');
  assert.ok(reg && /파일 정보 확인 중/.test(reg.reason) && !reg.issue, '조회 실패는 누락·오류로 표시하지 않음');
  assert.ok(!c.has(j, 'stage'), '파일 확인 전에는 서버 반영 업무를 열지 않음');
  c.db.simulate.metaFail = []; await c.sync();
  assert.ok(c.has(j, 'stage'), '재조회로 확인되면 재업로드 없이 다음 단계 진행');
  // 처리자 이름 없으면 서버 반영 거부
  assert.throws(() => E.act(c.db, { now: tick(), actor: { kind: 'person', org: '스퀘어네트', name: '' } }, { type: 'stage', jobId: j.id, content: 'digital' }), /처리자 이름/);
  c.act('스퀘어네트', { type: 'stage', jobId: j.id, content: 'digital' });
  c.act('편집팀', { type: 'review', jobId: j.id, results: { digital: { result: 'ok' } } });
  const uz = E.cumulativeCheck(c.db, j).file; c.act('편집팀', { type: 'cumulative', jobId: j.id, fileId: uz.id });
  const fpBefore = E.jobFp(c.db, j);
  c.act('편집팀', { type: 'finalize', jobId: j.id, expect: { jobFp: fpBefore } });
  c.act('스퀘어네트', { type: 'prod', jobId: j.id, expect: { jobFp: fpBefore } });
  assert.ok(c.has(j, 'prod_confirm'));
  // 운영 반영 되돌리기 → 운영 반영 업무 복구, 확정은 유지
  c.act('스퀘어네트', { type: 'undo', jobId: j.id, what: 'prod' });
  assert.ok(c.has(j, 'prod') && !c.has(j, 'prod_confirm') && E.finalizeValid(c.db, j));
  // 확정 후 파일이 바뀌면 이전 화면 기준 운영 반영 요청 거부
  c.put(j, 'digital', 'web_zip', 1000, 'late-change'); await c.sync();
  assert.throws(() => c.act('스퀘어네트', { type: 'prod', jobId: j.id, expect: { jobFp: fpBefore } }), /바뀌었습니다|이미 처리/);
  assert.ok(!E.finalizeValid(c.db, j) && c.has(j, 'stage', 'digital'), '확정 무효 → 서버 반영부터 다시');
});
