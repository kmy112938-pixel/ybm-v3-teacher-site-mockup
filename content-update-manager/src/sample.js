// 샘플 데이터·샘플 동작 (실제 연동 아님)
// 샘플 폴더(data/drive)에 실제 파일을 쓰고, 운영과 같은 감지기·처리 로직을 거쳐 상태를 만든다.
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { newDb, createJob, act, contentPath, jobById, nextId, kstDate, weekStartKst } from './engine.js';
import { scan } from './detector.js';
import { createLocalAdapter } from './adapters/localFolder.js';

export function writeDriveFile(root, rel, size, tag, atIso) {
  const abs = path.join(root, rel);
  fs.mkdirSync(path.dirname(abs), { recursive: true });
  const buf = Buffer.alloc(size);
  Buffer.from(`SAMPLE|${rel}|${tag}|`).copy(buf, 0);
  fs.writeFileSync(abs, buf);
  const t = new Date(atIso);
  fs.utimesSync(abs, t, t);
}

const DEFAULT_NAME = { ebook: 'ebook.zip', connecting: 'connectingbook.zip', web_zip: 'web.zip', download_zip: 'download.zip', update_zip: 'update.zip', update_json: 'update.json', admin_form: 'admin_bulk.xlsx' };
export const fileNameFor = (content, slot) => DEFAULT_NAME[content === 'digital' ? slot : content];

const TEXTBOOKS = [
  ['H0INF', '고', '정보', '고등 정보', '검정', []],
  ['M2ENG', '중', '영어', '중학 영어 2', '검정', [['V1', [], null], ['V2', ['2단원 듣기 음원 교체', '부록 어휘 목록 오탈자 수정'], 1250000]]],
  ['H0CEN', '고', '영어', '고등 진로 영어', '인정', [['V1', [], null]]],
  ['M3MAT', '중', '수학', '중학 수학 3', '검정', [['V1', [], null], ['V2', ['3단원 그래프 도구 링크 수정'], 2040000]]],
  ['M1TEC', '중', '기술가정', '중학 기술가정 1', '검정', [['V1', [], null]]],
  ['H0ENG', '고', '영어', '고등 영어', '검정', [['V1', [], null], ['V2', ['1단원 본문 음원 교체'], 1500000], ['V3', ['어휘 퀴즈 정답 오류 수정'], 1560000]]],
  ['M1ENG', '중', '영어', '중학 영어 1', '검정', [['V1', [], null], ['V2', ['4단원 대화문 삽화 교체'], 1700000]]],
  ['M2HAN', '중', '한문', '중학 한문', '검정', [['V1', [], null]]],
  ['H0MAT', '고', '수학', '고등 공통수학 1', '검정', [['V1', [], null], ['V2', ['함수 단원 활동지 교체'], 2300000]]],
  ['M0CAR', '중', '진로와 직업', '중학 진로와 직업', '인정', [['V1', [], null], ['V2', ['1단원 직업 탐색 영상 교체'], 640000]]],
  // 테스트용: 등록만 되어 있고 수정 작업은 없음
  ['M3ENG', '중', '영어', '중학 영어 3', '검정', [['V1', [], null]]],
];
// 초등 전자저작물 목록(사용자 제공 구글 시트 '전자저작물목록' 기준, 2026-11-23)
// [식별번호(업데이트 폴더명), 과목, 교과서명, 저자, 제작 업체, 현재 버전, 최근 업데이트일, 이전 이력]
const ELEM = [
  ['EE3K', '영어', '초등 영어3(김혜리)', '김혜리', '아만타', '1.0.5', '2026-08-05'],
  ['EE4K', '영어', '초등 영어4(김혜리)', '김혜리', '아만타', '1.0.7', '2026-08-05', [['V2', ['Lesson 3 챈트 영상 교체'], 1800000]]],
  ['EE5K', '영어', '초등 영어5(김혜리)', '김혜리', '아만타', '1.0.2', '2026-08-05'],
  ['EE6K', '영어', '초등 영어6(김혜리)', '김혜리', '아만타', '1.0.2', '2026-08-05'],
  ['EE3C', '영어', '초등 영어3(최희경)', '최희경', '아이스캔디', '1.8.0', '2026-09-21'],
  ['EE4C', '영어', '초등 영어4(최희경)', '최희경', '아이스캔디', '1.8.0', '2026-09-21'],
  ['EE5C', '영어', '초등 영어5(최희경)', '최희경', '아이스캔디', '1.6.5', '2026-11-03', [['V2', ['Lesson 2 노래 음원 교체'], 3100000]]],
  ['EE6C', '영어', '초등 영어6(최희경)', '최희경', '아이스캔디', '1.6.5', '2026-11-03'],
  ['EM31R', '수학', '초등 수학 3-1', '류희찬', '아이스캔디', '2.1.0', '2005-05-26'],
  ['EM32R', '수학', '초등 수학 3-2', '류희찬', '아이스캔디', '1.0.0', '2026-06-29'],
  ['EM41R', '수학', '초등 수학 4-1', '류희찬', '아이스캔디'],
  ['EM42R', '수학', '초등 수학 4-2', '류희찬', '아이스캔디', '1.0.0', '2026-06-29'],
  ['EM51R', '수학', '초등 수학 5-1', '류희찬', '아이스캔디'],
  ['EM52R', '수학', '초등 수학 5-2', '류희찬', '아이스캔디', '1.0.0', '2026-06-29'],
  ['EM61R', '수학', '초등 수학 6-1', '류희찬', '아이스캔디'],
  ['EM62R', '수학', '초등 수학 6-2', '류희찬', '아이스캔디'],
  ['ESS31N', '사회', '초등 사회 3-1', '남상준', '아이북스(레이팝)'],
  ['ESS32N', '사회', '초등 사회 3-2', '남상준', '아이북스(레이팝)', '2.1', '2026-06-05'],
  ['ESS41N', '사회', '초등 사회 4-1', '남상준', '아이북스(레이팝)'],
  ['ESS42N', '사회', '초등 사회 4-2', '남상준', '아이북스(레이팝)', '2.1', '2026-06-05'],
  ['ESS51N', '사회', '초등 사회 5-1', '남상준', '아이북스(레이팝)'],
  ['ESS52N', '사회', '초등 사회 5-2', '남상준', '아이북스(레이팝)', '2', '2026-06-04'],
  ['ESS61N', '사회', '초등 사회 6-1', '남상준', '아이북스(레이팝)'],
  ['ESS62N', '사회', '초등 사회 6-2', '남상준', '아이북스(레이팝)', '2.1', '2026-06-04'],
];

export async function seed(root, nowIso) {
  fs.rmSync(root, { recursive: true, force: true });
  fs.mkdirSync(root, { recursive: true });
  const db = newDb();
  const adapter = createLocalAdapter(root);
  const NOW = new Date(nowIso).getTime();
  const T = (d, h = 0) => new Date(NOW - d * 864e5 - h * 3600e3).toISOString();
  const P = (at, org, name) => ({ now: at, actor: { kind: 'person', org, name } });
  const ED = '편집팀', SQ = '스퀘어네트';

  const all = [...TEXTBOOKS, ...ELEM.map(([code, subject, title, , , , , vs = []]) => [code, '초', subject, title, '검정', [['V1', [], null], ...vs]])];
  for (const [code, level, subject, title, approval, vs] of all) {
    db.textbooks.push({
      id: nextId(db, 'tb'), code, level, subject, title, approval,
      versions: vs.map(([version, items, zipSize]) => ({ version, items, zipSize, completedAt: null, jobId: null, note: '이전 이력(샘플)' })),
    });
  }
  db.commonJson.entries.push({ id: nextId(db, 'je'), jobId: null, textbookCode: 'M0CAR', textbookTitle: '중학 진로와 직업', version: 'V2', zipUrl: 'https://cdn.example.com/sample/M0CAR_V2.zip', addedAt: T(60), addedBy: { org: 'AI랩', name: '(샘플)' }, deployedAt: T(60) });

  // 저자·개정 시기: Y클라우드(ybmcloud.com) 교과서 목록 기준
  const AUTHOR = {
    H0INF: ['정재화', '2022 개정'], M2ENG: ['박준언', '2022 개정'], H0CEN: ['박준언', '2015 개정'], M3MAT: ['류희찬', '2022 개정'],
    M1TEC: ['문성환', '2022 개정'], M3ENG: ['박준언', '2022 개정'], H0ENG: ['박준언', '2015 개정'],
    M1ENG: ['김은형', '2022 개정'], M2HAN: ['김용재', '2022 개정'], H0MAT: ['류희찬', '2022 개정'], M0CAR: ['장현진', '2022 개정'],
  };
  for (const t of db.textbooks) if (AUTHOR[t.code]) t.info = { author: AUTHOR[t.code][0], curriculum: AUTHOR[t.code][1] };
  // 초등: 저자·제작 업체·현재 버전·최근 업데이트일(시트 값 그대로, 빈칸은 비움)
  for (const [code, , , author, vendor, ver, date] of ELEM) {
    const t = db.textbooks.find((x) => x.code === code);
    t.info = { author, curriculum: '2022 개정', vendor, ...(ver ? { updateVersion: ver } : {}), ...(date ? { lastModified: date } : {}) };
  }
  // 현재 적용 정보 예시(사용자 확인 값, 기술가정 1권만)
  Object.assign(db.textbooks.find((t) => t.code === 'M1TEC').info, { printRun: '2쇄', downloadVersion: 'Ver3', updateVersion: 'Ver3', lastModified: '2026-11-19' });
  const tb = (code) => db.textbooks.find((t) => t.code === code).id;
  const job = (at, code, targets, assignee, extra = {}) => createJob(db, P(at, ED, assignee), { textbookId: tb(code), targets, assignee, ...extra });
  const sync = async (at) => { await scan(db, adapter, { now: at }); await scan(db, adapter, { now: at }); };
  const put = (at, j, content, slot, size, name) => writeDriveFile(root, `${contentPath(db, j, content, slot)}/${name || fileNameFor(content, slot)}`, size, at, at);
  const upload = async (at, j, content, slot, size, name) => { put(at, j, content, slot, size, name); await sync(at); };
  const digitalFiles = async (at, j, zipSize, opts = {}) => {
    put(at, j, 'digital', 'web_zip', opts.web || 420000);
    put(at, j, 'digital', 'download_zip', opts.download || 2600000);
    if (j.kind === '신규') put(at, j, 'digital', 'admin_form', 18000);
    else {
      put(at, j, 'digital', 'update_zip', zipSize);
      if (db.textbooks.find((t) => t.id === j.textbookId).approval === '검정' && !opts.noJson) put(at, j, 'digital', 'update_json', 2048);
    }
    await sync(at);
  };
  const A = (at, org, name, a) => act(db, P(at, org, name), a);

  // 신규 교과서 등록 → 스퀘어네트 스테이징 업로드 대기
  const j1 = job(T(1, 6), 'H0INF', { digital: true }, '이수진');
  await digitalFiles(T(0, 8), j1);

  // 기존 검정 수정: ZIP 용량 감소(3.8%) + 누적 확인 + 검수 대기
  const j2 = job(T(9), 'M2ENG', { digital: true }, '박지민', { newItems: ['5단원 본문 삽화 교체'] });
  await digitalFiles(T(4), j2, 1202500);
  A(T(3), SQ, '최현우', { type: 'stage', jobId: j2.id, content: 'digital' });

  // 기존 인정 수정: 스테이징 완료 → bookUpdate.json 반영 대기
  const j3 = job(T(8), 'H0CEN', { digital: true }, '김하늘', { newItems: ['2단원 진로 인터뷰 영상 교체'] });
  await digitalFiles(T(5), j3, 960000);
  A(T(2), SQ, '최현우', { type: 'stage', jobId: j3.id, content: 'digital' });

  // 전자저작물 단독 수정: 검수 대기 + 업데이트 ZIP 크기 조회 불가(비교 미실시)
  const j4 = job(T(6), 'M3MAT', { digital: true }, '박지민', { newItems: ['5단원 확률 시뮬레이션 수정'] });
  db.simulate.sizeUnknown.push(`${contentPath(db, j4, 'digital', 'update_zip')}/update.zip`);
  await digitalFiles(T(3), j4, 2100000);
  A(T(1), SQ, '최현우', { type: 'stage', jobId: j4.id, content: 'digital' });

  // 커넥팅북 단독 수정: 블루가 업로드 자동 등록 → 스퀘어네트 반영 대기
  const j5 = job(T(3), 'EE5C', { connecting: true }, '김하늘');
  await upload(T(1), j5, 'connecting', null, 5200000);

  // 이북 수정 → 세 콘텐츠 연계: 블루가 이북 업로드 자동 등록 → 편집팀 전달 / 커넥팅북 병행
  const j6 = job(T(4), 'EE4K', { ebook: true }, '이수진', { newItems: ['Lesson 5 본문 오탈자 수정'] });
  await upload(T(0, 5), j6, 'ebook', null, 8800000);

  // 파일 자동 연결 실패(교과서 식별 불가 폴더)
  writeDriveFile(root, `${db.settings.cycle}/초등/초등영어3_최종/이북/ebook_e3.zip`, 7600000, 'u1', T(0, 3));
  await sync(T(0, 3));

  // 필수 파일 누락(업데이트 JSON 조회 실패)
  const j8 = job(T(5), 'M1TEC', { digital: true }, '정다은', { newItems: ['3단원 생활 기술 영상 교체'] });
  db.simulate.metaFail.push(`${contentPath(db, j8, 'digital', 'update_json')}/update.json`);
  await digitalFiles(T(2), j8, 1100000);

  // 검수 중 수정 필요 → 업체 재작업 대기(목표일 경과)
  const j9 = job(T(12), 'H0ENG', { digital: true }, '정다은', { newItems: ['2단원 학습창 퀴즈 추가'] });
  await digitalFiles(T(9), j9, 1610000);
  A(T(8), SQ, '최현우', { type: 'stage', jobId: j9.id, content: 'digital' });
  A(T(8), ED, '정다은', { type: 'cumulative', jobId: j9.id, fileId: db.files.find((f) => f.jobId === j9.id && f.slot === 'update_zip').id });
  A(T(6), ED, '정다은', { type: 'review', jobId: j9.id, results: { digital: { result: 'fix', note: '3단원 학습창 링크 연결 오류 (p.52)' } } });

  // 이북 재수정 → 기준 이북 불일치(전자저작물·커넥팅북 재작업)
  const j10 = job(T(14), 'M1ENG', { ebook: true }, '김하늘', { newItems: ['6단원 읽기 지문 교체'] });
  await upload(T(13), j10, 'ebook', null, 9100000);
  A(T(12), ED, '김하늘', { type: 'deliver', jobId: j10.id });
  await upload(T(10), j10, 'connecting', null, 5000000);
  A(T(9), SQ, '최현우', { type: 'stage', jobId: j10.id, content: 'connecting' });
  await digitalFiles(T(9), j10, 1760000);
  A(T(8), SQ, '최현우', { type: 'stage', jobId: j10.id, content: 'digital' });
  A(T(8), ED, '김하늘', { type: 'cumulative', jobId: j10.id, fileId: db.files.find((f) => f.jobId === j10.id && f.slot === 'update_zip' && !f.supersededBy).id });
  await upload(T(2), j10, 'ebook', null, 9150000);

  // 최종 확정 대기
  const j11 = job(T(10), 'EM62R', { digital: true, connecting: true }, '이수진', { newItems: ['2단원 각기둥 전개도 도구 수정'] });
  await digitalFiles(T(7), j11, 2200000);
  await upload(T(7), j11, 'connecting', null, 4300000);
  A(T(6), SQ, '최현우', { type: 'stage', jobId: j11.id, content: 'digital' });
  A(T(6), SQ, '최현우', { type: 'stage', jobId: j11.id, content: 'connecting' });
  A(T(5), ED, '이수진', { type: 'cumulative', jobId: j11.id, fileId: db.files.find((f) => f.jobId === j11.id && f.slot === 'update_zip').id });
  A(T(1), ED, '이수진', { type: 'review', jobId: j11.id, results: { digital: { result: 'ok' }, connecting: { result: 'ok' } } });

  // 운영 반영 대기
  const j12 = job(T(11), 'M2HAN', { digital: true }, '한유진', { newItems: ['4단원 한자 쓰기 활동지 교체'] });
  await digitalFiles(T(8), j12, 1300000);
  A(T(7), SQ, '최현우', { type: 'stage', jobId: j12.id, content: 'digital' });
  A(T(6), ED, '한유진', { type: 'cumulative', jobId: j12.id, fileId: db.files.find((f) => f.jobId === j12.id && f.slot === 'update_zip').id });
  A(T(4), ED, '한유진', { type: 'review', jobId: j12.id, results: { digital: { result: 'ok' } } });
  A(T(1), ED, '한유진', { type: 'finalize', jobId: j12.id });

  // 운영 반영 완료
  // 메모 샘플
  A(T(1, 3), ED, '정다은', { type: 'comment', jobId: j9.id, text: '업체에 링크 수정 요청했어요. 금요일까지 다시 받기로 했습니다.' });
  act(db, P(T(0, 4), SQ, '최현우'), { type: 'comment', jobId: j5.id, text: '오늘 오후에 테스트 서버에 올릴게요.' });

  act(db, P(T(2, -1), '블루가 이북', '오세린'), { type: 'comment', jobId: j10.id, text: '6단원 읽기 지문 오탈자 2건 추가 수정해서 수정본 2로 다시 올렸습니다.' });
  act(db, P(T(1, 20), ED, '김하늘'), { type: 'comment', jobId: j10.id, text: '확인했습니다. 업체에 수정본 2 재전달하고 커넥팅북도 같은 기준으로 맞춰 주세요.' });
  act(db, P(T(1, 18), '블루가 커넥팅북', '윤지호'), { type: 'comment', jobId: j10.id, text: '커넥팅북은 내일 오전까지 수정본 2 기준으로 올리겠습니다.' });

  const j13 = job(T(20), 'H0MAT', { digital: true }, '한유진', { newItems: ['수열 단원 예제 오류 수정'], cycle: '2026년 6월 수정고시 최종파일' });
  await digitalFiles(T(17), j13, 2380000);
  A(T(16), SQ, '최현우', { type: 'stage', jobId: j13.id, content: 'digital' });
  A(T(15), ED, '한유진', { type: 'cumulative', jobId: j13.id, fileId: db.files.find((f) => f.jobId === j13.id && f.slot === 'update_zip').id });
  A(T(13), ED, '한유진', { type: 'review', jobId: j13.id, results: { digital: { result: 'ok' } } });
  A(T(12), ED, '한유진', { type: 'finalize', jobId: j13.id });
  A(T(11), SQ, '최현우', { type: 'prod', jobId: j13.id });
  A(T(10), ED, '한유진', { type: 'prodConfirm', jobId: j13.id });

  // AI랩 주간 목표(전자저작물 서버 업로드 완료)
  const ws = weekStartKst(nowIso), prevWs = new Date(new Date(ws).getTime() - 7 * 864e5).toISOString();
  db.goals = [
    { weekStart: prevWs, jobIds: [j9.id, j12.id], setAt: prevWs, setBy: { org: 'AI랩', name: '(샘플)' } },
    { weekStart: ws, jobIds: [j1.id, j2.id, j4.id, j3.id, j8.id], setAt: ws, setBy: { org: 'AI랩', name: '(샘플)' } },
  ];
  db.events.sort((a, b) => (a.at < b.at ? -1 : a.at > b.at ? 1 : 0));
  db.scanLog = db.scanLog.sort((a, b) => (a.at < b.at ? 1 : -1)).slice(0, 30);
  db.seededAt = nowIso;
  return db;
}

// 샘플 동작: 블루가·편집팀이 OneDrive에 파일을 올리는 상황을 재현
export async function sampleAction(db, root, adapter, a, nowIso) {
  const ctx = { now: nowIso };
  const sync = async (twice = true) => { await scan(db, adapter, ctx); if (twice) await scan(db, adapter, ctx); };
  const past = new Date(new Date(nowIso).getTime() - 60e3).toISOString();
  if (a.type === 'upload') {
    const j = jobById(db, a.jobId);
    if (!j) throw new Error('작업을 선택하세요');
    const slot = a.content === 'digital' ? a.slot : null;
    const rel = `${contentPath(db, j, a.content, slot)}/${a.name || fileNameFor(a.content, slot)}`;
    const abs = path.join(root, rel);
    if (a.variant === 'same') {
      if (!fs.existsSync(abs)) throw new Error('같은 이름의 기존 파일이 없습니다');
      const t = new Date(nowIso); fs.utimesSync(abs, t, t); // 내용은 그대로, 다시 올라온 것처럼 수정시각만 변경
    } else {
      const size = Number(a.size) || (fs.existsSync(abs) ? fs.statSync(abs).size : 500000);
      writeDriveFile(root, rel, size, crypto.randomUUID(), past);
    }
    await sync(a.variant !== 'partial');
    return rel;
  }
  if (a.type === 'unknown') {
    const rel = `${db.settings.cycle}/중학/중학영어_최종본/이북/upload_${Date.now() % 100000}.zip`;
    writeDriveFile(root, rel, 3000000, crypto.randomUUID(), past);
    await sync();
    return rel;
  }
  if (a.type === 'release') {
    db.simulate.metaFail = []; db.simulate.sizeUnknown = [];
    return '조회 실패 재현 해제';
  }
  throw new Error('알 수 없는 샘플 동작');
}
