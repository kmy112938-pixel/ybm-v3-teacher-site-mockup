// 실제 OneDrive 동기화 폴더 테스트용 데이터 만들기 (교과서만 등록, 작업은 화면에서 시작)
// 사용: node scripts/setup-test-folder.mjs <데이터 폴더> <감시 폴더 이름(=회차)>
//   예) node scripts/setup-test-folder.mjs data-test 전자저작물TEST
import fs from 'node:fs';
import path from 'node:path';
import { newDb, nextId } from '../src/engine.js';

const [dir = 'data-test', cycle = '전자저작물TEST'] = process.argv.slice(2);
const db = newDb();
// [식별번호, 학교급, 과목, 교과서명(=폴더 이름), 검정·인정, 저자, 개정 시기]
const BOOKS = [
  ['E3ENG', '초', '영어', '초등 영어 3', '검정', '최희경', '2022 개정'],
  ['E6ENG', '초', '영어', '초등 영어 6', '검정', '김혜리', '2022 개정'],
];
for (const [code, level, subject, title, approval, author, curriculum] of BOOKS) {
  db.textbooks.push({
    id: nextId(db, 'tb'), code, level, subject, title, approval, info: { author, curriculum },
    versions: [{ version: 'V1', items: [], zipSize: null, completedAt: null, jobId: null, note: '이전 이력(테스트)' }],
  });
}
db.settings.cycle = cycle;
db.settings.cycles = [cycle];
db.settings.oneDrive = { site: 'https://ybmnet-my.sharepoint.com/personal/mykeum_ybm_co_kr', root: '/personal/mykeum_ybm_co_kr/Documents' };
fs.mkdirSync(dir, { recursive: true });
fs.writeFileSync(path.join(dir, 'db.json'), JSON.stringify(db));
console.log(`saved ${path.join(dir, 'db.json')} · 교과서 ${db.textbooks.length}권 · 회차 ${cycle}`);
