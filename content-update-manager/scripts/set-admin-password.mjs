// 관리자 비밀번호 파일 만들기(해시만 저장)
// 사용: node scripts/set-admin-password.mjs            → 비밀번호를 물어봄(화면에 표시 안 함)
//       node scripts/set-admin-password.mjs --weak     → 짧은 초기 비밀번호 허용(관리 화면에 변경 안내 표시)
// 저장 위치: ADMIN_FILE 환경변수 또는 config/admin.json
import fs from 'node:fs';
import path from 'node:path';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';
import { hashPassword, strongEnough } from '../src/admin.js';

const ROOT = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
const file = process.env.ADMIN_FILE || path.join(ROOT, 'config', 'admin.json');
const weak = process.argv.includes('--weak');

const ask = () => new Promise((ok) => {
  if (!process.stdin.isTTY) { let s = ''; process.stdin.on('data', (c) => (s += c)); process.stdin.on('end', () => ok(s.trim())); return; }
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout, terminal: true });
  rl._writeToOutput = (s) => { if (s.includes('비밀번호')) process.stdout.write(s); };
  rl.question('관리자 비밀번호: ', (a) => { rl.close(); process.stdout.write('\n'); ok(a.trim()); });
});
const pw = await ask();
if (!pw) { console.error('비밀번호가 비어 있습니다'); process.exit(1); }
if (!weak && !strongEnough(pw)) { console.error('10자 이상, 영문·숫자를 함께 써 주세요 (짧은 초기 비밀번호는 --weak)'); process.exit(1); }
fs.mkdirSync(path.dirname(file), { recursive: true });
fs.writeFileSync(file, JSON.stringify({ ...hashPassword(pw), weak: !strongEnough(pw), updatedAt: new Date().toISOString() }));
console.log('저장됨:', file);
