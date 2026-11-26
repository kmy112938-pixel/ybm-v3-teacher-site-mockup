// 관리자 인증 (관리자 기능에만 적용, 일반 업무는 로그인 없음)
// - 비밀번호는 화면·브라우저에 두지 않고 서버에서만 검증한다.
// - 저장: 환경변수 ADMIN_PASSWORD(우선) 또는 비밀번호 파일(scrypt 해시+솔트, 평문 저장 안 함)
// - 세션: 서버 메모리의 무작위 토큰(HttpOnly 쿠키). 일정 시간 미사용 시 만료, 서버 재시작 시 모두 해제
// - 오류 반복 시 잠금(접속 주소별)
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';

const scrypt = (pw, salt) => crypto.scryptSync(String(pw), Buffer.from(salt, 'hex'), 32);
export function hashPassword(pw) {
  const salt = crypto.randomBytes(16).toString('hex');
  return { algo: 'scrypt', salt, hash: scrypt(pw, salt).toString('hex') };
}
// 외부 배포 전 바꿀 비밀번호 기준: 10자 이상, 영문·숫자 포함
export function strongEnough(pw) { return typeof pw === 'string' && pw.length >= 10 && /[A-Za-z]/.test(pw) && /\d/.test(pw); }

export function createAdmin({ file, envPassword = '', idleMin = 30, maxFails = 5, lockMin = 5, now = () => Date.now() }) {
  const sessions = new Map(); // token → { lastAt, createdAt }
  const fails = new Map(); // 접속 주소 → { n, lockUntil }
  let rec = null;
  const envRec = envPassword ? hashPassword(envPassword) : null;
  const load = () => { try { rec = JSON.parse(fs.readFileSync(file, 'utf8')); } catch { rec = null; } };
  load();
  const current = () => envRec || rec;
  const verify = (pw) => {
    const r = current();
    if (!r) return false;
    const a = scrypt(pw, r.salt), b = Buffer.from(r.hash, 'hex');
    return a.length === b.length && crypto.timingSafeEqual(a, b);
  };
  const idleMs = idleMin * 60e3;

  return {
    idleMin,
    configured: () => !!current(),
    source: () => (envRec ? 'env' : rec ? 'file' : 'none'),
    weak: () => !!(rec && rec.weak && !envRec),
    login(ip, pw) {
      const f = fails.get(ip);
      if (f?.lockUntil && f.lockUntil > now()) return { ok: false, locked: true, waitMin: Math.ceil((f.lockUntil - now()) / 60e3) };
      if (!current()) return { ok: false, notSet: true };
      if (!verify(pw)) {
        const n = (f?.lockUntil && f.lockUntil <= now() ? 0 : f?.n || 0) + 1;
        const lock = n >= maxFails ? now() + lockMin * 60e3 : 0;
        fails.set(ip, { n: lock ? 0 : n, lockUntil: lock });
        return { ok: false, left: lock ? 0 : maxFails - n, locked: !!lock, waitMin: lock ? lockMin : 0 };
      }
      fails.delete(ip);
      const token = crypto.randomBytes(32).toString('hex');
      sessions.set(token, { createdAt: now(), lastAt: now() });
      return { ok: true, token };
    },
    // 요청마다 확인: 만료면 지우고 false, 유효하면 사용 시각 갱신
    check(token, touch = true) {
      const s = token && sessions.get(token);
      if (!s) return false;
      if (now() - s.lastAt > idleMs) { sessions.delete(token); return false; }
      if (touch) s.lastAt = now();
      return true;
    },
    expiresAt(token) { const s = sessions.get(token); return s ? new Date(s.lastAt + idleMs).toISOString() : null; },
    logout(token) { sessions.delete(token); },
    // 비밀번호 변경(파일 방식만). 다른 관리자 세션은 모두 해제
    change(token, oldPw, newPw) {
      if (envRec) return { ok: false, message: '환경변수(ADMIN_PASSWORD)로 지정된 비밀번호는 서버 설정에서 바꿔야 합니다' };
      if (!verify(oldPw)) return { ok: false, message: '현재 비밀번호가 맞지 않습니다' };
      if (!strongEnough(newPw)) return { ok: false, message: '새 비밀번호는 10자 이상, 영문과 숫자를 함께 써야 합니다' };
      rec = { ...hashPassword(newPw), weak: false, updatedAt: new Date(now()).toISOString() };
      fs.mkdirSync(path.dirname(file), { recursive: true });
      fs.writeFileSync(file, JSON.stringify(rec));
      for (const t of [...sessions.keys()]) if (t !== token) sessions.delete(t);
      return { ok: true };
    },
  };
}
