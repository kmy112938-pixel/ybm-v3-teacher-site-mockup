// 보기용 HTML 만들기: ADMIN_PW=<관리자 비밀번호> node scripts/export-view.mjs <출력경로> [서버 주소, 기본 http://localhost:5510]
// 실행 중인 서버에서 화면 데이터를 받아 한 파일로 묶는다.
// 관리자 화면 데이터도 함께 넣되, 파일 안에는 비밀번호 평문 없이 PBKDF2 해시만 둔다(파일을 연 뒤 비밀번호를 맞게 입력해야 보임).
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
const out = process.argv[2];
const base = process.argv[3] || 'http://localhost:5510';
const PW = process.env.ADMIN_PW || '';
const PUB = path.join(path.dirname(path.dirname(fileURLToPath(import.meta.url))), 'public');
let cookie = '';
const get = async (u) => (await fetch(base + u, { headers: cookie ? { Cookie: cookie } : {} })).json();
const state = await get('/api/state');
const jobs = {};
for (const j of state.jobs) jobs[j.id] = await get('/api/job/' + j.id);
// 관리자 데이터(완료 이력 상세 포함)
let admin = null, adminJobs = {}, auth = null;
if (PW) {
  const r = await fetch(base + '/api/admin/login', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ password: PW }) });
  if (!r.ok) throw new Error('관리자 로그인 실패: ' + r.status);
  cookie = r.headers.get('set-cookie').split(';')[0];
  admin = await get('/api/admin/state');
  delete admin.drive.root; // 감시 폴더 경로는 파일에 넣지 않음
  for (const j of admin.doneJobs) adminJobs[j.id] = await get('/api/job/' + j.id);
  await fetch(base + '/api/admin/logout', { method: 'POST', headers: { Cookie: cookie, 'Content-Type': 'application/json' }, body: '{}' });
  const salt = crypto.randomBytes(16).toString('hex');
  auth = { salt, iter: 200000, hash: crypto.pbkdf2Sync(PW, Buffer.from(salt, 'hex'), 200000, 32, 'sha256').toString('hex') };
}
// 테스트 모드: 서버 db 원본 + 엔진·화면 데이터 코드를 함께 넣어 브라우저에서 처리까지 돌림(이 브라우저에만 저장)
const ROOT = path.dirname(PUB);
const DBP = process.env.DB_PATH || path.join(process.env.DATA_DIR || path.join(ROOT, 'data'), 'db.json');
const dbRaw = JSON.parse(fs.readFileSync(DBP, 'utf8'));
// ES 모듈 → 일반 스크립트(내보낸 이름을 묶어 돌려줌)
function toScript(src, imports = {}) {
  const names = [...src.matchAll(/^export (?:async )?(?:function\*? |const |let |class )([A-Za-z_$][\w$]*)/gm)].map((m) => m[1]);
  let body = src.replace(/^import \* as (\w+) from '([^']+)';$/gm, (_, n, f) => `const ${n} = ${imports[f]};`).replace(/^export \{[^}]*\};?$/gm, '').replace(/^export /gm, '');
  return `(function(){
${body}
return { ${names.join(', ')} };
})()`;
}
const engineJs = toScript(fs.readFileSync(path.join(ROOT, 'src', 'engine.js'), 'utf8'));
const viewsJs = toScript(fs.readFileSync(path.join(ROOT, 'src', 'views.js'), 'utf8'), { './engine.js': '__E' });
const css = fs.readFileSync(path.join(PUB, 'style.css'), 'utf8');
const app = fs.readFileSync(path.join(PUB, 'app.js'), 'utf8');
const shim = `
// 보기용 HTML(테스트 가능): 서버 대신 이 파일 안의 엔진으로 처리. 처리 결과는 이 브라우저에만 저장('처음 상태로'로 되돌림)
window.__TEST__ = true;
window.__SNAP__ = ${JSON.stringify({ admin, adminJobs, auth }).replace(/</g, '\\u003c')};
window.__DB0__ = ${JSON.stringify(dbRaw).replace(/</g, '\\u003c')};
const __E = ${engineJs};
const __V = ${viewsJs};
(function () {
  const snap = window.__SNAP__, E = __E;
  const json = (o, status) => new Response(JSON.stringify(o), { status: status || 200, headers: { 'Content-Type': 'application/json' } });
  const ss = { get: (k) => { try { return sessionStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { sessionStorage.setItem(k, v); } catch {} }, del: (k) => { try { sessionStorage.removeItem(k); } catch {} } };
  const DBK = 'um_test_db';
  let db;
  try { db = JSON.parse(localStorage.getItem(DBK) || 'null'); } catch { db = null; }
  if (!db) db = JSON.parse(JSON.stringify(window.__DB0__));
  const save = () => { try { localStorage.setItem(DBK, JSON.stringify(db)); } catch {} };
  window.__resetTest = () => { try { localStorage.removeItem(DBK); } catch {} location.reload(); };
  const V = __V.makeViews(() => db, { dev: false });
  const nowIso = () => new Date().toISOString();
  const IDLE = 30 * 60e3;
  const isAdmin = () => { const t = Number(ss.get('um_adm') || 0); if (!t || Date.now() - t > IDLE) { ss.del('um_adm'); return false; } ss.set('um_adm', String(Date.now())); return true; };
  const hex = (b) => [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, '0')).join('');
  const bytes = (h) => new Uint8Array(h.match(/../g).map((x) => parseInt(x, 16)));
  async function verify(pw) {
    if (!snap.auth || !window.crypto?.subtle) return false;
    const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(pw), 'PBKDF2', false, ['deriveBits']);
    const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', salt: bytes(snap.auth.salt), iterations: snap.auth.iter, hash: 'SHA-256' }, key, 256);
    return hex(bits) === snap.auth.hash;
  }
  // 테스트용 '파일 올림': 해당 콘텐츠 폴더에 필요한 파일이 올라온 것으로 처리(실제 감지와 같은 등록 함수 사용)
  function testUpload(jobId, content, ctx) {
    const job = E.jobById(db, jobId);
    if (!job) throw new E.UserError('작업 없음');
    const slots = content === 'digital' ? E.requiredSlots(db, job) : ['main'];
    const NAME = { ebook: 'ebook.zip', connecting: 'connectingbook.zip', web_zip: 'web.zip', download_zip: 'download.zip', update_zip: 'update.zip', update_json: 'update.json', admin_form: 'admin_bulk.xlsx' };
    for (const slot of slots) {
      const prev = E.curFiles(db, job, content).find((f) => f.slot === slot);
      const name = NAME[content === 'digital' ? slot : content];
      const p = E.contentPath(db, job, content, content === 'digital' ? slot : null) + '/' + name;
      const it = { driveId: 'test:' + p + ':' + Date.now(), path: p, name, size: prev?.size || (slot === 'update_json' ? 2048 : 2000000), modifiedAt: ctx.now, versionKey: 'v' + Date.now() + slot };
      E.registerFile(db, ctx, job, content, slot, it, 'auto');
    }
    if (content === 'ebook') E.ebookUpdated(db, ctx, job);
    return job;
  }
  window.fetch = async (url, opt) => {
    const u = String(url), post = opt && opt.method === 'POST';
    const body = post ? JSON.parse(opt.body || '{}') : {};
    try {
      if (post && u.includes('/api/admin/login')) {
        if (!snap.auth) return json({ error: '관리자 데이터가 없는 보기용 파일입니다' }, 400);
        const lock = Number(ss.get('um_adm_lock') || 0);
        if (lock > Date.now()) return json({ error: '비밀번호를 여러 번 틀려 ' + Math.ceil((lock - Date.now()) / 60e3) + '분 동안 잠겼습니다' }, 429);
        if (await verify(body.password || '')) { ss.set('um_adm', String(Date.now())); ss.del('um_adm_fail'); return json({ message: '관리자 모드' }); }
        const n = Number(ss.get('um_adm_fail') || 0) + 1;
        if (n >= 5) { ss.set('um_adm_lock', String(Date.now() + 5 * 60e3)); ss.del('um_adm_fail'); return json({ error: '비밀번호를 여러 번 틀려 5분 동안 잠겼습니다' }, 429); }
        ss.set('um_adm_fail', String(n));
        return json({ error: '비밀번호가 맞지 않습니다 · ' + (5 - n) + '회 남음' }, 401);
      }
      if (post && u.includes('/api/admin/logout')) { ss.del('um_adm'); return json({ message: '관리자 모드 종료' }); }
      if (post) {
        const ctx = { now: nowIso(), actor: { kind: 'person', org: body.actor?.org || null, name: body.actor?.name || '' } };
        let r;
        if (u.includes('/api/act')) {
          const a = body.action || {};
          if (a.type === 'testUpload') { const job = testUpload(a.jobId, a.content, ctx); r = { jobId: job.id, message: ['파일 올림', V.nextStep(job.id)].filter(Boolean).join(' · ') }; }
          else { const job = E.act(db, ctx, a); const jid = job?.id || a.jobId; r = { jobId: jid, message: ['처리됨', V.nextStep(jid)].filter(Boolean).join(' · ') }; }
        } else if (u.includes('/api/jobs')) {
          const input = body.input || {};
          if (input.cycle && !db.settings.cycles.includes(String(input.cycle).trim())) throw new E.UserError('등록된 수정고시 회차에서 선택하세요', { field: 'cycle' });
          const job = E.createJob(db, ctx, input);
          r = { jobId: job.id, message: ['수정 시작', V.nextStep(job.id)].filter(Boolean).join(' · ') };
        } else if (u.includes('/api/textbook')) { const tb = E.setTextbookInfo(db, ctx, body); r = { textbookId: tb.id, message: '저장됨' }; }
        else if (u.includes('/api/admin/goals')) {
          // 주간 목표 작성(AI랩, 관리자 인증 후): 서버와 같은 규칙
          if (!isAdmin()) return json({ error: '관리자 인증이 필요합니다', admin: true }, 401);
          const ws = String(body.weekStart || ''), title = String(body.title || '').trim().slice(0, 80), ST = ['test', 'review', 'final', 'prod'], seen = new Set();
          const items = (body.items || []).filter((it) => { const j = E.jobById(db, it?.jobId); if (!j || j.closedAt || seen.has(it.jobId)) return false; seen.add(it.jobId); return true; })
            .map((it) => ({ jobId: it.jobId, stage: ST.includes(it.stage) ? it.stage : 'test', due: /^\\d{4}-\\d{2}-\\d{2}$/.test(it.due || '') ? it.due : '', note: String(it.note || '').trim().slice(0, 80) }));
          if (!title && items.length) throw new E.UserError('목표 문장을 입력하세요', { field: 'goalTitle' });
          db.goals = (db.goals || []).filter((g) => g.weekStart !== ws);
          db.goals.push({ weekStart: ws, title, items, jobIds: items.map((x) => x.jobId), setAt: ctx.now, setBy: { org: '관리자', name: ctx.actor.name || null } });
          r = { message: '주간 목표 저장 · 교과서 ' + items.length + '건' };
        }
        else return json({ error: '보기용 화면에서는 관리자 처리를 할 수 없습니다' }, 400);
        save();
        return json(r);
      }
      if (u.includes('/api/state')) return json(V.buildState());
      if (u.includes('/api/admin/session')) return json({ admin: isAdmin(), configured: !!snap.auth });
      if (u.includes('/api/admin/state')) return isAdmin() ? json({ ...snap.admin, goals: db.goals || [], dev: false }) : json({ error: '관리자 인증이 필요합니다', admin: true }, 401);
      const m = u.match(/\\/api\\/job\\/([^/?#]+)/);
      if (m) {
        const j = V.buildJob(m[1], isAdmin());
        if (!j && snap.adminJobs[m[1]]) return isAdmin() ? json(snap.adminJobs[m[1]]) : json({ error: '완료된 작업은 관리자만 볼 수 있습니다', admin: true }, 403);
        if (!j) return json({ error: '작업 없음' }, 404);
        return j.forbidden ? json({ error: '완료된 작업은 관리자만 볼 수 있습니다', admin: true }, 403) : json(j);
      }
      return json({ error: '보기용 화면' }, 404);
    } catch (e) {
      if (e instanceof E.UserError) return json({ error: e.message, ...(e.data || {}) }, 400);
      console.error(e); return json({ error: '처리 오류: ' + e.message }, 500);
    }
  };
  document.addEventListener('click', (e) => {
    const a = e.target.closest('a[href^="/api/file/"]');
    if (!a) return;
    e.preventDefault(); e.stopPropagation();
    const t = document.getElementById('toast'); t.textContent = '보기용 화면이라 파일을 받을 수 없습니다'; t.className = 'toast on bad'; setTimeout(() => (t.className = 'toast'), 3000);
  }, true);
  try { if (!localStorage.getItem('um_org_set')) { localStorage.setItem('um_org_set', '1'); localStorage.setItem('um_org', ''); } } catch {}
})();
`;
let html = fs.readFileSync(path.join(PUB, 'index.html'), 'utf8');
html = html.replace('<link rel="stylesheet" href="/style.css">', () => `<style>\n${css}\n</style>`);
html = html.replace('<script src="/app.js"></script>', () => `<script>${shim}</script>\n<script>\n${app}\n</script>`);
fs.writeFileSync(out, html);
console.log('saved', out, 'test-mode', Math.round(html.length / 1024) + 'KB', 'jobs', Object.keys(jobs).length, 'admin', !!admin);
