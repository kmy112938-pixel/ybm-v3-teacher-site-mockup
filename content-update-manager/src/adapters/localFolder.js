// 로컬 폴더 어댑터: OneDrive 동기화 폴더(또는 샘플 폴더)를 주기적으로 조회한다.
// - 파일 식별: NTFS 파일 인덱스(ino) — 없으면 경로
// - 버전 식별: 내용 SHA-1 (크기·수정시각이 같으면 캐시 사용). 크기만으로 같은 파일이라 판단하지 않는다.
// 주의: OneDrive '온라인 전용' 파일은 내용을 읽을 때 내려받기가 일어난다. 실제 운영은 Graph API(eTag/cTag) 어댑터 권장.
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';

export function createLocalAdapter(root) {
  const cache = new Map();
  const hash = (abs, st) => {
    const k = `${st.ino}|${st.size}|${st.mtimeMs}`;
    if (cache.has(abs) && cache.get(abs).k === k) return cache.get(abs).h;
    const h = crypto.createHash('sha1');
    const fd = fs.openSync(abs, 'r');
    try {
      const buf = Buffer.alloc(1 << 20);
      let n;
      while ((n = fs.readSync(fd, buf, 0, buf.length, null)) > 0) h.update(buf.subarray(0, n));
    } finally { fs.closeSync(fd); }
    const v = h.digest('hex').slice(0, 16);
    cache.set(abs, { k, h: v });
    return v;
  };
  const one = (rel, sim = {}) => {
    const abs = path.join(root, rel);
    const name = path.basename(rel);
    if ((sim.metaFail || []).includes(rel)) return { driveId: 'p:' + rel, path: rel, name, error: '메타데이터 조회 실패' };
    try {
      const st = fs.statSync(abs, { bigint: false });
      const ino = fs.statSync(abs, { bigint: true }).ino;
      return {
        driveId: ino && ino !== 0n ? 'i:' + ino.toString() : 'p:' + rel,
        path: rel, name,
        size: (sim.sizeUnknown || []).includes(rel) ? null : st.size,
        modifiedAt: st.mtime.toISOString(),
        versionKey: hash(abs, st),
      };
    } catch (e) {
      return { driveId: 'p:' + rel, path: rel, name, error: e.code === 'EBUSY' ? '파일 사용 중' : '메타데이터 조회 실패' };
    }
  };
  return {
    kind: 'local-folder',
    root,
    async list(sim) {
      const out = [];
      if (!fs.existsSync(root)) throw new Error(`폴더 없음: ${root}`);
      const walk = (dir) => {
        for (const d of fs.readdirSync(dir, { withFileTypes: true })) {
          const abs = path.join(dir, d.name);
          if (d.isDirectory()) walk(abs);
          else if (d.isFile()) out.push(one(path.relative(root, abs).split(path.sep).join('/'), sim));
        }
      };
      walk(root);
      return out;
    },
    async stat(rel, sim) { return fs.existsSync(path.join(root, rel)) || (sim?.metaFail || []).includes(rel) ? one(rel, sim) : null; },
  };
}
