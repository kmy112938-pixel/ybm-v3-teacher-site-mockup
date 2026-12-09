const pptxgen = require('pptxgenjs');
const path = require('path');
const { applyTheme } = require('/root/.claude/skills/synced/cbf5a545-041d-42b4-965f-e1d097390d1e_ed81d26c-4210-41b7-9d5c-d5116c037b3b/pptx/scripts/apply_theme.js');

const REPO = '/home/user/ybm-v3-teacher-site-mockup';
const LOGO_YBM = REPO + '/docs/ycloud_v3_2030/assets/logo-ybm.png';
const LOGO_YC = REPO + '/docs/ycloud_v3_2030/assets/logo-ycloud.png';

const THEME = {
  name: 'Y클라우드',
  headFontFace: 'Noto Sans KR',
  bodyFontFace: 'Noto Sans KR',
  colors: {
    dk1: '222222', lt1: 'FFFFFF', dk2: '0B1F45', lt2: 'F3F5F9',
    accent1: '0050B9', accent2: '006AFF', accent3: '003A8C', accent4: '7D7D7D',
    accent5: 'E8F0FB', accent6: 'D5DAE3', hlink: '0050B9', folHlink: '003A8C',
  },
};

const W = 13.333, M = 0.6, CW = W - 2 * M;

function makeDeck() {
  const pres = new pptxgen();
  pres.layout = 'LAYOUT_WIDE';
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;
  pres.defineSlideMaster({
    title: 'COVER',
    background: { color: C.background1 },
    objects: [
      { image: { path: LOGO_YBM, x: M, y: 0.55, w: 1.58, h: 0.3 } },
      { image: { path: LOGO_YC, x: M + 1.85, y: 0.5, w: 1.48, h: 0.4 } },
      { placeholder: { options: { name: 'eyebrow', type: 'body', x: M, y: 2.5, w: CW, h: 0.5, fontSize: 18, bold: true, color: C.accent1, margin: 0 }, text: '' } },
      { placeholder: { options: { name: 'title', type: 'title', x: M, y: 3.0, w: CW, h: 1.1, fontSize: 44, bold: true, color: C.text2, margin: 0, valign: 'top', align: 'left' }, text: '' } },
      { placeholder: { options: { name: 'sub', type: 'body', x: M, y: 4.2, w: CW, h: 0.6, fontSize: 22, color: C.text1, margin: 0 }, text: '' } },
    ],
  });
  pres.defineSlideMaster({
    title: 'CONTENT',
    background: { color: C.background1 },
    objects: [
      { image: { path: LOGO_YC, x: M, y: 6.95, w: 0.93, h: 0.25 } },
      { placeholder: { options: { name: 'eyebrow', type: 'body', x: M, y: 0.4, w: 8, h: 0.32, fontSize: 12, bold: true, color: C.accent1, margin: 0 }, text: '' } },
      { placeholder: { options: { name: 'title', type: 'title', x: M, y: 0.72, w: CW, h: 0.62, fontSize: 30, bold: true, color: C.text2, margin: 0, valign: 'top', align: 'left' }, text: '' } },
      { placeholder: { options: { name: 'sub', type: 'body', x: M, y: 1.38, w: CW, h: 0.45, fontSize: 16, color: C.text1, margin: 0 }, text: '' } },
    ],
  });
  return { pres, C };
}

function contentSlide(d, eyebrow, title, sub, page, total) {
  page += d.pageOffset || 0;
  const s = d.pres.addSlide({ masterName: 'CONTENT' });
  s.addText(eyebrow, { placeholder: 'eyebrow' });
  s.addText(title, { placeholder: 'title' });
  s.addText(sub, { placeholder: 'sub' });
  s.addText(`${String(page).padStart(2, '0')} / ${String(total).padStart(2, '0')}`,
    { isTextBox: true, x: W - M - 1.5, y: 6.93, w: 1.5, h: 0.3, fontSize: 11, color: d.C.accent4, align: 'right', margin: 0 });
  return s;
}

function cover(d, eyebrow, title, sub) {
  const s = d.pres.addSlide({ masterName: 'CONTENT' === '' ? '' : 'COVER' });
  s.addText(eyebrow, { placeholder: 'eyebrow' });
  s.addText(title, { placeholder: 'title' });
  s.addText(sub, { placeholder: 'sub' });
  return s;
}

function bullets(lines, C, size = 14) {
  return lines.map((t, i) => ({
    text: t,
    options: { bullet: { indent: 14 }, fontSize: size, color: C.text1, paraSpaceAfter: 5, breakLine: i < lines.length - 1 },
  }));
}

function numCircle(s, C, x, y, n, dark = true, name) {
  s.addShape('ellipse', { x, y, w: 0.42, h: 0.42, fill: { color: dark ? C.text2 : C.accent1 }, line: { type: 'none' }, objectName: name });
  s.addText(String(n), { isTextBox: true, x, y, w: 0.42, h: 0.42, fontSize: 14, bold: true, color: C.background1, align: 'center', valign: 'middle', margin: 0 });
}

function card(s, C, { x, y, w, h, n, title, lines, hi, name }) {
  s.addShape('roundRect', { x, y, w, h, rectRadius: 0.08, fill: { color: hi ? C.accent5 : C.background2 },
    line: hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: name });
  numCircle(s, C, x + 0.3, y + 0.3, n, !hi);
  s.addText(title, { isTextBox: true, x: x + 0.3, y: y + 0.85, w: w - 0.6, h: 0.5, fontSize: 19, bold: true, color: hi ? C.accent1 : C.text2, margin: 0, valign: 'top' });
  s.addText(bullets(lines, C), { isTextBox: true, x: x + 0.3, y: y + 1.45, w: w - 0.6, h: h - 1.65, valign: 'top', margin: 0 });
}

function timeline(s, C, y0, cols, tag) {
  const gap = 0.3, cw = (CW - gap * 3) / 4;
  s.addShape('line', { x: M, y: y0 + 0.62, w: CW, h: 0, line: { color: C.accent6, width: 2 } });
  cols.forEach((c, i) => {
    const x = M + i * (cw + gap);
    s.addText(c.q, { isTextBox: true, x, y: y0, w: cw, h: 0.4, fontSize: 18, bold: true, color: C.text2, margin: 0 });
    s.addShape('ellipse', { x, y: y0 + 0.52, w: 0.2, h: 0.2, fill: { color: C.accent1 }, line: { type: 'none' } });
    s.addText(bullets(c.items, C, 14), { isTextBox: true, x, y: y0 + 0.95, w: cw - 0.1, h: 2.4, valign: 'top', margin: 0 });
  });
  if (tag) {
    const x = M + 3 * (cw + gap);
    s.addShape('roundRect', { x, y: y0 + 2.55, w: cw, h: 0.62, rectRadius: 0.08, fill: { color: C.accent5 }, line: { color: C.accent1, width: 1 } });
    s.addText(tag, { isTextBox: true, x: x + 0.15, y: y0 + 2.55, w: cw - 0.3, h: 0.62, fontSize: 13, bold: true, color: C.accent1, valign: 'middle', margin: 0 });
  }
}


function kpiSlide(d, s, kpis, cols, collab) {
  const C = d.C, LW = 7.4, gap = 0.3, top = 2.2, rowMode = cols === 1;
  const rows = Math.ceil(kpis.length / cols), tw = (LW - gap * (cols - 1)) / cols, th = rowMode ? 1.15 : 1.75;
  kpis.forEach((k, i) => {
    const x = M + (i % cols) * (tw + gap), y = top + Math.floor(i / cols) * (th + gap);
    s.addShape('roundRect', { x, y, w: tw, h: th, rectRadius: 0.08, fill: { color: k.hi ? C.accent5 : C.background2 },
      line: k.hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'kpi' + (i + 1) });
    const num = [{ text: k.num, options: { fontSize: 30, bold: true, color: k.hi ? C.accent1 : C.text2 } },
                 { text: ' ' + k.unit, options: { fontSize: 18, bold: true, color: k.hi ? C.accent1 : C.text2 } }];
    if (rowMode) {
      s.addText(num, { isTextBox: true, x: x + 0.3, y, w: 2.4, h: th, valign: 'middle', margin: 0 });
      s.addText(k.label, { isTextBox: true, x: x + 2.8, y, w: tw - 3.1, h: th, fontSize: 15, color: C.text1, valign: 'middle', margin: 0 });
    } else {
      s.addText(num, { isTextBox: true, x: x + 0.3, y: y + 0.25, w: tw - 0.6, h: 0.7, valign: 'middle', margin: 0 });
      s.addText(k.label, { isTextBox: true, x: x + 0.3, y: y + 1.0, w: tw - 0.6, h: th - 1.15, fontSize: 14, color: C.text1, valign: 'top', margin: 0 });
    }
  });
  const ah = rows * th + (rows - 1) * gap;
  s.addText('가정: ○○', { isTextBox: true, x: M, y: top + ah + 0.15, w: LW, h: 0.3, fontSize: 12, color: C.accent4, margin: 0 });
  const rx = M + LW + 0.4, rw = CW - LW - 0.4;
  s.addShape('roundRect', { x: rx, y: top, w: rw, h: ah, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: 'none' }, objectName: 'collab' });
  const runs = [{ text: '협업 필요', options: { fontSize: 17, bold: true, color: C.text2, breakLine: true, paraSpaceAfter: 10 } }];
  collab.forEach((c, i) => {
    runs.push({ text: c[0], options: { fontSize: 15, bold: true, color: C.accent1, breakLine: true, paraSpaceAfter: 2 } });
    runs.push({ text: c[1], options: { fontSize: 14, color: C.text1, breakLine: i < collab.length - 1, paraSpaceAfter: 10 } });
  });
  s.addText(runs, { isTextBox: true, x: rx + 0.3, y: top + 0.25, w: rw - 0.6, h: ah - 0.4, valign: 'top', margin: 0 });
}

const SHOT = REPO + '/docs/기획안_화면/';
function screenSlide(d, s, img, ratio, notes, caption = '예시 화면 · 내용과 숫자는 예시') {
  const C = d.C, iw = 8.5, ih = iw / ratio, iy = 2.15;
  s.addShape('roundRect', { x: M, y: iy, w: iw, h: ih, rectRadius: 0.06, fill: { color: C.background2 }, line: { color: C.accent6, width: 1 }, objectName: 'screenFrame' });
  s.addImage({ path: SHOT + img, x: M, y: iy, w: iw, h: ih, altText: '화면 예시', objectName: 'screen' });
  s.addText(caption, { isTextBox: true, x: M, y: iy + ih + 0.08, w: iw, h: 0.28, fontSize: 11, color: C.accent4, margin: 0 });
  const rx = M + iw + 0.4, rw = CW - iw - 0.4;
  notes.forEach((n, i) => {
    const y = iy + i * 1.3;
    numCircle(s, C, rx, y, i + 1, false);
    s.addText([{ text: n[0], options: { fontSize: 16, bold: true, color: C.text2, breakLine: true, paraSpaceAfter: 3 } },
               { text: n[1], options: { fontSize: 14, color: C.text1 } }],
      { isTextBox: true, x: rx + 0.55, y: y - 0.02, w: rw - 0.55, h: 1.15, valign: 'top', margin: 0 });
  });
}
function flowRow(d, s, y, h, steps) {
  const C = d.C, aw = 0.4, n = steps.length, w = (CW - aw * (n - 1)) / n;
  steps.forEach((st, i) => {
    const x = M + i * (w + aw);
    s.addShape('roundRect', { x, y, w, h, rectRadius: 0.08, fill: { color: st.hi ? C.accent5 : C.background2 },
      line: st.hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'flow' + (i + 1) });
    const runs = [];
    if (st.tag) runs.push({ text: st.tag, options: { fontSize: 12, bold: true, color: C.accent1, breakLine: true, paraSpaceAfter: 2 } });
    runs.push({ text: st.title, options: { fontSize: 18, bold: true, color: st.hi ? C.accent1 : C.text2, breakLine: true, paraSpaceAfter: 6 } });
    runs.push({ text: st.body, options: { fontSize: 14, color: C.text1 } });
    s.addText(runs, { isTextBox: true, x: x + 0.25, y: y + 0.18, w: w - 0.5, h: h - 0.3, valign: 'top', margin: 0 });
    if (i < n - 1) s.addText('›', { isTextBox: true, x: x + w, y, w: aw, h, fontSize: 28, color: C.accent4, align: 'center', valign: 'middle', margin: 0 });
  });
}
function tileRow(d, s, y, h, label, tiles) {
  const C = d.C, gap = 0.3, n = tiles.length, w = (CW - gap * (n - 1)) / n;
  s.addText(label, { isTextBox: true, x: M, y, w: CW, h: 0.35, fontSize: 15, bold: true, color: C.text2, margin: 0 });
  tiles.forEach((t, i) => {
    const x = M + i * (w + gap), ty = y + 0.45;
    s.addShape('roundRect', { x, y: ty, w, h, rectRadius: 0.08, fill: { color: C.background1 }, line: { color: C.accent6, width: 1 }, objectName: 'tile' + (i + 1) });
    const tr = [{ text: t[0], options: { fontSize: 16, bold: true, color: C.accent1, breakLine: true, paraSpaceAfter: 4 } },
               { text: t[1], options: { fontSize: 14, color: C.text1, breakLine: !!t[2], paraSpaceAfter: 8 } }];
    if (t[2]) { tr.push({ text: 'AI  ', options: { fontSize: 13, bold: true, color: C.accent2 } }); tr.push({ text: t[2], options: { fontSize: 14, bold: true, color: C.text2 } }); }
    s.addText(tr, { isTextBox: true, x: x + 0.22, y: ty + 0.15, w: w - 0.44, h: h - 0.25, valign: 'top', margin: 0 });
  });
}
function peopleSlide(d, s, team, support, kpis, later, risks, assume = '○○') {
  const C = d.C, pw = (CW - 0.3) / 2, py = 2.05, ph = 1.8;
  [['추진 인력 (4명)', team], ['필요한 지원', support]].forEach(([head, rows], k) => {
    const x = M + k * (pw + 0.3);
    s.addShape('roundRect', { x, y: py, w: pw, h: ph, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: 'none' }, objectName: k ? 'support' : 'team' });
    const runs = [{ text: head, options: { fontSize: 16, bold: true, color: C.text2, breakLine: true, paraSpaceAfter: 6 } }];
    rows.forEach((r, i) => {
      runs.push({ text: r[0] + '   ', options: { fontSize: 14, bold: true, color: C.accent1 } });
      runs.push({ text: r[1], options: { fontSize: 14, color: C.text1, breakLine: i < rows.length - 1, paraSpaceAfter: 4 } });
    });
    s.addText(runs, { isTextBox: true, x: x + 0.3, y: py + 0.17, w: pw - 0.6, h: ph - 0.25, valign: 'top', margin: 0 });
  });
  const ky = py + ph + 0.18;
  s.addText('결과 지표 (2027 목표)', { isTextBox: true, x: M, y: ky, w: CW, h: 0.32, fontSize: 15, bold: true, color: C.text2, margin: 0 });
  const gap = 0.3, n = kpis.length, tw = (CW - gap * (n - 1)) / n, ty = ky + 0.38, th = 1.12;
  kpis.forEach((k, i) => {
    const x = M + i * (tw + gap);
    s.addShape('roundRect', { x, y: ty, w: tw, h: th, rectRadius: 0.08, fill: { color: k.hi ? C.accent5 : C.background1 },
      line: k.hi ? { color: C.accent1, width: 1.5 } : { color: C.accent6, width: 1 }, objectName: 'kpi' + (i + 1) });
    s.addText([{ text: k.num, options: { fontSize: 26, bold: true, color: k.hi ? C.accent1 : C.text2 } },
               { text: ' ' + k.unit, options: { fontSize: 16, bold: true, color: k.hi ? C.accent1 : C.text2 } }],
      { isTextBox: true, x: x + 0.25, y: ty + 0.08, w: tw - 0.5, h: 0.5, valign: 'middle', margin: 0 });
    s.addText(k.label, { isTextBox: true, x: x + 0.25, y: ty + 0.6, w: tw - 0.5, h: th - 0.65, fontSize: 14, color: C.text1, valign: 'top', margin: 0 });
  });
  const ly = ty + th + 0.08;
  s.addText((later ? later + '   ·   ' : '') + '가정: ' + assume, { isTextBox: true, x: M, y: ly, w: CW, h: 0.28, fontSize: 12, color: C.accent4, margin: 0 });
  const ry = ly + 0.36, rh = 0.74;
  s.addShape('roundRect', { x: M, y: ry, w: CW, h: rh, rectRadius: 0.08, fill: { color: C.background1 }, line: { color: C.accent6, width: 1 }, objectName: 'risk' });
  s.addText('위험 · 대응', { isTextBox: true, x: M + 0.25, y: ry, w: 1.5, h: rh, fontSize: 14, bold: true, color: C.text2, valign: 'middle', margin: 0 });
  const rr = [];
  risks.forEach((r, i) => {
    rr.push({ text: r[0], options: { fontSize: 13, color: C.text1 } });
    rr.push({ text: '  →  ' + r[1], options: { fontSize: 13, bold: true, color: C.accent1, breakLine: i < risks.length - 1 } });
  });
  s.addText(rr, { isTextBox: true, x: M + 1.75, y: ry, w: CW - 2.0, h: rh, valign: 'middle', margin: 0 });
}

function tocSlide(d, eb, total, items) {
  const s = contentSlide(d, eb, '목차', '', 2, total);
  d.pageOffset = 0;
  const C = d.C, y0 = 1.95, rh = Math.min(0.72, 4.75 / items.length);
  items.forEach((it, i) => {
    const y = y0 + i * rh;
    if (i > 0) s.addShape('line', { x: M, y, w: CW, h: 0, line: { color: C.accent6, width: 0.75 } });
    s.addText(String(i + 1).padStart(2, '0'), { isTextBox: true, x: M, y, w: 0.9, h: rh, fontSize: 20, bold: true, color: C.accent1, valign: 'middle', margin: 0 });
    s.addText(it[0], { isTextBox: true, x: M + 1.0, y, w: 4.4, h: rh, fontSize: 19, bold: true, color: C.text2, valign: 'middle', margin: 0 });
    s.addText(it[1] || '', { isTextBox: true, x: M + 5.5, y, w: CW - 6.5, h: rh, fontSize: 14, color: C.text1, valign: 'middle', margin: 0 });
    s.addText(String(it[2]).padStart(2, '0'), { isTextBox: true, x: W - M - 0.8, y, w: 0.8, h: rh, fontSize: 14, bold: true, color: C.accent4, align: 'right', valign: 'middle', margin: 0 });
  });
  return s;
}
function summarySlide(d, s, rows) {
  const C = d.C, y0 = 2.1, rh = rows.length > 5 ? 0.78 : 0.86, lw = 1.6;
  rows.forEach((r, i) => {
    const y = y0 + i * rh, hi = !!r[2];
    s.addShape('roundRect', { x: M, y: y + 0.04, w: CW, h: rh - 0.12, rectRadius: 0.08, fill: { color: hi ? C.accent5 : C.background2 },
      line: hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'sum' + (i + 1) });
    s.addText(r[0], { isTextBox: true, x: M + 0.3, y: y + 0.04, w: lw, h: rh - 0.12, fontSize: 17, bold: true, color: hi ? C.accent1 : C.text2, valign: 'middle', margin: 0 });
    s.addText(r[1], { isTextBox: true, x: M + 0.3 + lw, y: y + 0.04, w: CW - lw - 0.6, h: rh - 0.12, fontSize: 15, color: C.text1, valign: 'middle', margin: 0 });
  });
}

// ===== 2027 보고서화 (원고 확정본 기준, 261209) =====
const ORANGE = 'F08300';
function lead(d, s, text, y, h = 0.6) {
  s.addText(text, { isTextBox: true, x: M, y, w: CW, h, fontSize: 16, color: d.C.text1, valign: 'top', margin: 0 });
}
function box(s, C, x, y, w, h, opt = {}) {
  s.addShape('roundRect', { x, y, w, h, rectRadius: 0.08, fill: { color: opt.fill || C.background2 },
    line: opt.line ? { color: opt.line, width: opt.lw || 1.25 } : { type: 'none' }, objectName: opt.name });
}
function txt(s, runs, x, y, w, h, o = {}) {
  s.addText(runs, Object.assign({ isTextBox: true, x, y, w, h, valign: 'top', margin: 0 }, o));
}
function bl(lines, C, size = 13, color) {
  return lines.map((t, i) => ({ text: t, options: { bullet: { indent: 12 }, fontSize: size, color: color || C.text1, paraSpaceAfter: 4, breakLine: i < lines.length - 1 } }));
}
function marker(s, C, x, y, n) {
  s.addShape('ellipse', { x, y, w: 0.34, h: 0.34, fill: { color: ORANGE }, line: { color: 'FFFFFF', width: 1.5 } });
  s.addText(String(n), { isTextBox: true, x, y, w: 0.34, h: 0.34, fontSize: 12, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle', margin: 0 });
}
function screenWithMarkers(d, s, img, ratio, notes, pts, caption) {
  screenSlide(d, s, img, ratio, notes, caption);
  const iw = 8.5, ih = iw / ratio, iy = 2.15;
  pts.forEach((p, i) => marker(s, d.C, M + p[0] * iw - 0.17, iy + p[1] * ih - 0.17, i + 1));
}
function arrow(s, C, x, y, w, h, size = 26) {
  s.addText('›', { isTextBox: true, x, y, w, h, fontSize: size, color: C.accent4, align: 'center', valign: 'middle', margin: 0 });
}

// ---------- 개인 업무계획 ----------
async function personal(out) {
  const d = makeDeck(); const { C } = d; const T = 9; const EB = '2027 개인 업무계획'; const EB3 = '3. AI로 일하는 스쿨서비스 파트';
  cover(d, '2027 개인 업무계획', 'AI로 일하는 스쿨서비스 파트', 'AI 기반 업무 효율화와 사이트 운영 개선');
  tocSlide(d, EB, T, [
    ['파트장의 역할과 운영 원칙', '', 3], ['사이트 운영의 고질적 문제', '', 4], ['AI로 일하는 스쿨서비스 파트', '운영 방향 · 추진 과제 · 화면 예시', 5],
    ['2027 스쿨서비스 주요 업무', '', 8], ['결론 · 효율화 효과', '', 9]]);

  // 1. 역할과 운영 원칙
  let s = contentSlide(d, EB, '1. 파트장의 역할과 운영 원칙', 'AI를 파트의 기본 업무 방식으로 삼아, 사이트의 고질적인 문제를 개선해 나가고, 운영의 효율화를 추진한다.', 3, T);
  const lw = 7.6, rows = [
    ['파트장의 역할', '개편과 운영을 병행할 수 있도록 AI 활용 업무 체계를 설계하고 파트에 정착시킴'],
    ['운영 원칙', '오류는 먼저 찾고(자동 점검), 업데이트는 빠짐없이 알리고(안내 기준·AI 초안 마련), 운영은 매뉴얼과 자동화를(사람 의존 해소) 정착시킴'],
    ['인력 한계 극복', '운영 관리 페이지(파트 업무를 기록·관리하는 내부 페이지, 2026.11 구축)에 업무 데이터를 모으고, AI 에이전트를 파트원의 업무 비서로 활용해 적은 인원으로 빠르게 대응하도록 함'],
  ];
  rows.forEach((r, i) => {
    const y = 2.1 + i * 1.45;
    box(s, C, M, y, lw, 1.3, { name: 'role' + (i + 1) });
    txt(s, r[0], M + 0.3, y, 1.9, 1.3, { fontSize: 16, bold: true, color: C.text2, valign: 'middle' });
    txt(s, r[1], M + 2.2, y, lw - 2.5, 1.3, { fontSize: 14, color: C.text1, valign: 'middle' });
  });
  const gx = M + lw + 0.3, gw = CW - lw - 0.3, gh = 3 * 1.45 - 0.15;
  box(s, C, gx, 2.1, gw, gh, { fill: C.accent1, name: 'goal' });
  txt(s, '2027 목표', gx + 0.35, 2.3, gw - 0.7, 0.4, { fontSize: 16, bold: true, color: 'FFFFFF' });
  [['50', '%', '반복 업무 시간 절감'], ['50', '%', '업데이트 안내 누락 감소'], ['3', '건 이상', '사이트 운영 자동화 사내 공유']].forEach((g, i) => {
    const y = 2.8 + i * 0.95;
    txt(s, [{ text: g[0], options: { fontSize: 34, bold: true, color: 'FFFFFF' } }, { text: ' ' + g[1], options: { fontSize: 16, bold: true, color: 'FFFFFF' } }], gx + 0.35, y, 1.9, 0.8, { valign: 'middle' });
    txt(s, g[2], gx + 2.25, y, gw - 2.5, 0.8, { fontSize: 14, color: 'FFFFFF', valign: 'middle' });
  });
  s.addShape('line', { x: gx + 0.35, y: 5.72, w: gw - 0.7, h: 0, line: { color: C.accent5, width: 1 } });
  txt(s, '데이터 기반 운영', gx + 0.35, 5.8, gw - 0.7, 0.4, { fontSize: 14, bold: true, color: 'FFFFFF', valign: 'middle' });

  // 2. 고질적 문제
  s = contentSlide(d, EB, '2. 사이트 운영의 고질적 문제', '', 4, T);
  const probs = [
    ['사이트 오류를 선생님 전화로 처음 안다', ['링크·자료 다운로드·뷰어 오류를 먼저 확인하는 체계 없음']],
    ['사이트 업데이트 안내가 부족하다', ['페이지가 바뀌어도 선생님께 안내가 빠짐, 무엇을 어디까지 알릴지 기준 없음', '타 부서도 업데이트 내역 파악 어려움']],
    ['사이트 운영이 사람 중심이라 자동화·매뉴얼이 부족하다', ['페이지별 담당·처리 방법이 담당자 머릿속에만 있고 매뉴얼 없음', '반복 업무를 사람이 직접 처리, 본인도 모르는 반복 업무 존재(소요 시간·반복 빈도 미기록)', '4명이 개편과 운영을 동시 수행해 자동화는 늘 후순위, 기존 도구(엑셀·AI Assistant)는 방법 제시에 그쳐 실제 처리까지 이어지지 않음']],
  ];
  const pw = (CW - 0.6) / 3;
  probs.forEach((p, i) => {
    const x = M + i * (pw + 0.3), y = 1.95, h = 4.7;
    box(s, C, x, y, pw, h, { name: 'prob' + (i + 1) });
    txt(s, '핵심 문제 ' + (i + 1), x + 0.3, y + 0.3, pw - 0.6, 0.35, { fontSize: 13, bold: true, color: C.accent1 });
    txt(s, p[0], x + 0.3, y + 0.7, pw - 0.6, 1.0, { fontSize: 19, bold: true, color: C.text2 });
    s.addShape('line', { x: x + 0.3, y: y + 1.85, w: pw - 0.6, h: 0, line: { color: C.accent6, width: 1 } });
    txt(s, bl(p[1], C, 14), x + 0.3, y + 2.05, pw - 0.6, h - 2.25);
  });

  // 3-1. 운영 방향 (매트릭스)
  s = contentSlide(d, EB3, '3-1. 운영 방향', '고질적 문제별 해결 방향과 역할 분담', 5, T);
  const cols = [['고질적 문제', 2.75], ['', 0.35], ['해결 방향', 2.0], ['수행 업무(파트원)', 2.35], ['AI', 2.35], ['관리(파트장)', 2.33]];
  let cx = M; const xs = cols.map(c => { const v = cx; cx += c[1]; return v; });
  cols.forEach((c, j) => { if (c[0]) txt(s, c[0], xs[j] + 0.15, 2.05, c[1] - 0.2, 0.35, { fontSize: 13, bold: true, color: j === 4 ? C.accent2 : C.accent4 }); });
  const mrows = [
    ['문제 1', '사이트 오류를 선생님 전화로 처음 안다', '① 오류 먼저 발견', '오류 문의·점검 결과를 기록', '정기 자동 점검, 오류 유형·반복 분석', '점검 범위 결정, 개발사 오류 알림 연계'],
    ['문제 2', '사이트 업데이트 안내가 부족하다', '② 업데이트 안내', '업데이트를 로그에 기록, 확인 후 게시', '변경 감지, 누락 표시, 안내 문구 초안', '안내 등급 기준 마련, 주간 누락 점검'],
    ['문제 3', '사이트 운영이 사람 중심이라 자동화·매뉴얼이 부족하다', '③ 매뉴얼·자동화 전환', '처리 절차 매뉴얼화, 자기 반복 업무 1건 자동화', '매뉴얼 기반 초안, 기록 분석으로 자동화 후보 제안', '교차 담당 지정, AX 시간 보장·자동화 지원'],
  ];
  mrows.forEach((r, i) => {
    const y = 2.5 + i * 1.35, h = 1.2;
    box(s, C, xs[0], y, cols[0][1], h, { name: 'mp' + (i + 1) });
    txt(s, [{ text: r[0], options: { fontSize: 12, bold: true, color: C.accent4, breakLine: true, paraSpaceAfter: 3 } }, { text: r[1], options: { fontSize: 14, color: C.text2 } }], xs[0] + 0.2, y, cols[0][1] - 0.35, h, { valign: 'middle' });
    arrow(s, C, xs[1], y, cols[1][1], h);
    box(s, C, xs[2], y, cols[2][1] - 0.1, h, { fill: C.accent1, name: 'ms' + (i + 1) });
    txt(s, r[2], xs[2] + 0.15, y, cols[2][1] - 0.4, h, { fontSize: 16, bold: true, color: 'FFFFFF', valign: 'middle' });
    [3, 4, 5].forEach(j => {
      box(s, C, xs[j] + 0.05, y, cols[j][1] - 0.1, h, { fill: j === 4 ? C.accent5 : C.background1, line: j === 4 ? null : C.accent6 });
      txt(s, r[j], xs[j] + 0.25, y, cols[j][1] - 0.45, h, { fontSize: 14, color: C.text1, valign: 'middle' });
    });
  });

  // 3-2. 추진 과제
  s = contentSlide(d, EB3, '3-2. 추진 과제', '운영 관리 페이지에 업무 데이터를 쌓고 AI로 처리', 6, T);
  const groups = [
    { label: '① 오류 먼저 발견', hi: true, rows: [['사이트 정기 자동 점검', '주요 페이지·자료의 링크·다운로드·뷰어 접속 자동 점검', '2분기'], ['오류 문의 기록 · 분석', '오류 문의 기록, AI가 유형·반복 분석해 우선 점검 대상 선정', '4월~']] },
    { label: '② 업데이트 안내', hi: true, rows: [['사이트 변경 자동 감지', '페이지 변경을 자동으로 찾아 기록, AI가 안내 필요 여부 1차 판단', '2분기'], ['업데이트 로그 · 안내 기준', '업데이트 기록, 누락 자동 표시, 안내 등급 기준(공지·배너·메일)', '4월'], ['업데이트 현황 공유', '타 부서가 업데이트 현황을 직접 확인', '3분기']] },
    { label: '③ 매뉴얼·자동화 전환', hi: true, rows: [['운영 페이지 대장 · 매뉴얼', '운영 중인 페이지 20~30개와 담당자, 업무별 처리 매뉴얼 정리', '대장 1월 · 매뉴얼 2분기'], ['업무 기록 · AI 주간 요약', '운영 관리 페이지에 업무 기록, AI가 주간 요약과 보고 초안 작성', '1월~'], ['업무 요청 창구(Ops Desk)', '타 부서 요청을 한 창구로 받고 처리 현황 관리', '2분기'], ['파트원별 자동화 과제', '1인 1건, 2주 기록으로 대상 선정, 주 1회 2시간 AX 전용 시간', '1월 선정 · 4분기 재측정']] },
    { label: '축적 데이터와 AI 활용', rows: [['업무 기록', '업무별 소요 시간·담당 → AI 주간 요약, 분담 근거', ''], ['업데이트 로그', '페이지별 변경 내용·안내 여부 → AI 안내 문구 초안', ''], ['업무 요청 기록', '부서별 요청·처리 현황 → AI 요청 분류, 담당 배정', ''], ['오류 점검 · 문의 기록', '점검 결과·오류 문의 → AI 오류 유형·반복 분석', '']] },
  ];
  const gw2 = 2.0, nw = 2.45, tw = 1.9, y0 = 2.35, rh = 0.33;
  [['해결 방향', M], ['과제', M + gw2 + 0.1], ['설명', M + gw2 + nw + 0.2], ['시기', W - M - tw]].forEach(([t, x]) => txt(s, t, x, 1.98, 2, 0.3, { fontSize: 12, bold: true, color: C.accent4 }));
  let r = 0;
  groups.forEach((g, gi) => {
    const gy = y0 + r * rh + gi * 0.08, gh = g.rows.length * rh;
    s.addShape('rect', { x: M, y: gy + 0.02, w: gw2, h: gh - 0.04, fill: { color: g.hi ? C.accent5 : C.background2 }, line: { type: 'none' }, objectName: 'tg' + (gi + 1) });
    txt(s, g.label, M + 0.15, gy, gw2 - 0.25, gh, { fontSize: 13, bold: true, color: g.hi ? C.accent1 : C.text2, valign: 'middle' });
    g.rows.forEach((t, k) => {
      const y = gy + k * rh;
      s.addShape('line', { x: M + gw2 + 0.1, y: y + rh, w: CW - gw2 - 0.1, h: 0, line: { color: C.accent6, width: 0.5 } });
      txt(s, t[0], M + gw2 + 0.2, y, nw, rh, { fontSize: 12, bold: true, color: C.text2, valign: 'middle' });
      txt(s, t[1], M + gw2 + nw + 0.2, y, CW - gw2 - nw - tw - 0.3, rh, { fontSize: 11.5, color: C.text1, valign: 'middle' });
      if (t[2]) {
        const cw2 = Math.min(tw, 0.3 + t[2].length * 0.105);
        s.addShape('roundRect', { x: W - M - tw, y: y + 0.05, w: cw2, h: rh - 0.1, rectRadius: 0.1, fill: { color: C.background1 }, line: { color: C.accent1, width: 0.75 } });
        txt(s, t[2], W - M - tw, y + 0.05, cw2, rh - 0.1, { fontSize: 10.5, color: C.accent1, align: 'center', valign: 'middle' });
      }
    });
    r += g.rows.length;
  });

  // 3-3. 화면 예시
  s = contentSlide(d, EB3, '3-3. 화면 예시: 업데이트 로그', '파트원은 업데이트 로그에서 누락 건과 변경 사항을 확인하고, AI 초안으로 바로 처리한다.', 7, T);
  screenWithMarkers(d, s, 'screen_updatelog.png', 3200 / 1360, [
    ['현황 요약', '안내 누락 건수와 미확인 변경 건수를 상단에 표시'],
    ['누락 건 즉시 처리', '누락 항목 색상 구분, AI 안내 문구 초안 작성과 연결'],
    ['변경 자동 감지', "감지 건을 '확인 전'으로 등록, AI가 안내 등급 1차 판단"],
  ], [[0.02, 0.215], [0.955, 0.6], [0.445, 0.68]], '예시 화면 · 내용과 숫자는 예시');

  // 4. 주요 업무
  s = contentSlide(d, EB, '4. 2027 스쿨서비스 주요 업무', '파트 업무는 2030 로드맵에 따라 연도별 과제를 추진하고, 상시 운영 업무를 함께 맡는다.', 8, T);
  const hw = (CW - 0.3) / 2;
  [['로드맵 과제 (2027)', [['AI 작업공간(v3)', '9월 MVP 오픈, 파트장 직접 기획'], ['운영 점검', 'DB·GA 이용 지표 기준선 확보'], ['VOC 반영', '선생님 의견을 개선 과제로 연결']]],
   ['상시 운영 업무', [['콘텐츠 운영', '자료 변경 누락 없이 안내, 시즌 이벤트·오류 대응'], ['전자저작물·이북 업데이트', '진행 현황 통합 관리, 주간 목표·지연 점검'], ['파트 운영(파트장)', 'AI 운영 체계 정착, 파트원 자동화 과제 관리']]]].forEach((col, i) => {
    const x = M + i * (hw + 0.3);
    txt(s, col[0], x, 1.95, hw, 0.35, { fontSize: 15, bold: true, color: C.text2 });
    col[1].forEach((it, k) => {
      const y = 2.35 + k * 0.57;
      box(s, C, x, y, hw, 0.5, { name: 'work' + i + k, fill: (i === 1 && k === 2) ? C.accent5 : C.background2, line: (i === 1 && k === 2) ? C.accent1 : null });
      txt(s, it[0], x + 0.2, y, 2.45, 0.5, { fontSize: 13, bold: true, color: C.text2, valign: 'middle' });
      txt(s, it[1], x + 2.65, y, hw - 2.8, 0.5, { fontSize: 12, color: C.text1, valign: 'middle' });
    });
  });
  txt(s, '파트 운영 출발점: 2주 업무 전수 기록', M, 4.12, CW, 0.32, { fontSize: 14, bold: true, color: C.accent1 });
  flowRow(d, s, 4.48, 1.1, [
    { tag: '2026.12', title: '2주 업무 전수 기록', body: '부서장 제안' },
    { title: 'AI 분석', body: '반복·숨은 업무 분석' },
    { tag: '1월', title: '자동화 과제 선정', body: '1인 1건', hi: true },
    { tag: '4분기', title: '재측정', body: '같은 방식으로 재기록' }]);
  txt(s, '운영 원칙 · 실무가 많아도 AX를 미루지 않는다', M, 5.7, CW, 0.32, { fontSize: 14, bold: true, color: C.text2 });
  const segs = [['1월', '2주 기록 분석·자동화 과제 선정·운영 페이지 대장 정리만', 3.2, C.accent5, C.accent1], ['2~3월', '사이트 안정 운영 우선', 3.0, C.background2, C.text2], ['4월~', '나머지 기반 작업', CW - 6.3, C.accent5, C.accent1]];
  let sx = M;
  segs.forEach(g => {
    s.addShape('rect', { x: sx, y: 6.05, w: g[2] - 0.05, h: 0.7, fill: { color: g[3] }, line: { type: 'none' } });
    txt(s, [{ text: g[0], options: { fontSize: 13, bold: true, color: g[4], breakLine: true, paraSpaceAfter: 2 } }, { text: g[1], options: { fontSize: 12, color: C.text1 } }], sx + 0.15, 6.05, g[2] - 0.3, 0.7, { valign: 'middle' });
    sx += g[2];
  });

  // 5. 결론
  s = contentSlide(d, EB, '5. 결론 · 효율화 효과', 'AI로 일하는 방식을 파트에 정착시켜, 사람 중심 운영을 매뉴얼·자동화 기반으로 바꾸고 사이트 오류는 먼저 찾고 업데이트는 빠짐없이 안내한다.', 9, T);
  const cr = [['사이트 오류', '선생님 전화로 처음 인지', '정기 자동 점검·오류 문의 분석으로 먼저 발견'],
    ['업데이트 안내', '페이지가 바뀌어도 안내 부족', '변경 감지·안내 기준·AI 초안으로 누락 50% 감소'],
    ['운영 방식', '담당자 기억과 수작업에 의존', '매뉴얼·교차 담당으로 누구나 처리'],
    ['반복 업무', '담당자가 수작업으로 처리', '1인 1건 자동화, 반복 업무 시간 50% 절감']];
  const c1 = 2.2, c2 = 3.9, ca = 0.5, c3 = CW - c1 - c2 - ca, cy = 2.25;
  txt(s, '현재', M + c1 + 0.2, cy, 2, 0.35, { fontSize: 14, bold: true, color: C.accent4 });
  txt(s, '2027년 말', M + c1 + c2 + ca + 0.2, cy, 2, 0.35, { fontSize: 14, bold: true, color: C.accent1 });
  cr.forEach((row, i) => {
    const y = cy + 0.45 + i * 0.92, h = 0.8;
    box(s, C, M, y, c1 + c2, h, { name: 'cmp' + (i + 1) });
    txt(s, row[0], M + 0.25, y, c1 - 0.3, h, { fontSize: 16, bold: true, color: C.text2, valign: 'middle' });
    txt(s, row[1], M + c1 + 0.2, y, c2 - 0.3, h, { fontSize: 14, color: C.accent4, valign: 'middle' });
    arrow(s, C, M + c1 + c2, y, ca, h, 24);
    box(s, C, M + c1 + c2 + ca, y, c3, h, { fill: C.accent5 });
    const m = row[2].match(/^(.*?)(\d+%)(.*)$/);
    const runs = m ? [{ text: m[1], options: { fontSize: 15, bold: true, color: C.accent1 } }, { text: m[2], options: { fontSize: 22, bold: true, color: C.accent1 } }, { text: m[3], options: { fontSize: 15, bold: true, color: C.accent1 } }]
      : [{ text: row[2], options: { fontSize: 15, bold: true, color: C.accent1 } }];
    txt(s, runs, M + c1 + c2 + ca + 0.25, y, c3 - 0.4, h, { valign: 'middle' });
  });
  txt(s, '※ 50% 기준: 반복 업무는 12월 2주 기록 대비, 안내 누락은 4월 업데이트 로그 도입 첫 달 대비', M, cy + 0.45 + 4 * 0.92 + 0.05, CW, 0.3, { fontSize: 12, color: C.accent4 });

  await d.pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
}

// ---------- 신규 사업계획서 ----------
async function newbiz(out) {
  const d = makeDeck(); const { C } = d; const T = 8; const EB = '2027 신규 사업계획서';
  let s = cover(d, '2027 신규 사업계획서', 'YBM 교과서 첫 수업 지원 운영안', '');
  txt(s, '처음 YBM 교과서를 맡은 선생님의 수업 준비 불안을 해소하고, Y클라우드 활용 안내로 안정적인 수업 운영과 교과서 신뢰를 구축한다.', M, 4.2, 10.5, 0.9, { fontSize: 18, color: C.text1 });
  tocSlide(d, EB, T, [['추진 배경', '', 3], ['서비스 구성', '', 4], ['화면 예시', '', 5], ['데이터 수집 · 활용', '', 6], ['추진 일정 · 분기별 목표', '', 7], ['추진 체계 · 협업 부서', '', 8]]);

  // 1. 추진 배경
  s = contentSlide(d, EB, '1. 추진 배경', 'YBM 교과서를 채택한 학교의 선생님은 대부분 Y클라우드에 가입한다. 문제는 첫 수업 준비 때 Y클라우드가 도움이 되지 않으면 가입만 하고 쓰지 않는다는 것이다.', 3, T);
  const P = [['첫 수업 준비 기간이 짧다', ['2월 말 담당 교과가 정해지고 바로 3월 첫 수업', '처음 쓰는 교과서라 구성과 자료 위치를 모름']],
    ['Y클라우드 활용 안내가 부족하다', ['첫 접속 때 무엇부터 볼지 안내 없음, 자료가 메뉴별로 흩어져 있음', '첫 경험이 어려우면 가입만 하고 쓰지 않게 됨']],
    ['초임 선생님의 1년을 돕는 안내가 없다', ['학사 일정·평가·기록이 모두 처음이지만 시기별 안내 없음']],
    ['예비 교사 단계에서 Y클라우드를 접할 기회가 없다', ['전국 교대와 MOU를 맺었지만 예비 교사 대상 사이트 서비스 없음', '발령 전에 써 보지 못해 첫 수업 준비 때 Y클라우드를 처음 접함']]];
  const qw = (CW - 0.9) / 4;
  P.forEach((p, i) => {
    const x = M + i * (qw + 0.3), y = 2.25, h = 2.9;
    box(s, C, x, y, qw, h, { name: 'bg' + (i + 1) });
    txt(s, '문제 ' + (i + 1), x + 0.25, y + 0.22, qw - 0.5, 0.3, { fontSize: 12, bold: true, color: C.accent1 });
    txt(s, p[0], x + 0.25, y + 0.55, qw - 0.5, 0.95, { fontSize: 15, bold: true, color: C.text2 });
    txt(s, bl(p[1], C, 12), x + 0.25, y + 1.55, qw - 0.5, h - 1.65);
  });
  // 문제 4 근거
  const ex = M + 3 * (qw + 0.3);
  s.addShape('line', { x: ex + qw / 2, y: 5.15, w: 0, h: 0.15, line: { color: C.accent1, width: 1.25 } });
  const by = 5.3, bh = 0.95, bwA = 4.1;
  box(s, C, M + CW - bwA * 2 - 0.3, by, bwA, bh, { line: C.accent1, fill: C.background1 });
  txt(s, [{ text: '2,821', options: { fontSize: 30, bold: true, color: C.accent1 } }, { text: ' 명', options: { fontSize: 15, bold: true, color: C.accent1 } }], M + CW - bwA * 2 - 0.1, by, 1.75, bh, { valign: 'middle' });
  txt(s, '새로 발령될 선생님 규모: 2027학년도 공립 초등교사 선발 예정(교육부 사전 예고, 2026.8)', M + CW - bwA * 2 + 1.6, by, bwA - 2.05, bh, { fontSize: 12, color: C.text1, valign: 'middle' });
  box(s, C, M + CW - bwA, by, bwA, bh, { line: C.accent1, fill: C.background1 });
  txt(s, [{ text: '경쟁사', options: { fontSize: 12, bold: true, color: C.accent1, breakLine: true, paraSpaceAfter: 3 } }, { text: '비바샘(비상교육)은 예비 교사 회원 유형을 운영하지만 교대 MOU는 없음(2026년 12월 확인)', options: { fontSize: 12, color: C.text1 } }], M + CW - bwA + 0.2, by, bwA - 0.4, bh, { valign: 'middle' });
  txt(s, '문제 4 근거', M + CW - bwA * 2 - 1.5, by, 1.1, bh, { fontSize: 12, bold: true, color: C.accent1, valign: 'middle', align: 'right' });
  s.addShape('line', { x: M, y: 6.38, w: CW, h: 0, line: { color: C.accent6, width: 0.75 } });
  txt(s, [{ text: '추진 근거  ', options: { fontSize: 13, bold: true, color: C.text2 } }, { text: "2030 Y클라우드 전략 'AI 작업공간' 중학 실행계획의 '첫 2주 완성팩'을 초등과 예비 교사로 확장", options: { fontSize: 13, color: C.text1 } }], M, 6.45, CW, 0.35, { valign: 'middle' });

  // 2. 서비스 구성 (선생님 여정)
  s = contentSlide(d, EB, '2. 서비스 구성', '첫 2주 완성팩을 중심에 두고 예비 교사부터 발령 1년 차까지 이어서 지원해, 가입한 선생님이 첫 수업부터 Y클라우드를 실제로 쓰게 한다.', 4, T);
  const sw = 3.4, mw = CW - sw * 2 - 0.8, sy = 2.3, sh = 3.6;
  const stages = [['예비 교사', M], ['발령 직후 · 2월 말~3월 2주', M + sw + 0.4], ['발령 1년 차', M + sw + 0.4 + mw + 0.4]];
  stages.forEach(([t, x], i) => {
    const w = i === 1 ? mw : sw;
    s.addShape('rect', { x, y: sy, w, h: 0.38, fill: { color: C.text2 }, line: { type: 'none' } });
    txt(s, t, x + 0.15, sy, w - 0.3, 0.38, { fontSize: 13, bold: true, color: 'FFFFFF', valign: 'middle' });
    if (i < 2) arrow(s, C, x + w, sy + 0.38, 0.4, sh, 30);
  });
  const svc = (x, y, w, h, n, title, prob, lines, hi) => {
    box(s, C, x, y, w, h, { fill: hi ? C.accent5 : C.background2, line: hi ? C.accent1 : null });
    txt(s, [{ text: n + ' ' + title, options: { fontSize: 15, bold: true, color: hi ? C.accent1 : C.text2 } }], x + 0.2, y + 0.12, w - 1.3, 0.4, { valign: 'middle' });
    s.addShape('roundRect', { x: x + w - 1.0, y: y + 0.17, w: 0.8, h: 0.3, rectRadius: 0.1, fill: { color: C.background1 }, line: { color: C.accent4, width: 0.75 } });
    txt(s, prob, x + w - 1.0, y + 0.17, 0.8, 0.3, { fontSize: 10.5, color: C.accent4, align: 'center', valign: 'middle' });
    txt(s, bl(lines, C, 12), x + 0.2, y + 0.6, w - 0.4, h - 0.7);
  };
  const cy0 = sy + 0.5, ch = sh - 0.12;
  svc(M, cy0, sw, ch, '④', '예비 교사 회원', '문제 4', ['대상: 교대 재학생·임용 준비생, 학생 인증 기반 회원 유형 신설', 'YBM 교과서 기반 수업 지도안, 임용 수업 실연·교생 실습 자료 제공', 'MOU 교대 우선 안내, 발령 후 저장 자료를 이어서 사용']);
  const mx = M + sw + 0.4, mh = (ch - 0.15) / 2;
  svc(mx, cy0, mw, mh, '①', '첫 2주 완성팩', '문제 1', ['대상: 처음 YBM 교과서를 맡은 선생님', '담당 교과서 첫 단원 차시 요약, 진단평가 초안, 단원 자료를 한 번에 제공', '교과서 자료 정보 DB로 교과서별 자동 구성'], true);
  svc(mx, cy0 + mh + 0.15, mw, mh, '②', 'Y클라우드 첫 사용 안내', '문제 2', ['담당 교과서 등록 → 자료 위치 → 수업 도구 순서로 안내', '2월 말 안내 메일·사이트 배너로 먼저 알리고, 쓰지 않는 선생님께 다시 안내']);
  svc(mx + mw + 0.4, cy0, sw, ch, '③', '첫 1년 큐레이션', '문제 3', ['시기: 완성팩 이후 학년 말까지', '시기별 할 일과 자료 안내(학기 초 → 1학기 말 평가·기록 → 2학기)', '기존 자료를 다시 구성해 제공']);
  txt(s, [{ text: '연계  ', options: { fontSize: 12, bold: true, color: C.text2 } }, { text: '완성팩 화면은 AI 작업공간(v3), 자료는 교과서 자료 정보 DB(2027년 4분기 사이트 반영) 활용', options: { fontSize: 12, color: C.text1, breakLine: true } },
    { text: '범위  ', options: { fontSize: 12, bold: true, color: C.text2 } }, { text: '2027년 초등 우선 적용 후 학교급 확대', options: { fontSize: 12, color: C.text1 } }], M, 6.42, CW, 0.55);

  // 3. 화면 예시
  s = contentSlide(d, EB, '3. 화면 예시', '발령 1년 차 선생님은 내 홈에서 완성팩과 1년 큐레이션을 함께 확인한다.', 5, T);
  screenWithMarkers(d, s, 'screen_first2weeks.png', 3200 / 1430, [
    ['저장 자료 승계', '예비 교사 시기 저장 자료를 발령 후 계정에서 이어서 사용'],
    ['첫 2주 완성팩', '담당 교과서 기준 자료 4종 제공, 이용 진행률 표시'],
    ['첫 1년 큐레이션', '현재 시기 강조, 다음 달 할 일과 자료 미리 안내'],
  ], [[0.02, 0.255], [0.2, 0.385], [0.785, 0.385]], '※ 예시 화면 · 내용과 숫자는 예시');

  // 4. 데이터 수집 · 활용
  s = contentSlide(d, EB, '4. 데이터 수집 · 활용', '', 6, T);
  txt(s, '데이터 수집', M, 1.95, CW, 0.35, { fontSize: 15, bold: true, color: C.text2 });
  flowRow(d, s, 2.35, 1.2, [
    { title: '예비 교사', body: '가입 교대·학년, 저장 자료' },
    { title: '발령 후 계정 전환', body: '발령 학교급, 담당 교과' },
    { title: '발령 1년 차', body: '완성팩·첫 사용 안내·큐레이션 이용 기록', hi: true }]);
  // 가지 도식
  const tY = 4.45, n5 = 5, tg = 0.2, tW = (CW - tg * 4) / 5;
  txt(s, '데이터 활용', M, 3.6, 3, 0.35, { fontSize: 15, bold: true, color: C.text2 });
  s.addShape('line', { x: M + tW / 2, y: 4.15, w: CW - tW, h: 0, line: { color: C.accent4, width: 1.25 } });
  s.addShape('line', { x: M + CW / 2, y: 3.55, w: 0, h: 0.6, line: { color: C.accent4, width: 1.25 } });
  [['미이용 선생님 파악', '가입 후 쓰지 않는 선생님께 첫 사용 안내 다시 발송', true], ['완성팩 구성 개선', '이용 상위 자료를 기준으로 다음 해 구성'], ['첫 사용 안내 개선', '안내 단계별 이탈과 문의 유형 분석'], ['큐레이션 시기 조정', '이용이 몰리는 시기에 맞춰 안내 시점 조정'], ['MOU 성과 확인', '교대별 가입·이용 현황을 편집국(MOU 담당)과 공유']].forEach((t, i) => {
    const x = M + i * (tW + tg);
    s.addShape('line', { x: x + tW / 2, y: 4.15, w: 0, h: 0.3, line: { color: C.accent4, width: 1.25 } });
    box(s, C, x, tY, tW, 2.1, { fill: t[2] ? C.accent5 : C.background1, line: t[2] ? C.accent1 : C.accent6, name: 'use' + (i + 1) });
    txt(s, [{ text: t[0], options: { fontSize: 15, bold: true, color: C.accent1, breakLine: true, paraSpaceAfter: 8 } }, { text: t[1], options: { fontSize: 13, color: C.text1 } }], x + 0.2, tY + 0.2, tW - 0.4, 1.9);
  });

  // 5. 추진 일정
  s = contentSlide(d, EB, '5. 추진 일정 · 분기별 목표 (2027)', '', 7, T);
  const qs = [['1분기', '사전 협의', ['2~3월 안정 운영 우선(2027년은 준비의 해): 기존 콘텐츠로 가볍게 안내']],
    ['2분기', '기획 · 프로토', ['서비스 기획(4~5월)', '프로토(6월), 내부 보고']],
    ['3분기', 'MVP 오픈 (9월)', ['MVP 개발(7~8월)'], true],
    ['4분기', '1차 검증 · 고도화', ['1차 검증(~10월)', '고도화·수정(11~12월)', '완성팩 구성(DB 연계), 첫 사용 안내 구성', '현직 선생님 이용 현황 기준선 확보(2028년 비교용)']]];
  const qg = 0.25, qW = (CW - qg * 3) / 4, ty = 2.0;
  s.addShape('line', { x: M, y: ty + 0.85, w: CW, h: 0, line: { color: C.accent6, width: 2 } });
  qs.forEach((q, i) => {
    const x = M + i * (qW + qg);
    txt(s, [{ text: q[0] + '  ', options: { fontSize: 18, bold: true, color: C.text2 } }, { text: q[1], options: { fontSize: 15, bold: true, color: q[3] ? ORANGE : C.accent1 } }], x, ty, qW, 0.6, { valign: 'middle' });
    s.addShape('ellipse', { x, y: ty + 0.75, w: 0.2, h: 0.2, fill: { color: q[3] ? ORANGE : C.accent1 }, line: { type: 'none' } });
    txt(s, bl(q[2], C, 13), x, ty + 1.15, qW - 0.1, 2.6);
  });
  // 9월 마일스톤
  const mx9 = M + 2 * (qW + qg) + 0.85;
  s.addShape('roundRect', { x: mx9 - 0.85, y: ty + 1.6, w: 1.7, h: 0.45, rectRadius: 0.1, fill: { color: ORANGE }, line: { type: 'none' } });
  txt(s, '9월 MVP 오픈', mx9 - 0.85, ty + 1.6, 1.7, 0.45, { fontSize: 13, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
  txt(s, '2028년', M, 5.0, CW, 0.35, { fontSize: 15, bold: true, color: C.text2 });
  flowRow(d, s, 5.4, 1.15, [
    { tag: '1월', title: '2차 오픈', body: '첫 2주 완성팩·첫 사용 안내', hi: true },
    { tag: '2~3월', title: '이용 검증', body: '' },
    { tag: '6월', title: '베타(v1) 오픈', body: '첫 1년 큐레이션 포함' }]);

  // 6. 추진 체계
  s = contentSlide(d, EB, '6. 추진 체계 · 협업 부서', '스쿨서비스 파트(4명)가 주관하고 편집국·영업과 함께 추진한다. 완성팩 화면은 AI 작업공간(v3) 기획 안에서 함께 진행한다.', 8, T);
  const lx = M, lW = 5.3, ly = 2.45, lH = 4.0;
  box(s, C, lx, ly, lW, lH, { fill: C.accent1, name: 'owner' });
  txt(s, [{ text: '주관', options: { fontSize: 13, bold: true, color: C.accent5, breakLine: true, paraSpaceAfter: 2 } }, { text: '스쿨서비스 파트', options: { fontSize: 24, bold: true, color: 'FFFFFF' } }], lx + 0.35, ly + 0.3, lW - 0.7, 1.0);
  [['서비스 기획·화면 설계', '완성팩·큐레이션 화면'], ['예비 교사 회원 운영', '가입·계정 전환, MOU 교대 안내'], ['콘텐츠', '첫 사용 안내 제작, 완성팩 자료 선정']].forEach((r, i) => {
    const y = ly + 1.45 + i * 0.82;
    s.addShape('line', { x: lx + 0.35, y, w: lW - 0.7, h: 0, line: { color: C.accent5, width: 0.75 } });
    txt(s, [{ text: r[0], options: { fontSize: 14, bold: true, color: 'FFFFFF', breakLine: true, paraSpaceAfter: 2 } }, { text: r[1], options: { fontSize: 13, color: C.accent5 } }], lx + 0.35, y + 0.1, lW - 0.7, 0.7);
  });
  const rx = lx + lW + 1.2, rW = W - M - rx, rH = 1.1;
  txt(s, '협업 부서', rx, ly - 0.42, rW, 0.35, { fontSize: 14, bold: true, color: C.text2 });
  [['편집국(MOU 담당)', '교대별 안내 창구, 교내 홍보'], ['편집국', '완성팩 자료 구성, 교과서별 자료 선정 검토'], ['영업', '예비 교사 모집, Y클라우드 서비스 적극 홍보']].forEach((r, i) => {
    const y = ly + i * (rH + 0.35);
    box(s, C, rx, y, rW, rH, { fill: C.background1, line: C.accent6, name: 'dept' + (i + 1) });
    txt(s, [{ text: r[0], options: { fontSize: 15, bold: true, color: C.accent1, breakLine: true, paraSpaceAfter: 4 } }, { text: r[1], options: { fontSize: 13, color: C.text1 } }], rx + 0.25, y, rW - 0.5, rH, { valign: 'middle' });
    s.addShape('line', { x: lx + lW, y: y + rH / 2, w: rx - lx - lW, h: 0, line: { color: C.accent1, width: 1.25, endArrowType: 'triangle' } });
  });

  await d.pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
}

(async () => {
  const outDir = REPO + '/docs';
  await personal(path.join(outDir, '2027_개인업무계획_261209_보고서.pptx'));
  await newbiz(path.join(outDir, '2027_신규사업계획서_261209_보고서.pptx'));
  console.log('ok');
})();
