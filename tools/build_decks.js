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
  d.pageOffset = 1;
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
function decisionSlide(d, s, items) {
  const C = d.C, y0 = 2.15, rh = 1.3;
  items.forEach((it, i) => {
    const y = y0 + i * (rh + 0.22);
    s.addShape('roundRect', { x: M, y, w: CW, h: rh, rectRadius: 0.08, fill: { color: i === 0 ? C.accent5 : C.background2 },
      line: i === 0 ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'ask' + (i + 1) });
    s.addShape('ellipse', { x: M + 0.35, y: y + rh / 2 - 0.3, w: 0.6, h: 0.6, fill: { color: i === 0 ? C.accent1 : C.text2 }, line: { type: 'none' } });
    s.addText(String(i + 1), { isTextBox: true, x: M + 0.35, y: y + rh / 2 - 0.3, w: 0.6, h: 0.6, fontSize: 20, bold: true, color: C.background1, align: 'center', valign: 'middle', margin: 0 });
    s.addText([{ text: it[0], options: { fontSize: 20, bold: true, color: i === 0 ? C.accent1 : C.text2, breakLine: true, paraSpaceAfter: 4 } },
               { text: it[1], options: { fontSize: 15, color: C.text1 } }],
      { isTextBox: true, x: M + 1.25, y, w: CW - 1.6, h: rh, valign: 'middle', margin: 0 });
  });
}

function promiseSlide(d, s, qs) {
  const C = d.C, gap = 0.3, w = (CW - gap * 3) / 4, y = 2.15, h = 3.1;
  qs.forEach((q, i) => {
    const x = M + i * (w + gap);
    s.addShape('roundRect', { x, y, w, h, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: 'none' }, objectName: 'q' + (i + 1) });
    s.addText(`${i + 1}분기`, { isTextBox: true, x: x + 0.3, y: y + 0.25, w: w - 0.6, h: 0.4, fontSize: 16, bold: true, color: C.accent1, margin: 0 });
    s.addText(q[0], { isTextBox: true, x: x + 0.3, y: y + 0.7, w: w - 0.6, h: 1.0, fontSize: 20, bold: true, color: C.text2, valign: 'top', margin: 0 });
    s.addShape('line', { x: x + 0.3, y: y + 1.85, w: w - 0.6, h: 0, line: { color: C.accent6, width: 1 } });
    s.addText([{ text: '확인 기준', options: { fontSize: 12, bold: true, color: C.accent4, breakLine: true, paraSpaceAfter: 4 } },
               { text: q[1], options: { fontSize: 14, color: C.text1 } }],
      { isTextBox: true, x: x + 0.3, y: y + 2.0, w: w - 0.6, h: h - 2.15, valign: 'top', margin: 0 });
    if (i < 3) s.addText('›', { isTextBox: true, x: x + w, y, w: gap, h, fontSize: 24, color: C.accent4, align: 'center', valign: 'middle', margin: 0 });
  });
}

function goalTimeline(d, s, qs) {
  const C = d.C, gap = 0.3, w = (CW - gap * 3) / 4, y = 2.15, h = 3.75;
  qs.forEach((q, i) => {
    const x = M + i * (w + gap);
    s.addShape('roundRect', { x, y, w, h, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: 'none' }, objectName: 'q' + (i + 1) });
    s.addText(`${i + 1}분기`, { isTextBox: true, x: x + 0.3, y: y + 0.25, w: w - 0.6, h: 0.36, fontSize: 15, bold: true, color: C.accent1, margin: 0 });
    s.addText(q.goal, { isTextBox: true, x: x + 0.3, y: y + 0.65, w: w - 0.6, h: 0.85, fontSize: 19, bold: true, color: C.text2, valign: 'top', margin: 0 });
    s.addShape('line', { x: x + 0.3, y: y + 1.62, w: w - 0.6, h: 0, line: { color: C.accent6, width: 1 } });
    s.addText(bullets(q.tasks, C), { isTextBox: true, x: x + 0.3, y: y + 1.8, w: w - 0.5, h: h - 1.95, valign: 'top', margin: 0 });
    if (i < 3) s.addText('›', { isTextBox: true, x: x + w, y, w: gap, h, fontSize: 24, color: C.accent4, align: 'center', valign: 'middle', margin: 0 });
  });
}

async function deck1(out) {
  const d = makeDeck(); const { C } = d; const EB = '2027 신규 사업계획서 · 첫 2주 완성팩 확장'; const T = 9;
  cover(d, '2027 신규 사업계획서', '첫 2주 완성팩 확장', '예비 교사부터 발령 후 첫 1년까지');
  tocSlide(d, EB, T, [
    ['요약', '무엇을 · 왜 · 언제 · 로드맵 연계 · 성과', 3],
    ['추진 배경', 'MOU와 사이트 연계 부재, 신규 교사 과제 부재, 경쟁사 선점', 4],
    ['서비스 구성', '예비 교사 회원 › 첫 2주 완성팩 › 첫 1년 로드맵', 5],
    ['화면 예시', '발령 1년 차 교사의 내 홈', 6],
    ['DX · 데이터 활용', '가입부터 발령 1년 차까지 이용 데이터 연결', 7],
    ['추진 일정 · 분기별 목표', '3년 로드맵 단계에 맞춘 2027년 일정', 8],
    ['추진 인력 · 성과 지표', '인력, 필요한 지원, 결과 지표, 위험 대응', 9],
  ]);

  let s = contentSlide(d, EB, '요약', "AI 작업공간(v3) 기획안의 '첫 2주 완성팩'을 예비 교사부터 발령 1년 차까지 연결하는 서비스로 확장한다.", 2, T);
  summarySlide(d, s, [
    ['무엇을', '교대생 대상 예비 교사 회원 신설, 발령 후 첫 2주 완성팩·첫 1년 로드맵과 연계'],
    ['왜', '교대 MOU가 사이트 회원 서비스로 연계되지 않음. 경쟁사는 예비교사 회원 유형 운영 중'],
    ['언제', '2027년 9월 예비 교사 회원 MVP 오픈, 2028년 1월 첫 2주 완성팩 2차 오픈(2~3월 발령 교사 이용)'],
    ['로드맵 연계', '3년 로드맵 단계(MVP 2회 검증 → 베타)대로 추진. 10대 과제 7-3·9-1 기여'],
    ['기대 효과', '예비 교사 시기부터 YBM 교과서 자료를 활용한 교사를 발령 후 Y클라우드 정회원으로 확보'],
    ['성과', '2027년 예비 교사 회원 1,200명, 자료 이용 회원 비율 50%. 정회원 전환율은 2028년부터 측정', true],
  ]);

  s = contentSlide(d, EB, '추진 배경', '교대 MOU가 사이트 회원 서비스로 연계되지 않은 사이, 경쟁사는 이미 예비 교사를 회원으로 받고 있다.', 3, T);
  const cw = (CW - 0.6) / 3;
  card(s, C, { x: M, y: 2.25, w: cw, h: 3.0, n: 1, hi: true, title: 'MOU와 사이트 연계 부재',
    lines: ['전국 교대와 MOU 체결', '예비 교사 대상 사이트 서비스 없음'] });
  card(s, C, { x: M + cw + 0.3, y: 2.25, w: cw, h: 3.0, n: 2, title: '신규 교사 과제 부재',
    lines: ['v3 목업에는 완성팩 진입점만 존재', '로드맵에 신규 교사 과제 없음', '대상, 구성, 2주 이후 흐름 미정'] });
  card(s, C, { x: M + 2 * (cw + 0.3), y: 2.25, w: cw, h: 3.0, n: 3, title: '경쟁사 선점',
    lines: ['비바샘: 예비교사 회원 유형 운영', '비상교육: 교대 MOU 없음', '2026년 12월 확인'] });
  s.addShape('roundRect', { x: M, y: 5.5, w: CW, h: 0.95, rectRadius: 0.08, fill: { color: C.background1 }, line: { color: C.accent6, width: 1 }, objectName: 'stat' });
  s.addText([{ text: '2,821', options: { fontSize: 32, bold: true, color: C.text2 } }, { text: ' 명', options: { fontSize: 18, bold: true, color: C.text2 } }],
    { isTextBox: true, x: M + 0.3, y: 5.5, w: 2.3, h: 0.95, valign: 'middle', margin: 0 });
  s.addText([{ text: '2027학년도 공립 초등교사 선발 예정 인원', options: { fontSize: 15, bold: true, color: C.text1, breakLine: true, paraSpaceAfter: 2 } },
             { text: '교육부 사전 예고 집계(2026.8)', options: { fontSize: 12, color: C.accent4 } }],
    { isTextBox: true, x: M + 2.7, y: 5.5, w: CW - 3.0, h: 0.95, valign: 'middle', margin: 0 });

  s = contentSlide(d, EB, '서비스 구성', '교대 재학부터 발령 1년 차까지 하나의 흐름으로 연결하며, 중심은 첫 2주 완성팩이다.', 4, T);
  const cols = [
    { w: 3.45, tag: '신규 제안', title: '① 예비 교사 회원', who: '교대 재학생, 임용 준비생',
      lines: ['학생 인증 기반 준회원', 'YBM 교과서 기반 수업 지도안', '임용 수업 실연·교생 실습 자료', 'MOU 교대 우선 안내'] },
    { w: 4.3, tag: 'AI 작업공간(v3)에 포함', title: '② 첫 2주 완성팩', who: '발령·전입 교사', hi: true,
      lines: ['담당 교과서 첫 단원 차시 요약', '진단평가 초안과 단원 자료 일괄 제공', '자료 정보 DB로 교과서별 자동 구성', '예비 교사 시기 저장 자료 승계'] },
    { w: 3.45, tag: '신규 제안', title: '③ 첫 1년 로드맵', who: '발령 1년 차 교사',
      lines: ['완성팩 이후 학기 말까지 안내', '시기별 할 일과 관련 자료 안내', '1학기 말 평가·기록 자료 안내', '기존 자료를 재구성해 제공'] },
  ];
  let x = M; const y = 2.2, h = 3.55, aw = (CW - cols.reduce((a, c) => a + c.w, 0)) / 2;
  cols.forEach((c, i) => {
    s.addShape('roundRect', { x, y, w: c.w, h, rectRadius: 0.08, fill: { color: c.hi ? C.accent5 : C.background2 },
      line: c.hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'step' + (i + 1) });
    s.addText([
      { text: c.tag, options: { fontSize: 12, bold: true, color: C.accent1, breakLine: true, paraSpaceAfter: 4 } },
      { text: c.title, options: { fontSize: 20, bold: true, color: c.hi ? C.accent1 : C.text2, breakLine: true, paraSpaceAfter: 2 } },
      { text: c.who, options: { fontSize: 13, color: C.accent4 } },
    ], { isTextBox: true, x: x + 0.3, y: y + 0.25, w: c.w - 0.6, h: 1.1, valign: 'top', margin: 0 });
    s.addText(bullets(c.lines, C), { isTextBox: true, x: x + 0.3, y: y + 1.45, w: c.w - 0.6, h: h - 1.6, valign: 'top', margin: 0 });
    x += c.w;
    if (i < 2) { s.addText('›', { isTextBox: true, x, y: y + h / 2 - 0.4, w: aw, h: 0.8, fontSize: 36, color: C.accent4, align: 'center', valign: 'middle', margin: 0 }); x += aw; }
  });
  s.addText([
    { text: '로드맵과의 관계   ', options: { bold: true, color: C.text2 } },
    { text: '완성팩 화면은 AI 작업공간(v3), 자료는 교과서 자료 정보 DB(2027년 4분기 사이트 반영) 활용', options: { color: C.text1, breakLine: true, paraSpaceAfter: 6 } },
    { text: '범위   ', options: { bold: true, color: C.text2 } },
    { text: '신규 범위는 예비 교사 회원과 첫 1년 로드맵. 2027년 초등 우선, 중등(사범대)은 2028년 검토', options: { color: C.text1 } },
  ], { isTextBox: true, x: M, y: 5.9, w: CW, h: 0.8, fontSize: 14, margin: 0, valign: 'top' });

  s = contentSlide(d, EB, '화면 예시', '발령 1년 차 교사는 내 홈에서 완성팩과 1년 로드맵을 함께 확인한다.', 5, T);
  screenSlide(d, s, 'screen_first2weeks.png', 3200 / 1430, [
    ['저장 자료 승계', '예비 교사 시기 저장 자료를 정회원 계정으로 이전'],
    ['첫 2주 완성팩', '담당 교과서 기준 자료 4종 제공, 이용 진행률 표시'],
    ['첫 1년 로드맵', '현재 시기 강조, 다음 달 할 일과 자료 사전 안내'],
  ]);

  s = contentSlide(d, EB, 'DX · 데이터 활용', '교대 MOU를 사이트 회원 서비스와 연계하고, 가입부터 발령 1년 차까지 이용 데이터를 연결해 분석한다.', 6, T);
  flowRow(d, s, 2.15, 1.6, [
    { tag: '예비 교사', title: '가입 · 저장', body: '가입 교대와 학년, 저장 자료' },
    { tag: '정회원 전환', title: '발령', body: '전환 시점, 발령 학교급과 담당 교과' },
    { tag: '발령 1년 차', title: '이용', body: '완성팩과 로드맵 이용 기록', hi: true },
  ]);
  tileRow(d, s, 4.05, 1.55, '데이터 활용', [
    ['완성팩 구성 개선', '이용 상위 자료 기준 차년도 구성'],
    ['로드맵 시기 조정', '이용 집중 시기에 맞춰 안내 시점 조정'],
    ['MOU 성과 확인', '교대별 가입·전환 현황을 MOU 담당 부서와 공유'],
    ['신규 교사 이해', '1년 차 교사의 시기별 이용 패턴 분석'],
  ]);
  s.addText('개인정보 수집·이용 동의 범위 안에서 활용', { isTextBox: true, x: M, y: 6.15, w: CW, h: 0.28, fontSize: 12, color: d.C.accent4, margin: 0 });

  s = contentSlide(d, EB, '추진 일정 · 분기별 목표 (2027)', '3년 로드맵 단계에 맞춰 9월 MVP를 오픈하고, 2028년 1월 2차 오픈으로 발령 교사를 맞는다.', 7, T);
  goalTimeline(d, s, [
    { goal: '사전 협의', tasks: ['2~3월 안정 운영 우선', 'MOU 교대 연계 협의', '회원 정책·법무 검토'] },
    { goal: '기획 · 프로토', tasks: ['서비스 기획(4~5월)', '프로토(6월), 내부 보고', '인증 방식 결정', '신규 교사 확인 방법'] },
    { goal: 'MVP 오픈 (9월)', tasks: ['MVP 개발(7~8월)', '가입·자료 저장만 오픈', 'MOU 교대 가입 안내'] },
    { goal: '1차 검증 · 고도화', tasks: ['1차 검증(~10월)', '고도화·수정(11~12월)', '완성팩 구성(DB 연계)', '정회원 전환 절차'] },
  ]);
  s.addShape('roundRect', { x: M, y: 6.05, w: CW, h: 0.55, rectRadius: 0.08, fill: { color: C.accent5 }, line: { color: C.accent1, width: 1 }, objectName: 'next2028' });
  s.addText([
    { text: '2028년   ', options: { bold: true, color: C.accent1 } },
    { text: '1월 2차 오픈(첫 2주 완성팩), 2~3월 발령 교사 이용 검증  ›  6월 베타(v1) 오픈(첫 1년 로드맵 포함)', options: { color: C.text1 } },
  ], { isTextBox: true, x: M + 0.25, y: 6.05, w: CW - 0.5, h: 0.55, fontSize: 14, valign: 'middle', margin: 0 });

  s = contentSlide(d, EB, '추진 인력 · 성과 지표', '파트 4명이 추진하며, 완성팩 화면은 AI 작업공간(v3) 기획 안에서 함께 진행한다.', 8, T);
  peopleSlide(d, s, [
    ['파트장', '서비스 기획, 화면 설계, 부서 협의'],
    ['파트원 3명', '예비 교사 회원 운영, MOU 교대 안내, 자료 선정'],
    ['예산', '별도 예산 없음. 준회원 개발은 개발사 유지보수 범위에서 협의, 넘으면 별도 요청'],
  ], [
    ['MOU 담당 부서', '교대별 안내 창구, 교내 홍보'],
    ['회원 정책 담당', '준회원 신설, 인증 방식'],
    ['편집국', '완성팩 자료 구성, 교과서별 자료 선정 검토'],
    ['개발', '준회원 가입·전환, 완성팩·로드맵 화면'],
  ], [
    { num: '1,200', unit: '명', label: '예비 교사 회원 가입 수', hi: true },
    { num: '50', unit: '%', label: '자료 1회 이상 이용 회원 비율' },
    { num: '12', unit: '개교', label: '가입 안내를 진행한 MOU 교대 수' },
  ], '2028년부터: 정회원 전환율 60%(발령 확인 회원 기준), 발령 1년 차 월 이용률 50%', [
    ['교대생 개인정보 수집(준회원 신설)', '회원 정책·법무 검토 결과에 따라 범위 조정'],
    ['9월 AI 작업공간 MVP와 오픈 시기 중복', 'MVP는 가입·자료 저장만, 완성팩 화면은 AI 작업공간에 포함'],
  ], '전국 교육대학교 12개교 × 교대당 가입 100명');

  await d.pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
}

async function deck2(out) {
  const d = makeDeck(); const { C } = d; const EB = '기획안 ② 사이트 운영 AX 전환'; const T = 9;
  cover(d, '2027 기획안 ②', '사이트 운영 AX 전환', '기록이 쌓이는 운영에서 자동화까지');

  let s = contentSlide(d, EB, '요약', '기억에 기대던 사이트 운영을 기록과 데이터로 바꾸고, AI로 반복 업무를 자동화한다.', 2, T);
  summarySlide(d, s, [
    ['무엇을', '업데이트 로그와 안내 누락 관리 · 업무 요청 일원화 · 월간 운영 리뷰 · 사이트 변경 자동 감지'],
    ['왜', '업데이트 안내가 빠지고, 무엇을 자동화할지 판단할 기록이 없음'],
    ['언제', '상반기 기록 체계 · 하반기 AI 분석과 자동화 시범'],
    ['누가', '스쿨서비스 파트 4명, 매주 2시간 자동화 시간 · 타 부서와 개발사 협조'],
    ['성과', '안내 누락 건수 1분기 기준선 대비 ○○% 감소 · 자동화로 바꾼 반복 업무 ○○건', true],
  ]);

  s = contentSlide(d, EB, '추진 배경', '기억에 기대는 운영이라 업데이트 안내가 빠지고, 자동화할 근거도 쌓이지 않는다.', 3, T);
  const cw = (CW - 0.3) / 2, ch = 2.0;
  const items = [
    { title: '자동화가 일에 밀림', lines: ['사이트 운영을 AI로 자동화할 수 있지만 당장의 일에 밀려 진행되지 않음'] },
    { title: '업데이트 안내 누락', hi: true, lines: ['개별 페이지별 업데이트 안내 부족', '교사는 바뀐 자료를 모르고 쓰거나 따로 문의함', '타 부서도 업데이트 내역을 알기 어려움'] },
    { title: '기존 도구의 빈자리', lines: ['안내 자동추천 엑셀과 AI Assistant는 안내 방법만 다룸', '누가 알아채고 발행을 챙기는지는 비어 있음'] },
    { title: '자동화 근거 없음', lines: ['얼마나 자주, 몇 주째, 누가 반복하는지 이력이 없음'] },
  ];
  items.forEach((it, i) => {
    const x = M + (i % 2) * (cw + 0.3), y = 2.2 + Math.floor(i / 2) * (ch + 0.3);
    s.addShape('roundRect', { x, y, w: cw, h: ch, rectRadius: 0.08, fill: { color: it.hi ? C.accent5 : C.background2 },
      line: it.hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'issue' + (i + 1) });
    numCircle(s, C, x + 0.3, y + 0.3, i + 1, !it.hi);
    s.addText(it.title, { isTextBox: true, x: x + 0.9, y: y + 0.28, w: cw - 1.2, h: 0.46, fontSize: 19, bold: true, color: it.hi ? C.accent1 : C.text2, margin: 0, valign: 'middle' });
    s.addText(bullets(it.lines, C), { isTextBox: true, x: x + 0.9, y: y + 0.9, w: cw - 1.2, h: ch - 1.05, valign: 'top', margin: 0 });
  });

  s = contentSlide(d, EB, '추진 과제', '업데이트 안내 누락을 첫 과제로 풀고, 쌓인 기록으로 자동화 후보를 찾는다.', 4, T);
  s.addShape('roundRect', { x: M, y: 2.05, w: CW, h: 0.5, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: 'none' } });
  s.addText([
    { text: '지금까지 한 일 (2026.11)   ', options: { bold: true, color: C.text2 } },
    { text: '파트 페이지 배포(11/10), 파트원 기록이 시트에 쌓이기 시작 · 기록 원칙 확정(덮어쓰지 않고 쌓기)', options: { color: C.text1 } },
  ], { isTextBox: true, x: M + 0.25, y: 2.05, w: CW - 0.5, h: 0.5, fontSize: 14, valign: 'middle', margin: 0 });
  const tasks = [
    ['00', '매주 자동화 시간 고정', '주 1회 2시간 · 다른 과제의 전제'],
    ['01', '관리할 페이지 목록', '페이지 20~30개의 담당·URL · 등급별 안내 범위와 발행 점검 담당'],
    ['02', '업데이트 로그 · 안내 누락 표시', "'페이지 대장'·'업데이트 로그' 탭 추가 · 누락 자동 표시, 안내 문구는 AI가 초안"],
    ['03', '타 부서 공유 화면', '로그의 공개 칸만 보기 전용 파일로 자동 공개'],
    ['04', '업무 요청 페이지', '타 부서 요청을 한곳에서 받기 · 기존 테스트 버전(Ops Desk) 이어 가기'],
    ['05', '핵심 지표 · 월간 운영 리뷰', '쌓인 기록을 AI로 분석해 반복 업무와 자동화 후보 정리'],
    ['06', '사이트 변경 자동 감지', "변경을 알아채 로그에 '미확인' 자동 생성 · 로그인 없는 페이지부터"],
  ];
  const ry = 2.75, rh = 0.5;
  s.addShape('roundRect', { x: M, y: ry + rh - 0.02, w: CW, h: rh * 2 + 0.04, rectRadius: 0.06, fill: { color: C.accent5 }, line: { color: C.accent1, width: 1 }, objectName: 'firstTask' });
  tasks.forEach((t, i) => {
    const y = ry + i * rh, hi = i === 1 || i === 2;
    if (!hi && i > 0 && i !== 3) s.addShape('line', { x: M, y, w: CW, h: 0, line: { color: C.accent6, width: 0.75 } });
    s.addText(t[0], { isTextBox: true, x: M + 0.2, y, w: 0.6, h: rh, fontSize: 15, bold: true, color: hi ? C.accent1 : C.accent4, valign: 'middle', margin: 0 });
    s.addText(t[1], { isTextBox: true, x: M + 0.85, y, w: 3.7, h: rh, fontSize: 15, bold: true, color: hi ? C.accent1 : C.text2, valign: 'middle', margin: 0 });
    s.addText(t[2], { isTextBox: true, x: M + 4.6, y, w: CW - 4.8, h: rh, fontSize: 14, color: C.text1, valign: 'middle', margin: 0 });
  });
  s.addText([
    { text: '뒤로 미룬 과제   ', options: { bold: true, color: C.accent4 } },
    { text: '자료 오류 대응 절차 · 만료 일정·장애 대응 정리 · 학사일정 맞춤 이벤트 자동 기획 · 업무 분담 점검', options: { color: C.accent4 } },
  ], { isTextBox: true, x: M, y: 6.4, w: CW, h: 0.35, fontSize: 12, margin: 0, valign: 'middle' });


  s = contentSlide(d, EB, '화면 예시', '업데이트 로그에서 안내 누락과 자동 감지된 변경을 바로 찾아 처리한다.', 5, T);
  screenSlide(d, s, 'screen_updatelog.png', 3200 / 1360, [
    ['한눈에 보는 현황', '안내 누락과 확인 전 변경 건수를 맨 위에 표시'],
    ['안내 누락 바로 처리', '누락된 줄은 색으로 구분, AI 안내 문구 작성으로 연결'],
    ['자동 감지', "감지된 변경은 '확인 전'으로 쌓이고 AI가 등급을 1차 판단"],
  ], '파트 페이지 예시 화면 · 데이터는 구글 시트에 쌓임 · 내용과 숫자는 예시');

  s = contentSlide(d, EB, 'DX · 데이터 활용', '기억에 기대던 운영을 기록과 데이터로 바꾸고, 데이터로 자동화할 업무를 고른다.', 6, T);
  flowRow(d, s, 2.15, 1.6, [
    { tag: '지금', title: '기억', body: '담당자 기억에 기대 안내가 빠짐' },
    { tag: '1~2분기', title: '기록', body: '업무·업데이트·요청을 시트에 쌓음' },
    { tag: '3분기', title: '데이터', body: '반복 빈도와 누락 건수를 월간 리뷰로 봄', hi: true },
    { tag: '4분기~', title: '자동화', body: '반복 업무와 변경 감지 AI 자동화' },
  ]);
  tileRow(d, s, 4.0, 1.95, '쌓는 데이터와 AI 활용', [
    ['업무 기록', '업무별 반복 주기와 담당', '반복 업무를 찾아 자동화 후보 제안'],
    ['업데이트 로그', '페이지별 변경 내용, 등급, 안내 여부', '안내 문구 초안 작성'],
    ['업무 요청 기록', '부서별 요청 내용과 처리 현황', '요청 분류·담당 배정'],
    ['변경 감지 기록', '자동 감지된 변경과 확인 결과', '변경 등급 1차 판단'],
  ]);
  s = contentSlide(d, EB, '추진 일정 (2027)', '상반기에 기록 체계를 만들고, 하반기에 쌓인 기록으로 자동화를 시작한다.', 7, T);
  timeline(s, C, 2.15, [
    { q: '1분기', items: ['매주 자동화 시간 운영', '관리할 페이지 목록', '업데이트 로그·안내 누락 표시'] },
    { q: '2분기', items: ['타 부서 공유 화면', '업무 요청 페이지', '개발사에 변경 이력 전송 요청'] },
    { q: '3분기', items: ['월간 운영 리뷰 시작', '반복 업무 AI 분석', '공개 페이지 자동 감지 시범'] },
    { q: '4분기', items: ['개발사 연동 범위 확정', '자동화 후보 중 시범 업무 적용'] },
  ]);
  s.addText('사이트 변경 자동 감지 순서', { isTextBox: true, x: M, y: 5.0, w: CW, h: 0.35, fontSize: 14, bold: true, color: C.text2, margin: 0 });
  const steps = ['로그인 없이 보이는 페이지부터 Apps Script로 비교', '로그인 뒤 페이지는 개발사에 변경 이력 전송 요청', '1·2로 안 되는 중요 페이지만 AI로 브라우저 순회'];
  const sw = (CW - 2 * 0.5) / 3;
  steps.forEach((t, i) => {
    const x = M + i * (sw + 0.5);
    s.addShape('roundRect', { x, y: 5.45, w: sw, h: 0.8, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: 'none' }, objectName: 'detect' + (i + 1) });
    s.addText([{ text: `${i + 1}  `, options: { bold: true, color: C.accent1 } }, { text: t, options: { color: C.text1 } }],
      { isTextBox: true, x: x + 0.2, y: 5.45, w: sw - 0.4, h: 0.8, fontSize: 14, valign: 'middle', margin: 0 });
    if (i < 2) s.addText('›', { isTextBox: true, x: x + sw, y: 5.45, w: 0.5, h: 0.8, fontSize: 28, color: C.accent4, align: 'center', valign: 'middle', margin: 0 });
  });

  s = contentSlide(d, EB, '추진 인력 · 성과 지표', '업데이트 안내 누락을 줄이고, 반복 업무를 자동화로 바꾼다.', 8, T);
  peopleSlide(d, s, [
    ['파트장', '과제 설계, 자동화 도구 제작, 월간 운영 리뷰'],
    ['파트원 3명', '업무 기록·업데이트 로그 작성, 자동화 시간 참여'],
    ['예산', '○○'],
  ], [
    ['타 부서', '공유 화면 이용, 업무 요청 페이지로 창구 통일'],
    ['개발사', '변경 이력 전송(API) 검토'],
  ], [
    { num: '○○', unit: '% 감소', label: '안내 누락 건수(1분기 기준선 대비)', hi: true },
    { num: '○○', unit: '%', label: '관리 페이지 중 업데이트 로그 기록률' },
    { num: '○○', unit: '건', label: '자동화로 바꾼 반복 업무 수' },
  ], null, [
    ['로그인 뒤 페이지는 Apps Script로 감지가 어려움', '로그인 없는 페이지로 시범, 개발사 요청을 2분기로 앞당김'],
    ['기록을 시작하면 숨은 누락이 드러나 처음엔 건수가 늘어남', '1분기 측정값을 기준선으로 삼음'],
  ]);

  s = contentSlide(d, EB, '2027 분기별 약속', '분기마다 내놓을 결과물을 정해 두고, 한 해를 스스로 점검한다.', 9, T);
  promiseSlide(d, s, [
    ['페이지 대장 · 업데이트 로그 운영', '관리 페이지 20~30개 등록, 안내 누락 기준선 측정'],
    ['업무 요청 페이지 오픈', '타 부서 요청을 페이지로 받기 시작'],
    ['첫 월간 운영 리뷰', '반복 업무 AI 분석 결과와 자동화 후보 목록'],
    ['자동화 시범 업무 1건 적용', '적용 전후 처리 시간 비교'],
  ]);

  await d.pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
}

function workCards(d, s, works) {
  const C = d.C, w = (CW - 0.3) / 2, h = 2.05;
  works.forEach((k, i) => {
    const x = M + (i % 2) * (w + 0.3), y = 2.1 + Math.floor(i / 2) * (h + 0.25);
    s.addShape('roundRect', { x, y, w, h, rectRadius: 0.08, fill: { color: k.hi ? C.accent5 : C.background2 },
      line: k.hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'work' + (i + 1) });
    numCircle(s, C, x + 0.3, y + 0.25, i + 1, !k.hi);
    s.addText(k.title, { isTextBox: true, x: x + 0.85, y: y + 0.22, w: w - 1.1, h: 0.48, fontSize: 18, bold: true, color: k.hi ? C.accent1 : C.text2, valign: 'middle', margin: 0 });
    s.addText([{ text: '목표  ', options: { fontSize: 13, bold: true, color: C.accent1 } }, { text: k.goal, options: { fontSize: 14, bold: true, color: C.text1 } }],
      { isTextBox: true, x: x + 0.85, y: y + 0.72, w: w - 1.1, h: 0.34, valign: 'middle', margin: 0 });
    s.addText(bullets(k.how, C), { isTextBox: true, x: x + 0.85, y: y + 1.1, w: w - 1.1, h: h - 1.15, valign: 'top', margin: 0 });
  });
}
function workGroups(d, s, groups) {
  const C = d.C, gap = 0.3, w = (CW - gap * 2) / 3, h = 1.95;
  groups.forEach((g, gi) => {
    const gy = 2.0 + gi * (h + 0.5);
    s.addText(g.label, { isTextBox: true, x: M, y: gy, w: CW, h: 0.32, fontSize: 14, bold: true, color: C.accent4, margin: 0 });
    g.items.forEach((k, i) => {
      const x = M + i * (w + gap), y = gy + 0.38, n = gi * 3 + i + 1;
      s.addShape('roundRect', { x, y, w, h, rectRadius: 0.08, fill: { color: k.hi ? C.accent5 : C.background2 },
        line: k.hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'work' + n });
      numCircle(s, C, x + 0.25, y + 0.22, n, !k.hi);
      const head = [{ text: k.title, options: { fontSize: 17, bold: true, color: k.hi ? C.accent1 : C.text2 } }];
      if (k.task) head.push({ text: '  ' + k.task, options: { fontSize: 12, bold: true, color: C.accent2 } });
      s.addText(head, { isTextBox: true, x: x + 0.78, y: y + 0.18, w: w - 0.95, h: 0.48, valign: 'middle', margin: 0 });
      s.addText([{ text: '목표  ', options: { fontSize: 12, bold: true, color: C.accent1 } }, { text: k.goal, options: { fontSize: 13, bold: true, color: C.text1 } }],
        { isTextBox: true, x: x + 0.25, y: y + 0.74, w: w - 0.45, h: 0.32, valign: 'middle', margin: 0 });
      s.addText(bullets(k.how, C, 13), { isTextBox: true, x: x + 0.25, y: y + 1.12, w: w - 0.4, h: h - 1.2, valign: 'top', margin: 0 });
    });
  });
}
function scheduleGrid(d, s, rows) {
  const C = d.C, lw = 2.5, qw = (CW - lw) / 4, y0 = 2.05, hh = 0.42, rh = 0.8;
  ['1분기', '2분기', '3분기', '4분기'].forEach((q, i) => {
    s.addText(q, { isTextBox: true, x: M + lw + i * qw + 0.15, y: y0, w: qw - 0.3, h: hh, fontSize: 15, bold: true, color: C.text2, valign: 'middle', margin: 0 });
  });
  rows.forEach((r, j) => {
    const y = y0 + hh + 0.08 + j * rh, hi = !!r.hi;
    s.addShape('roundRect', { x: M, y: y + 0.04, w: CW, h: rh - 0.1, rectRadius: 0.06, fill: { color: hi ? C.accent5 : (j % 2 ? C.background1 : C.background2) },
      line: hi ? { color: C.accent1, width: 1 } : { type: 'none' }, objectName: 'row' + (j + 1) });
    s.addText(r.name, { isTextBox: true, x: M + 0.2, y: y + 0.04, w: lw - 0.3, h: rh - 0.1, fontSize: 15, bold: true, color: hi ? C.accent1 : C.text2, valign: 'middle', margin: 0 });
    r.q.forEach((t, i) => {
      s.addText(t, { isTextBox: true, x: M + lw + i * qw + 0.15, y: y + 0.04, w: qw - 0.3, h: rh - 0.1, fontSize: 13, color: C.text1, valign: 'middle', margin: 0 });
    });
  });
}

function pillarSlide(d, s, ps, foot) {
  const C = d.C, gap = 0.3, w = (CW - gap * 2) / 3, y = 2.1, h = 3.85;
  ps.forEach((p, i) => {
    const x = M + i * (w + gap);
    s.addShape('roundRect', { x, y, w, h, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: 'none' }, objectName: 'pillar' + (i + 1) });
    numCircle(s, C, x + 0.3, y + 0.28, i + 1, false);
    s.addText(p.title, { isTextBox: true, x: x + 0.85, y: y + 0.24, w: w - 1.05, h: 0.5, fontSize: 19, bold: true, color: C.accent1, valign: 'middle', margin: 0 });
    s.addText(p.what, { isTextBox: true, x: x + 0.3, y: y + 0.85, w: w - 0.6, h: 0.6, fontSize: 14, bold: true, color: C.text2, valign: 'top', margin: 0 });
    [['AI', p.ai], ['파트장', p.lead]].forEach(([k, v], j) => {
      const yy = y + 1.6 + j * 1.1;
      s.addShape('line', { x: x + 0.3, y: yy, w: w - 0.6, h: 0, line: { color: C.accent6, width: 1 } });
      s.addText(k, { isTextBox: true, x: x + 0.3, y: yy + 0.1, w: w - 0.6, h: 0.3, fontSize: 12, bold: true, color: j ? C.text2 : C.accent2, margin: 0 });
      s.addText(v, { isTextBox: true, x: x + 0.3, y: yy + 0.4, w: w - 0.6, h: 0.62, fontSize: 14, color: C.text1, valign: 'top', margin: 0 });
    });
  });
  s.addShape('roundRect', { x: M, y: 6.12, w: CW, h: 0.55, rectRadius: 0.08, fill: { color: C.accent5 }, line: { color: C.accent1, width: 1 }, objectName: 'foot' });
  s.addText(foot, { isTextBox: true, x: M + 0.25, y: 6.12, w: CW - 0.5, h: 0.55, fontSize: 15, bold: true, color: C.accent1, valign: 'middle', margin: 0 });
}
function groupedTasks(d, s, groups) {
  const C = d.C, y0 = 2.7, rh = 0.44, gw = 2.0, nw = 3.0;
  let r = 0;
  groups.forEach((g, gi) => {
    const gy = y0 + r * rh, gh = g.rows.length * rh;
    s.addShape('rect', { x: M, y: gy + 0.03, w: gw - 0.1, h: gh - 0.06, fill: { color: gi === 0 ? C.accent5 : C.background2 }, line: { type: 'none' }, objectName: 'grp' + (gi + 1) });
    s.addText(g.label, { isTextBox: true, x: M + 0.15, y: gy, w: gw - 0.3, h: gh, fontSize: 15, bold: true, color: gi === 0 ? C.accent1 : C.text2, valign: 'middle', margin: 0 });
    g.rows.forEach((t, k) => {
      const y = y0 + (r + k) * rh;
      if (k > 0) s.addShape('line', { x: M + gw, y, w: CW - gw, h: 0, line: { color: C.accent6, width: 0.75 } });
      s.addText(t[0], { isTextBox: true, x: M + gw + 0.1, y, w: nw, h: rh, fontSize: 14, bold: true, color: C.text2, valign: 'middle', margin: 0 });
      s.addText(t[1], { isTextBox: true, x: M + gw + nw + 0.2, y, w: CW - gw - nw - 0.3, h: rh, fontSize: 13, color: C.text1, valign: 'middle', margin: 0 });
    });
    r += g.rows.length;
  });
}

function conclusionSlide(d, s, rows, big) {
  const C = d.C, lw = 7.95, cl = 1.75, cb = 2.45, ca = 0.45, y0 = 2.05, hh = 0.38, rh = 0.9;
  [['현재', M + cl], ['2027년 말', M + cl + cb + ca]].forEach(([t, x], i) =>
    s.addText(t, { isTextBox: true, x: x + 0.15, y: y0, w: 2.5, h: hh, fontSize: 14, bold: true, color: i ? C.accent1 : C.accent4, valign: 'middle', margin: 0 }));
  rows.forEach((r, j) => {
    const y = y0 + hh + 0.07 + j * rh;
    s.addShape('roundRect', { x: M, y: y + 0.04, w: lw, h: rh - 0.12, rectRadius: 0.06, fill: { color: C.background2 }, line: { type: 'none' }, objectName: 'cmp' + (j + 1) });
    s.addShape('rect', { x: M + cl + cb + ca, y: y + 0.04, w: lw - cl - cb - ca, h: rh - 0.12, fill: { color: C.accent5 }, line: { type: 'none' } });
    s.addText(r[0], { isTextBox: true, x: M + 0.2, y: y + 0.04, w: cl - 0.25, h: rh - 0.12, fontSize: 15, bold: true, color: C.text2, valign: 'middle', margin: 0 });
    s.addText(r[1], { isTextBox: true, x: M + cl + 0.15, y: y + 0.04, w: cb - 0.2, h: rh - 0.12, fontSize: 13, color: C.accent4, valign: 'middle', margin: 0 });
    s.addText('›', { isTextBox: true, x: M + cl + cb, y: y + 0.04, w: ca, h: rh - 0.12, fontSize: 22, color: C.accent4, align: 'center', valign: 'middle', margin: 0 });
    s.addText(r[2], { isTextBox: true, x: M + cl + cb + ca + 0.15, y: y + 0.04, w: lw - cl - cb - ca - 0.25, h: rh - 0.12, fontSize: 14, bold: true, color: C.accent1, valign: 'middle', margin: 0 });
  });
  const bx = M + lw + 0.3, bw = CW - lw - 0.3, by = y0, bh = hh + 0.07 + rows.length * rh - 0.08;
  s.addShape('roundRect', { x: bx, y: by, w: bw, h: bh, rectRadius: 0.08, fill: { color: C.accent1 }, line: { type: 'none' }, objectName: 'bigResult' });
  s.addText([{ text: big.num, options: { fontSize: 54, bold: true, color: C.background1 } }, { text: ' ' + big.unit, options: { fontSize: 20, bold: true, color: C.background1 } }],
    { isTextBox: true, x: bx + 0.35, y: by + 0.35, w: bw - 0.7, h: 1.0, valign: 'middle', margin: 0 });
  s.addText(big.label, { isTextBox: true, x: bx + 0.35, y: by + 1.35, w: bw - 0.7, h: 0.4, fontSize: 16, bold: true, color: C.background1, margin: 0 });
  s.addShape('line', { x: bx + 0.35, y: by + 1.95, w: bw - 0.7, h: 0, line: { color: C.accent5, width: 1 } });
  s.addText(big.use, { isTextBox: true, x: bx + 0.35, y: by + 2.1, w: bw - 0.7, h: 0.8, fontSize: 15, color: C.background1, valign: 'top', margin: 0 });
  s.addText(big.assume, { isTextBox: true, x: M, y: by + bh + 0.15, w: CW, h: 0.28, fontSize: 12, color: C.accent4, margin: 0 });
}

async function deck3(out) {
  const d = makeDeck(); const { C } = d; const EB = '2027 개인 업무계획'; const T = 13;
  cover(d, '2027 개인 업무계획', 'AI로 일하는 스쿨서비스 파트', '파트장 업무 계획과 효율화 개선');
  let s;
  tocSlide(d, EB, T, [
    ['요약', '파트장 역할 · 출발점 · 방향 · 실무 · 성과', 3],
    ['파트 현황과 문제', '업무 가시성, 담당자 의존, 반복 업무, 자동화 후순위화', 4],
    ['AI로 이끄는 파트', '① 2주 업무 기록 ② 운영 방향 ③ 추진 과제 ④ 화면 예시 ⑤ DX', 5],
    ['파트 실무와 분담', '로드맵 과제 3개와 운영 업무', 10],
    ['분기별 일정', 'AI 파트 운영과 실무의 2027년 분기별 일정', 11],
    ['추진 인력 · 성과 지표', '인력, 필요한 지원, 결과 지표, 위험 대응', 12],
    ['결론 · 효율화 효과', '현재와 2027년 말 비교, 월 48시간 확보', 13],
  ]);

  s = contentSlide(d, EB, '요약', '파트장으로서 AI로 일하는 파트를 만들어, 개편과 사이트 운영을 4명이 함께 감당하게 한다.', 2, T);
  summarySlide(d, s, [
    ['파트장 역할', '파트가 개편과 사이트 운영을 함께 감당하도록, AI로 일하는 방식을 설계하고 이끈다'],
    ['출발점', '2주 업무 전수 기록(12월)으로 숨은 반복 업무를 찾아 자동화·AI 적용 대상 선정, 4분기 재측정'],
    ['방향', '업무를 보이게(기록·AI 요약), 사람에게서 풀어내게(매뉴얼·AI 초안), 반복을 줄이게(파트원별 자동화)'],
    ['실무', '로드맵 과제(AI 작업공간, 운영 점검, VOC)와 운영 업무. AI 작업공간은 파트장이 직접 기획'],
    ['운영 원칙', 'AX 전용 시간 주 1회 2시간 고정. 기반 작업은 1월, 2~3월은 사이트 안정 운영 우선'],
    ['성과', '반복 업무 시간 50% 감소(월 48시간 확보), 안내 누락 50% 감소, 파트원 자동화 과제 3건', true],
  ]);

  s = contentSlide(d, EB, '파트 현황과 문제', '업무가 담당자에게 묶여 있어 업무량과 누락이 보이지 않고, 반복 업무가 기획 시간을 잠식한다.', 3, T);
  const cw = (CW - 0.3) / 2, ch = 2.0;
  [
    { title: '업무가 보이지 않음', hi: true, lines: ['업무별 소요 시간·반복 빈도 미기록', '본인도 의식하지 못하는 반복 업무 존재', '분담 조정 근거가 담당자 보고에 의존'] },
    { title: '담당자 의존', lines: ['처리 방법이 담당자에게만 있음', '부재·교체 시 공백, 업데이트 안내 누락'] },
    { title: '반복 업무 과다', lines: ['업데이트 안내·요청 처리 등 반복 업무', '4명이 로드맵 과제와 운영 업무를 병행'] },
    { title: '자동화 과제 후순위화', lines: ['AI로 줄일 수 있는 업무가 있으나 미착수', '기존 도구(엑셀·AI Assistant)는 방법만 제시'] },
  ].forEach((it, i) => {
    const x = M + (i % 2) * (cw + 0.3), y = 2.2 + Math.floor(i / 2) * (ch + 0.3);
    s.addShape('roundRect', { x, y, w: cw, h: ch, rectRadius: 0.08, fill: { color: it.hi ? C.accent5 : C.background2 },
      line: it.hi ? { color: C.accent1, width: 1.5 } : { type: 'none' }, objectName: 'issue' + (i + 1) });
    numCircle(s, C, x + 0.3, y + 0.3, i + 1, !it.hi);
    s.addText(it.title, { isTextBox: true, x: x + 0.9, y: y + 0.28, w: cw - 1.2, h: 0.46, fontSize: 19, bold: true, color: it.hi ? C.accent1 : C.text2, margin: 0, valign: 'middle' });
    s.addText(bullets(it.lines, C), { isTextBox: true, x: x + 0.9, y: y + 0.9, w: cw - 1.2, h: ch - 1.05, valign: 'top', margin: 0 });
  });

  s = contentSlide(d, EB, 'AI로 이끄는 파트 ① 2주 업무 기록', '본인도 모르게 하고 있는 일까지 기록해, 자동화와 AI 적용 대상을 데이터로 찾는다.', 4, T);
  flowRow(d, s, 2.1, 1.75, [
    { tag: '12월 · 2주', title: '기록', body: '파트원 전원\n시간·계기·도구' },
    { tag: 'AI', title: '분석', body: '반복·시간 집계\n숨은 업무 발견' },
    { tag: '분류', title: '대상 선정', body: '자동화, AI 보조,\n사람 판단', hi: true },
    { tag: '1월', title: '과제화', body: '1인 1건 과제\n우선순위 결정' },
    { tag: '4분기', title: '재측정', body: '2주 재기록\n절감 시간 확인' },
  ]);
  tileRow(d, s, 4.1, 1.35, '분류 기준', [
    ['자동화', '규칙이 정해진 반복 업무\n예: 로그 등록, 누락 확인'],
    ['AI 보조', '판단은 사람, 초안은 AI\n예: 안내 문구, 요청 분류'],
    ['사람 판단', '판단·협의가 핵심인 업무\n예: 업무 분담, 부서 협의'],
  ]);
  s.addText('기록 항목: 날짜, 소요 시간, 한 일, 계기(정기·요청·오류), 사용 도구 · 파트 페이지에 축적 · 부서장 제안(2026.12)으로 착수', { isTextBox: true, x: M, y: 6.1, w: CW, h: 0.3, fontSize: 12, color: C.accent4, margin: 0 });

  s = contentSlide(d, EB, 'AI로 이끄는 파트 ② 운영 방향', '파트장은 세 가지 방향으로 파트의 일하는 방식을 바꾸고, AI는 각 단계의 반복 작업을 맡는다.', 5, T);
  pillarSlide(d, s, [
    { title: '업무를 보이게', what: '업무·업데이트·요청을 모두 기록', ai: '주간 업무 요약, 지연·누락 건 표시', lead: '요약 기반 주간 점검, 업무 분담 조정' },
    { title: '사람에게서 풀어내게', what: '업무별 처리 방법을 매뉴얼로 기록', ai: '매뉴얼 기반 안내 문구 초안 작성', lead: '교차 담당 지정, 부재 시 공백 방지' },
    { title: '반복을 줄이게', what: '파트원이 자기 반복 업무 1건씩 자동화', ai: '반복 업무 탐색, 자동화 후보 제안', lead: '전용 시간 보장, 월간 리뷰로 성과 공유' },
  ], '확보한 시간은 개편(AI 작업공간) 기획과 사이트 운영 품질에 투입');

  s = contentSlide(d, EB, 'AI로 이끄는 파트 ③ 추진 과제', '이미 배포한 파트 페이지를 기반으로, 방향별 과제를 1월부터 순서대로 적용한다.', 6, T);
  s.addShape('roundRect', { x: M, y: 2.05, w: CW, h: 0.5, rectRadius: 0.08, fill: { color: C.background2 }, line: { type: 'none' } });
  s.addText([
    { text: '추진 현황 (2026.12)   ', options: { bold: true, color: C.text2 } },
    { text: '파트 페이지 배포(11/10), 업무 기록 시트 축적 중, 2주 업무 전수 기록 착수(12월)', options: { color: C.text1 } },
  ], { isTextBox: true, x: M + 0.25, y: 2.05, w: CW - 0.5, h: 0.5, fontSize: 14, valign: 'middle', margin: 0 });
  groupedTasks(d, s, [
    { label: '① 보이게', rows: [
      ['업무 기록 정착', '파트 페이지 기록 시트, 기록 항목 최소화'],
      ['업무 요청 페이지', '타 부서 요청 창구 일원화, 기존 테스트 버전(Ops Desk) 고도화'],
      ['AI 주간 요약 · 월간 리뷰', '기록을 AI로 요약해 주간 점검, 월간 지표 리뷰'],
    ] },
    { label: '② 풀어내게', rows: [
      ['운영 페이지 대장', '파트가 운영하는 Y클라우드 페이지 20~30개와 담당자 정리, 업데이트 안내 기준 마련'],
      ['업데이트 로그 · 매뉴얼', '누락 자동 표시, 처리 방법 기록, AI 안내 문구 초안'],
      ['업데이트 현황 공유', '업데이트 기록 중 공개할 내용만 타 부서가 볼 수 있게 자동 공유(보기 전용)'],
    ] },
    { label: '③ 줄이게', rows: [
      ['AX 전용 시간', '주 1회 2시간 고정, 모든 과제의 전제'],
      ['파트원별 자동화 과제', '1인 1건, 업무 기록 분석으로 대상 선정'],
      ['사이트 변경 자동 감지', '공개 페이지는 Apps Script로 시범 적용, 로그인 영역은 개발사 협의'],
    ] },
  ]);

  s = contentSlide(d, EB, 'AI로 이끄는 파트 ④ 화면 예시', '파트원은 업데이트 로그에서 누락 건과 변경 사항을 확인하고, AI 초안으로 바로 처리한다.', 7, T);
  screenSlide(d, s, 'screen_updatelog.png', 3200 / 1360, [
    ['현황 요약', '안내 누락 건수와 미확인 변경 건수를 상단에 표시'],
    ['누락 건 즉시 처리', '누락 행 색상 구분, AI 안내 문구 초안 작성과 연결'],
    ['변경 자동 감지', "감지 건은 '확인 전'으로 등록, AI가 등급 1차 판단"],
  ], '파트 페이지 예시 화면 · 데이터는 구글 시트에 축적 · 내용과 숫자는 예시');

  s = contentSlide(d, EB, 'AI로 이끄는 파트 ⑤ DX · 데이터 활용', '담당자 기억에 의존하던 운영을 기록 기반으로 전환하고, 데이터로 분담과 자동화 대상을 정한다.', 8, T);
  flowRow(d, s, 2.15, 1.6, [
    { tag: '현재', title: '담당자 의존', body: '담당자 기억에 따라 처리, 누락 발생' },
    { tag: '12월~2분기', title: '기록', body: '업무·업데이트·요청 이력을 시트에 축적' },
    { tag: '3분기', title: '데이터', body: '업무량과 누락 건수를 월간 리뷰로 분석', hi: true },
    { tag: '4분기~', title: '자동화', body: '파트원별 반복 업무와 변경 감지 자동화' },
  ]);
  tileRow(d, s, 4.0, 1.95, '축적 데이터와 AI 활용', [
    ['업무 기록', '업무별 소요 시간과 담당', '주간 요약, 분담 근거'],
    ['업데이트 로그', '페이지별 변경 내용, 등급, 안내 여부', '안내 문구 초안 작성'],
    ['업무 요청 기록', '부서별 요청 내용과 처리 현황', '요청 분류, 담당 배정'],
    ['변경 감지 기록', '자동 감지된 변경과 확인 결과', '변경 등급 1차 판단'],
  ]);

  s = contentSlide(d, EB, '파트 실무와 분담', '파트는 로드맵 과제와 운영 업무를 함께 맡고, 파트장은 AI 작업공간 기획과 파트 운영을 직접 맡는다.', 9, T);
  workGroups(d, s, [
    { label: '로드맵 과제 (개편 · 번호는 10대 과제)', items: [
      { title: 'AI 작업공간(v3)', task: '7-1 · 8-3', goal: '9월 MVP 오픈, 1차 검증',
        how: ['파트장 직접 기획(5월)·프로토(6월)', 'MVP 개발·오픈, 고도화·수정', '신규 사업 완성팩 화면 포함'] },
      { title: '운영 점검', task: '7-3', goal: '이용 지표 기준선 확보',
        how: ['DB·GA 이용 지표 확인', '안 쓰는 에듀테크 정리', '데이터 분석 페이지 개발'] },
      { title: 'VOC 반영', task: '8-1 · 8-2 · 9-1', goal: '교사 의견을 개선 과제로 연결',
        how: ['편집국 만족도 조사 동행', '찾아가는 Y클라우드, FGI'] },
    ] },
    { label: '운영 업무', items: [
      { title: '콘텐츠 운영', goal: '자료 변경을 누락 없이 안내',
        how: ['등급별 안내 기준, 발행 최종 확인', '시즌 콘텐츠·이벤트, 오류 대응'] },
      { title: '전자저작물·이북 업데이트', goal: '진행 현황 통합 관리',
        how: ['통합 관리 페이지 운영 총괄', '주간 목표와 지연 건 점검'] },
      { title: '파트 운영', task: '파트장', hi: true, goal: 'AI로 일하는 파트 체계',
        how: ['AI 요약 기반 주간 점검·분담', '파트원 자동화 과제 관리'] },
    ] },
  ]);

  s = contentSlide(d, EB, '분기별 일정 (2027)', '2주 기록 분석으로 1월에 과제를 정하고, 상반기 AI 요약·매뉴얼, 하반기 파트원 자동화로 이어간다.', 10, T);
  scheduleGrid(d, s, [
    { name: 'AI 파트 운영', hi: true, q: ['2주 기록 분석(1월)\n자동화 과제 선정', 'AI 주간 요약 시작\n업무 매뉴얼 기록', '월간 운영 리뷰\n파트원 자동화 과제 착수', '자동화 과제 3건 완료\n2주 재기록·효과 측정'] },
    { name: 'AI 작업공간(v3)', q: ['v3 목업 정리(1월)\n2~3월 안정 운영 우선', '기획(5월)\n프로토(6월)', 'MVP 개발(7~8월)\nMVP 오픈(9월)', '1차 검증(~10월)\n고도화·수정(11~12월)'] },
    { name: '운영 점검·VOC', q: ['DB·GA 이용 지표 확인', '안 쓰는 에듀테크 정리\n데이터 분석 페이지 개발', '지표 고도화\nMVP 이용 교사 FGI', '지표 검증\nVOC 개선 과제 정리'] },
    { name: '콘텐츠·업데이트', q: ['신학기 자료·이벤트\n통합 관리 페이지 운영', '자료 오류 대응 절차\n주간 목표·지연 관리', '2학기 자료·이벤트\n처리 알림 보완', '차년도 이벤트 계획\n연간 처리 현황 정리'] },
  ]);

  s = contentSlide(d, EB, '추진 인력 · 성과 지표', '파트장이 AI 업무 방식을 설계하고, 파트원은 각자 반복 업무를 줄여 같은 인력으로 개편과 운영을 수행한다.', 11, T);
  peopleSlide(d, s, [
    ['파트장', 'AI 업무 방식 설계, 분담 결정, AI 작업공간 기획'],
    ['파트원 3명', '업무 기록, 1인 1건 자동화, 콘텐츠 운영'],
    ['예산', '별도 예산 없음(기존 도구·인력 활용)'],
  ], [
    ['편집국', '작업공간 화면 검토, 만족도 조사·업데이트 협업'],
    ['영업부', '찾아가는 Y클라우드, 현장 VOC 수집'],
    ['개발', 'MVP·데이터 분석 페이지 개발, 변경 이력 API 검토'],
    ['타 부서', '업무 요청 페이지로 요청 창구 일원화'],
  ], [
    { num: '3', unit: '건', label: '파트원 AI 자동화 과제', hi: true },
    { num: '50', unit: '% 감소', label: '안내 누락 건수' },
    { num: '50', unit: '% 감소', label: '반복 업무 월 소요 시간' },
    { num: '9', unit: '월', label: 'AI 작업공간 MVP 오픈' },
  ], '', [
    ['실무 일정에 밀려 AX 후순위화', 'AX 전용 시간 주 1회 2시간 고정, 기반 작업은 1월에 완료'],
    ['기록이 추가 업무로 느껴짐', '기록 항목 최소화, AI 요약으로 주간 보고 대체'],
  ], '파트원 3명 × 1건 · 감소율은 4분기 재기록 기준, 12월 2주 기록 대비');

  s = contentSlide(d, EB, '결론 · 효율화 효과', '파트를 AI로 이끌면, 같은 4명으로 개편과 사이트 운영을 함께 감당할 시간이 생긴다.', 12, T);
  conclusionSlide(d, s, [
    ['업무 파악', '숨은 업무까지는 미파악', 'AI 주간 요약으로 한눈에 파악'],
    ['업무 공백', '담당자 부재 시 처리 중단', '매뉴얼·교차 담당으로 누구나 처리'],
    ['업데이트 안내', '누락 후 교사 문의로 확인', '누락 50% 감소, AI 초안 안내'],
    ['반복 업무', '담당자가 수작업으로 처리', '1인 1건 자동화, 50% 절감'],
  ], { num: '48', unit: '시간 / 월', label: '파트 반복 업무 절감 시간', use: '개편(AI 작업공간) 기획과\n사이트 운영 품질에 투입', assume: '가정: 파트원 3명 × 반복 업무 주 8시간 × 50% × 4주 · 12월 2주 기록으로 실측해 1월 확정' });

  await d.pres.writeFile({ fileName: out });
  await applyTheme(out, THEME);
}

(async () => {
  const outDir = REPO + '/docs';
  await deck1(path.join(__dirname, 'deck1_latest.pptx'));
  await deck3(path.join(outDir, '2027_개인업무계획_261209_수정.pptx'));
  console.log('ok');
})();
