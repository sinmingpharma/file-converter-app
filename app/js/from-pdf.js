// PDF to Word, Excel and PowerPoint. A PDF only records where ink goes,
// so paragraphs and tables are worked out from positions.
import { blobBytes } from './pictures.js';
let lib, data;
async function pdfjs() {
  if (!lib) { lib = await import('../vendor/pdf.min.js'); lib.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdf.worker.min.js', import.meta.url).href; }
  return lib;
}
class Bundled { // character maps and picture decoders, kept in one file
  async fetch({ filename }) {
    data ??= fetch(new URL('../vendor/pdf-data.json', import.meta.url)).then(r => r.json());
    const s = (await data)[filename]; if (!s) throw new Error('missing ' + filename);
    return Uint8Array.from(atob(s), c => c.charCodeAt(0));
  }
}
const median = a => { const s = [...a].sort((x, y) => x - y); return s[s.length >> 1] || 0; };
const near = (a, b, t) => Math.abs(a - b) <= t;

async function open(file) {
  const p = await pdfjs();
  try { return await p.getDocument({ data: new Uint8Array(await file.arrayBuffer()), BinaryDataFactory: Bundled, useWorkerFetch: false, cMapUrl: 'x/', wasmUrl: 'x/', standardFontDataUrl: 'x/', isEvalSupported: false, fontExtraProperties: true }).promise; }
  catch (e) { throw new Error(e?.name === 'PasswordException' ? 'This PDF is locked with a password. Remove the password first, then try again.' : 'This PDF could not be opened. It may be damaged.'); }
}

async function readPage(pdf, n, wantPictures) {
  const { OPS, Util } = lib, page = await pdf.getPage(n), vp = page.getViewport({ scale: 1 }), ops = await page.getOperatorList(), tc = await page.getTextContent();
  const texts = [], inks = [], lines = [], fills = [], pics = [];
  let ctm = [...vp.transform], tm = [1, 0, 0, 1, 0, 0], tl = tm, fill = '#000000', stroke = '#000000', lead = 0, faint = 1; const stack = [];
  const mul = Util.transform, pt = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
  for (let i = 0; i < ops.fnArray.length; i++) {
    const a = ops.argsArray[i];
    switch (ops.fnArray[i]) {
      case OPS.save: stack.push([ctm, fill, stroke, faint]); break;
      case OPS.restore: if (stack.length) [ctm, fill, stroke, faint] = stack.pop(); break;
      case OPS.transform: ctm = mul(ctm, a); break;
      case OPS.paintFormXObjectBegin: stack.push([ctm, fill, stroke, faint]); if (a[0]) ctm = mul(ctm, a[0]); break;
      case OPS.paintFormXObjectEnd: if (stack.length) [ctm, fill, stroke, faint] = stack.pop(); break;
      case OPS.setGState: for (const [k, v] of a[0]) if (k === 'ca') faint = v; break;
      case OPS.setFillRGBColor: fill = hex(a); break;
      case OPS.setStrokeRGBColor: stroke = hex(a); break;
      case OPS.setFillColorN: fill = null; break;
      case OPS.beginText: tm = tl = [1, 0, 0, 1, 0, 0]; break;
      case OPS.setTextMatrix: tm = tl = [...(a.length === 6 ? a : a[0])]; break;
      case OPS.setLeading: lead = -a[0]; break;
      case OPS.moveText: tm = tl = mul(tl, [1, 0, 0, 1, a[0], a[1]]); break;
      case OPS.setLeadingMoveText: lead = a[1]; tm = tl = mul(tl, [1, 0, 0, 1, a[0], a[1]]); break;
      case OPS.nextLine: tm = tl = mul(tl, [1, 0, 0, 1, 0, lead]); break;
      case OPS.showText: { const q = pt(mul(ctm, tm), 0, 0); inks.push([q[0], q[1], fill || '#000000']); break; }
      case OPS.constructPath: {
        const [op, , mm] = a; if (!mm || !isFinite(mm[0])) break;
        const p = pt(ctm, mm[0], mm[1]), q = pt(ctm, mm[2], mm[3]), r = { x: Math.min(p[0], q[0]), y: Math.min(p[1], q[1]), w: Math.abs(p[0] - q[0]), h: Math.abs(p[1] - q[1]) };
        const filled = [OPS.fill, OPS.eoFill, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke].includes(op), stroked = [OPS.stroke, OPS.closeStroke, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke].includes(op);
        if (!filled && !stroked) break;
        const c = filled ? fill : stroke; if (!c) break;
        if (r.w < 3 && r.h > 3) lines.push({ v: 1, x: r.x + r.w / 2, a: r.y, b: r.y + r.h, c }); else if (r.h < 3 && r.w > 3) lines.push({ v: 0, y: r.y + r.h / 2, a: r.x, b: r.x + r.w, c });
        else if (r.w > 3 && r.h > 3) {
          if (filled) fills.push({ ...r, c, z: i });
          if (stroked && isBox(a[1])) lines.push({ v: 1, x: r.x, a: r.y, b: r.y + r.h, c: stroke }, { v: 1, x: r.x + r.w, a: r.y, b: r.y + r.h, c: stroke }, { v: 0, y: r.y, a: r.x, b: r.x + r.w, c: stroke }, { v: 0, y: r.y + r.h, a: r.x, b: r.x + r.w, c: stroke });
        } break; }
      case OPS.paintImageXObject: case OPS.paintInlineImageXObject: {
        const p = pt(ctm, 0, 0), q = pt(ctm, 1, 1), r = { x: Math.min(p[0], q[0]), y: Math.min(p[1], q[1]), w: Math.abs(p[0] - q[0]), h: Math.abs(p[1] - q[1]) };
        if (r.w > 4 && r.h > 4 && faint > 0.6) pics.push({ ...r, src: a[0], z: i }); break; }
    }
  }
  for (const it of tc.items) {
    if (!it.str || !it.str.trim() && it.width < 0.1) continue;
    const m = mul(vp.transform, it.transform), size = Math.hypot(m[2], m[3]) || Math.abs(m[0]), turned = Math.abs(m[1]) > Math.abs(m[0]);
    let f = null; try { f = page.commonObjs.get(it.fontName); } catch { /* font details not ready */ }
    const nm = (f?.name || '').replace(/^[A-Z]{6}\+/, '');
    let best = null, bd = 9; for (const k of inks) { const d = Math.abs(k[0] - m[4]) + 2 * Math.abs(k[1] - m[5]); if (d < bd) { bd = d; best = k; } }
    if (!best) for (const k of inks) if (near(k[1], m[5], 1) && k[0] <= m[4] + 1 && (!best || k[0] > best[0])) best = k;
    const dot = /^[\uf000-\uf0ff]+$/.test(it.str.trim());
    texts.push({ s: dot ? '•' : it.str, x: m[4], y: m[5], w: it.width, size, bold: !!(f?.bold || /bold|black|heavy|semibold/i.test(nm)), italic: !!(f?.italic || /ital|obli/i.test(nm)), font: dot ? 'Arial' : officeFont(nm, tc.styles[it.fontName]?.fontFamily), c: best ? best[2] : '#000000', turned });
  }
  if (wantPictures) for (const p of pics) p.png = await pictureBytes(page, p.src).catch(() => null);
  return { n, w: vp.width, h: vp.height, texts, lines, fills, pics: pics.filter(p => p.png), page, vp };
}
const hex = a => typeof a[0] === 'string' ? a[0].slice(0, 7) : '#' + [a[0], a[1], a[2]].map(v => Math.round(v).toString(16).padStart(2, '0')).join('');
const isBox = d => { const q = d?.[0]; return !q || q.length <= 16; };
function officeFont(n, fam) { for (const [r, f] of [[/calibri|carlito/i, 'Calibri'], [/cambria|caladea/i, 'Cambria'], [/arial|helvet|liberationsans|arimo/i, 'Arial'], [/times|liberationserif|tinos/i, 'Times New Roman'], [/courier|liberationmono|consol/i, 'Courier New'], [/georgia/i, 'Georgia'], [/verdana/i, 'Verdana'], [/segoe/i, 'Segoe UI'], [/aptos/i, 'Aptos'], [/simsun|songti/i, 'SimSun'], [/yahei|heiti|notosanssc|notosanscjk/i, 'Microsoft YaHei']]) if (r.test(n)) return f; return /mono/.test(fam) ? 'Courier New' : /^serif/.test(fam) ? 'Times New Roman' : 'Arial'; }
async function pictureBytes(page, src) {
  let o = src; if (typeof src === 'string') o = await new Promise((ok, no) => { const t = setTimeout(() => no(new Error('late')), 8000), store = src.startsWith('g_') ? page.commonObjs : page.objs; store.get(src, v => { clearTimeout(t); ok(v); }); });
  const c = document.createElement('canvas'); c.width = o.width; c.height = o.height; const x = c.getContext('2d');
  if (o.bitmap) x.drawImage(o.bitmap, 0, 0); else {
    const im = x.createImageData(o.width, o.height), d = im.data, s = o.data, n = o.width * o.height;
    if (o.kind === 3) d.set(s.subarray(0, d.length)); else if (o.kind === 2) for (let i = 0; i < n; i++) { d[i * 4] = s[i * 3]; d[i * 4 + 1] = s[i * 3 + 1]; d[i * 4 + 2] = s[i * 3 + 2]; d[i * 4 + 3] = 255; }
    else { const row = (o.width + 7) >> 3; for (let y = 0; y < o.height; y++) for (let i = 0; i < o.width; i++) { const v = s[y * row + (i >> 3)] >> (7 - (i & 7)) & 1 ? 255 : 0, k = (y * o.width + i) * 4; d[k] = d[k + 1] = d[k + 2] = v; d[k + 3] = 255; } }
    x.putImageData(im, 0, 0);
  }
  return shrink(c);
}
async function shrink(c) { const m = Math.max(c.width, c.height); if (m > 2000) { const d = document.createElement('canvas'), k = 2000 / m; d.width = Math.max(1, c.width * k); d.height = Math.max(1, c.height * k); d.getContext('2d').drawImage(c, 0, 0, d.width, d.height); c = d; } return blobBytes(c); }
async function snapshot(p) { const vp = p.page.getViewport({ scale: Math.min(2, 1800 / Math.max(p.w, p.h)) }), c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height; await p.page.render({ canvas: c, canvasContext: c.getContext('2d'), viewport: vp }).promise; return blobBytes(c); }

// Letters -> pieces that sit together -> lines.
function toLines(texts, wide = 1.05) {
  const rows = [];
  for (const t of [...texts].filter(t => !t.turned).sort((a, b) => a.y - b.y || a.x - b.x)) {
    const r = rows.findLast(q => Math.abs(q.y - t.y) < Math.max(q.size, t.size) * 0.35); if (r) { r.t.push(t); if (t.size > r.size) { r.size = t.size; r.y = t.y; } } else rows.push({ y: t.y, size: t.size, t: [t] });
  }
  for (const r of rows) {
    r.segs = []; let s = null;
    for (const t of r.t.sort((a, b) => a.x - b.x)) {
      if (!t.s.trim()) { if (s && t.x - s.x1 < r.size * 0.6 && t.w < r.size * 0.9) { s.runs.push(t); s.gap = 1; } continue; }
      const gap = s ? t.x - s.x1 : 0;
      if (!s || gap > Math.max(r.size * wide, 4)) r.segs.push(s = { x: t.x, x1: t.x + t.w, y: r.y, size: r.size, runs: [t] });
      else { const last = s.runs.at(-1); if (gap > t.size * 0.15 && !/\s$/.test(last.s) && !/^\s/.test(t.s)) s.runs.push({ ...last, s: ' ' }); s.runs.push(t); s.x1 = Math.max(s.x1, t.x + t.w); }
    }
    for (const g of r.segs) { while (g.runs.length && !g.runs.at(-1).s.trim()) g.runs.pop(); g.s = g.runs.map(q => q.s).join(''); }
    // A bullet or number belongs to the words after it.
    if (r.segs.length > 1 && r.segs[0].s.length < 5 && /^\s*([•▪●○◦‣■□–\uf0b7\uf0a7]|\(?(\d{1,2}|[a-zA-Z]|[ivx]{1,4})[.)])\s*$/.test(r.segs[0].s) && r.segs[1].x - r.segs[0].x1 < r.size * 4) { const [m, n] = r.segs; m.runs.push({ ...m.runs.at(-1), s: ' ' }, ...n.runs); m.s += ' ' + n.s; m.x1 = n.x1; m.lead = n.x - m.x; r.segs.splice(1, 1); }
    r.x = r.segs[0]?.x; r.x1 = r.segs.at(-1)?.x1;
  }
  return rows.filter(r => r.segs.length);
}
const uniq = (v, t) => { const o = []; for (const x of [...v].sort((a, b) => a - b)) if (!o.length || x - o.at(-1) > t) o.push(x); return o; };

function ruledTables(p) {
  const L = p.lines.filter(l => l.b - l.a > 5), seen = new Set(), out = [];
  const touch = (a, b) => { if (a.v === b.v) return a.v ? near(a.x, b.x, 2) && a.a <= b.b + 3 && b.a <= a.b + 3 : near(a.y, b.y, 2) && a.a <= b.b + 3 && b.a <= a.b + 3; const [v, h] = a.v ? [a, b] : [b, a]; return v.x >= h.a - 3 && v.x <= h.b + 3 && h.y >= v.a - 3 && h.y <= v.b + 3; };
  if (L.length > 6000) return out;
  for (const l of L) {
    if (seen.has(l)) continue; const g = [], q = [l]; seen.add(l);
    while (q.length) { const c = q.pop(); g.push(c); for (const o of L) if (!seen.has(o) && touch(c, o)) { seen.add(o); q.push(o); } }
    const V = g.filter(k => k.v), H = g.filter(k => !k.v), xs = uniq(V.map(k => k.x), 3), ys = uniq(H.map(k => k.y), 3);
    if (xs.length < 2 || ys.length < 2 || (xs.length - 1) * (ys.length - 1) < 2) continue;
    const vAt = (x, y) => V.some(k => near(k.x, x, 3) && k.a <= y && k.b >= y), hAt = (y, x) => H.some(k => near(k.y, y, 3) && k.a <= x && k.b >= x);
    const cells = [], used = new Set();
    for (let r = 0; r < ys.length - 1; r++) for (let c = 0; c < xs.length - 1; c++) {
      if (used.has(r + ',' + c)) continue; const my = (ys[r] + ys[r + 1]) / 2, mx = (xs[c] + xs[c + 1]) / 2; let cs = 1, rs = 1;
      while (c + cs < xs.length - 1 && !used.has(r + ',' + (c + cs)) && !vAt(xs[c + cs], my)) cs++;
      while (r + rs < ys.length - 1 && !hAt(ys[r + rs], mx)) rs++;
      for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) used.add((r + i) + ',' + (c + j));
      cells.push({ r, c, rs, cs });
    }
    out.push(fillCells(p, { x: xs[0], x1: xs.at(-1), y: ys[0], y1: ys.at(-1), xs, ys, cells, ruled: true }));
  }
  return out.filter(t => t.cells.filter(c => c.lines.length).length > 1);
}
function fillCells(p, t) {
  for (const c of t.cells) {
    const x0 = t.xs[c.c], x1 = t.xs[c.c + c.cs], y0 = t.ys[c.r], y1 = t.ys[c.r + c.rs];
    const mine = p.texts.filter(q => { const mx = q.x + Math.min(q.w, 8) / 2, my = q.y - q.size * 0.3; return !q.used && mx > x0 - 1 && mx < x1 + 1 && my > y0 - 1 && my < y1 + 1; }); mine.forEach(q => q.used = 1);
    c.lines = toLines(mine); const f = p.fills.filter(q => q.x <= x0 + 3 && q.x + q.w >= x1 - 3 && q.y <= y0 + 3 && q.y + q.h >= y1 - 3 && q.h < p.h * 0.6).at(-1); c.bg = f && f.c !== '#ffffff' ? f.c : null;
    if (c.lines.length) { const l = c.lines[0], left = l.x - x0, right = x1 - l.x1; c.al = left > 8 && near(left, right, 4) ? 'center' : right < 9 && left > right + 8 ? 'right' : 'left'; }
  }
  return t;
}
// Rows whose pieces line up in columns, with no ruled lines around them.
function looseTables(p, rows, min = 3) {
  const out = []; let i = 0;
  while (i < rows.length) {
    if (rows[i].segs.length < 2) { i++; continue; }
    let j = i, miss = 0; const g = [];
    while (j < rows.length && miss < 2 && (!g.length || rows[j].y - g.at(-1).y < Math.max(rows[j].size, g.at(-1).size) * 3.2)) { if (rows[j].segs.length < 2) miss++; else miss = 0; g.push(rows[j]); j++; }
    while (g.length && g.at(-1).segs.length < 2) g.pop();
    const multi = g.filter(r => r.segs.length > 1), bands = [];
    for (const s of multi.flatMap(r => r.segs).sort((a, b) => a.x - b.x)) { const b = bands.at(-1); if (b && s.x < b[1] - 1) b[1] = Math.max(b[1], s.x1); else bands.push([s.x, s.x1]); }
    const prose = median(multi.flatMap(r => r.segs.map(s => s.s.length))) > 34, two = bands.length;
    if (multi.length >= min && two >= 2 && !prose) {
      const xs = [bands[0][0] - 2, ...bands.slice(1).map((b, k) => (bands[k][1] + b[0]) / 2), Math.max(...bands.map(b => b[1])) + 4], ys = [g[0].y - g[0].size, ...g.slice(1).map((r, k) => (g[k].y + r.y - r.size * 0.75) / 2), g.at(-1).y + g.at(-1).size * 0.4];
      const cells = g.flatMap((r, ri) => bands.map((_, c) => ({ r: ri, c, rs: 1, cs: 1 })));
      for (const r of g) if (r.segs.length === 1 && r.segs[0].x1 > xs[1]) { const ri = g.indexOf(r), k = cells.findIndex(c => c.r === ri); let c0 = 0; while (xs[c0 + 1] < r.segs[0].x + 1) c0++; if (c0 === 0) cells.splice(k, bands.length, { r: ri, c: 0, rs: 1, cs: bands.length }); }
      out.push(fillCells(p, { x: xs[0], x1: xs.at(-1), y: ys[0], y1: ys.at(-1), xs, ys, cells }));
      for (const r of g) r.taken = 1;
    }
    i = Math.max(j, i + 1);
  }
  return out;
}
const BUL = /^\s*[•▪●○◦‣■□–\uf0b7\uf0a7]\s*/;
function paragraphs(rows, L, R) {
  const out = []; let p = null;
  for (const r of rows) {
    const s = { ...r, runs: r.segs.flatMap((g, i) => i ? [{ ...g.runs[0], s: '\t' }, ...g.runs] : g.runs) }, first = s.runs[0].s, bullet = BUL.test(r.segs[0].s), num = /^\s*(\d{1,2}|[a-z])[.)]\s/i.test(r.segs[0].s);
    const prev = p?.rows.at(-1), gap = prev ? r.y - prev.y : 0, mid = q => { const a = q.x - L, b = R - q.x1; return a > 12 && near(a, b, 6); };
    const join = p && r.segs.length === 1 && prev.segs.length === 1 && !bullet && !num && near(prev.size, r.size, 0.6) && gap < r.size * 1.75 && gap > 0 && (!p.gap || near(gap, p.gap, 2.5)) && prev.runs[0].bold === s.runs[0].bold
      && (mid(prev) && mid(r) || (p.bullet || p.num ? r.x > p.rows[0].x + 3 : near(r.x, p.rows.length > 1 ? prev.x : r.x, 4) && Math.abs(r.x - prev.x) < 40)) && (mid(r) || prev.x1 > R - Math.max(60, (R - L) * 0.18));
    if (join) { p.rows.push(s); p.gap ||= gap; } else out.push(p = { y: r.y - r.size * 0.8, y1: 0, rows: [s], x: r.x, bullet, num, size: r.size, before: prev ? Math.max(0, gap - r.size * 1.2) : 0 });
    p.y1 = r.y + r.size * 0.25; p.al = p.rows.every(mid) ? 'center' : p.rows.length === 1 && R - r.x1 < 4 && r.x - L > (R - L) * 0.4 ? 'right' : 'left';
  }
  return out;
}
const runsOf = rows => { const o = []; rows.forEach((r, i) => { if (i) { const l = o.at(-1); if (/[a-z]-$/.test(l.s) && /^[a-z]/.test(r.runs[0].s)) l.s = l.s.slice(0, -1); else if (!/[\s\u3000-\u9fff]$/.test(l.s)) l.s += ' '; }
  for (const t of r.runs) { const l = o.at(-1); if (l && (l.bold === t.bold && l.italic === t.italic && l.c === t.c && l.font === t.font && near(l.size, t.size, 0.3) || !t.s.trim())) l.s += t.s; else o.push({ ...t }); } }); return o; };
const cellRows = c => c.lines.map(l => ({ ...l, runs: l.segs.flatMap((g, i) => i ? [{ ...g.runs[0], s: ' ' }, ...g.runs] : g.runs) }));
const light = c => [1, 3, 5].reduce((a, i) => a + parseInt(c.substr(i, 2), 16), 0) > 690;
const blank = p => !p.texts.some(t => t.s.trim());
function boxed(p) { // page analysis shared by Word and Excel
  const tables = ruledTables(p), free = () => p.texts.filter(t => !t.used); tables.push(...looseTables(p, toLines(free(), 0.6)));
  for (const t of p.texts) if (light(t.c) && !tables.some(b => b.cells.some(c => c.bg && c.lines.some(l => l.segs.some(s => s.runs.includes(t)))))) t.c = '#000000'; // white words need their dark background to be seen
  return { tables, rows: toLines(free()) };
}
async function each(file, tell, pics, fn) {
  const pdf = await open(file), n = pdf.numPages, notes = [], scans = [];
  try { for (let i = 1; i <= n; i++) { tell(`Reading page ${i} of ${n}`); const p = await readPage(pdf, i, pics); if (blank(p)) scans.push(i); await fn(p, i); p.page.cleanup(); await new Promise(r => setTimeout(r)); } }
  finally { await (pdf.loadingTask?.destroy() ?? pdf.destroy?.()); }
  return { n, notes, scans };
}
const scanNote = (s, n) => s.length === n ? 'This PDF has no text, only pictures of pages, so the pages were added as pictures and the words cannot be edited.' : `${s.length === 1 ? 'Page' : 'Pages'} ${s.join(', ')} had no text and ${s.length === 1 ? 'was' : 'were'} added as a picture.`;

export async function pdfToWord(file, tell) {
  const D = globalThis.docx_, sections = []; let useBul = false;
  const tw = v => Math.round(v * 20), run = t => new D.TextRun({ children: t.s.split('\t').flatMap((s, i) => i ? [new D.Tab(), s] : [s]), bold: t.bold, italics: t.italic, size: Math.max(2, Math.round(t.size * 2)), font: t.font, color: t.c === '#000000' ? undefined : t.c.slice(1) });
  const AL = { center: 'center', right: 'right', left: 'left' };
  const { n, notes, scans } = await each(file, tell, true, async p => {
    const kidsOut = [], pic = (png, w, h, al) => new D.Paragraph({ alignment: al, children: [new D.ImageRun({ type: 'png', data: png, transformation: { width: Math.round(w / 0.75), height: Math.round(h / 0.75) } })] });
    if (blank(p)) { if (p.lines.length || p.fills.length || p.pics.length) { const k = Math.min(1, (p.h - 30) / p.h); kidsOut.push(pic(await snapshot(p), p.w * k, p.h * k, 'center')); } else kidsOut.push(new D.Paragraph('')); sections.push({ properties: { page: { size: size(D, p), margin: { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0 } } }, children: kidsOut }); return; }
    const { tables, rows } = boxed(p), edge = top => { // a lone short line at the very top or bottom is a running header or footer
      const r = top ? rows[0] : rows.at(-1); if (!r || rows.length < 3 || p.w > p.h || r.size > 13 || (top ? r.y > p.h * 0.085 : r.y < p.h * 0.915)) return null; top ? rows.shift() : rows.pop(); return r; };
    const head = edge(true), foot = edge(false), all = [...rows, ...tables], L = Math.max(18, Math.min(...all.map(r => r.x))), R = Math.min(p.w - 18, Math.max(...all.map(r => r.x1), p.w - L)), paras = paragraphs(rows, L, R);
    const shown = p.pics.filter(q => q.w < p.w * 0.95 || q.h < p.h * 0.95), beside = q => all.some(b => { const a = b.segs ? b.y - b.size : b.y, z = b.segs ? b.y : b.y1; return Math.min(z, q.y + q.h) - Math.max(a, q.y) > 3; }) || shown.some(o => o !== q && Math.min(o.y + o.h, q.y + q.h) - Math.max(o.y, q.y) > 3), inline = shown.filter(q => !beside(q)), loose = shown.filter(beside);
    // Side-by-side columns: read the left one fully before the right one.
    const blocks = [...columns(paras, L, R), ...tables.map(t => ({ t, y: t.y, y1: t.y1 })), ...inline.map(q => ({ pic: q, y: q.y, y1: q.y + q.h }))].sort((a, b) => (a.col ?? a.y) - (b.col ?? b.y) || (a.ord ?? 0) - (b.ord ?? 0));
    let last = null;
    for (const b of blocks) {
      const before = tw(Math.min(120, Math.max(0, last === null || b.y < last ? 0 : b.y - last))); last = b.y1;
      if (b.pic) { const q = b.pic, k = Math.min(1, (R - L) / q.w); kidsOut.push(new D.Paragraph({ spacing: { before }, indent: { left: k < 1 ? 0 : tw(Math.max(0, q.x - L)) }, children: [new D.ImageRun({ type: 'png', data: q.png, transformation: { width: Math.round(q.w * k / 0.75), height: Math.round(q.h * k / 0.75) } })] })); continue; }
      if (b.t) {
        const t = b.t, W = t.xs.slice(1).map((x, i) => tw(x - t.xs[i])), none = { style: 'none', size: 0, color: 'auto' }, one = { style: 'single', size: 4, color: '808080' }, e = t.ruled ? one : none, trs = [];
        if (before > 40) kidsOut.push(new D.Paragraph({ spacing: { before: Math.max(0, before - 40), line: 20, lineRule: 'exact' }, children: [] }));
        for (let r = 0; r < t.ys.length - 1; r++) { const cs = t.cells.filter(c => c.r === r); if (!cs.length) continue;
          trs.push(new D.TableRow({ height: { value: tw(t.ys[r + 1] - t.ys[r]), rule: 'atLeast' }, children: cs.map(c => new D.TableCell({ columnSpan: c.cs, rowSpan: c.rs, width: { size: W.slice(c.c, c.c + c.cs).reduce((a, x) => a + x, 0), type: 'dxa' }, margins: { left: 70, right: 70, top: 0, bottom: 0 }, verticalAlign: 'center', shading: c.bg ? { type: 'clear', color: 'auto', fill: c.bg.slice(1) } : undefined, children: c.lines.length ? cellRows(c).map(l => new D.Paragraph({ alignment: AL[c.al], children: runsOf([l]).map(run) })) : [new D.Paragraph('')] })) })); }
        kidsOut.push(new D.Table({ rows: trs, columnWidths: W, width: { size: W.reduce((a, x) => a + x, 0), type: 'dxa' }, layout: 'fixed', indent: { size: tw(Math.max(0, t.x - L)), type: 'dxa' }, borders: { top: e, bottom: e, left: e, right: e, insideHorizontal: e, insideVertical: e } })); continue;
      }
      let rs = runsOf(b.rows); const tabs = b.rows[0].segs.length > 1 ? b.rows[0].segs.slice(1).map(s => R - s.x1 < 5 ? { type: 'right', position: tw(R - L) } : { type: 'left', position: tw(s.x - L) }) : undefined;
      const o = { spacing: { before, after: 0, line: b.gap ? tw(b.gap) : undefined, lineRule: b.gap ? 'atLeast' : undefined }, alignment: AL[b.al], tabStops: tabs };
      if (b.bullet) { useBul = true; let done = false; rs = rs.map(t => { if (done) return t; const s = t.s.replace(BUL, '').replace(/^\s+/, ''); if (s) done = true; return { ...t, s }; }).filter(t => t.s); const lv = Math.min(2, Math.max(0, Math.round((b.x - L - 18) / 18))); o.numbering = { reference: 'dots', level: lv }; }
      else if (b.al === 'left' && b.x - L > 3) o.indent = { left: tw(b.x - L) };
      kidsOut.push(new D.Paragraph({ ...o, children: rs.map(run) }));
    }
    const px = v => Math.round(v * 12700), top = blocks.length ? Math.min(...blocks.map(b => b.y)) : 40, below = blocks.length ? p.h - Math.max(...blocks.map(b => b.y1)) : 40;
    if (loose.length) kidsOut.unshift(new D.Paragraph({ spacing: { line: 20, lineRule: 'exact' }, children: loose.map(q => new D.ImageRun({ type: 'png', data: q.png, transformation: { width: Math.round(q.w / 0.75), height: Math.round(q.h / 0.75) }, floating: { horizontalPosition: { relative: 'page', offset: px(q.x) }, verticalPosition: { relative: 'page', offset: px(q.y) }, wrap: { type: 0 }, behindDocument: true } })) }));
    const strip = r => { if (!r) return undefined; const mid = near(r.x - L, R - r.x1, 25) && r.x - L > 12, end = R - r.x1 < 5 && r.x - L > 30; return { default: new (r === head ? D.Header : D.Footer)({ children: [new D.Paragraph({ alignment: mid ? 'center' : end ? 'right' : 'left', tabStops: r.segs.slice(1).map(s => ({ type: R - s.x1 < 5 ? 'right' : 'left', position: R - s.x1 < 5 ? tw(R - L) : tw(s.x - L) })), children: paragraphs([r], L, R)[0].rows[0].runs.map(run) })] }) }; };
    if (blocks.at(-1)?.t) kidsOut.push(new D.Paragraph({ spacing: { line: 20, lineRule: 'exact' }, children: [] }));
    sections.push({ properties: { page: { size: size(D, p), margin: { top: tw(Math.max(14, Math.min(top, 140))), bottom: tw(foot ? Math.max(24, Math.min(p.h - foot.y + foot.size * 1.6, below - 4)) : Math.max(14, Math.min(below * 0.6, 60))), left: tw(L), right: tw(Math.max(14, p.w - R)), header: head ? tw(Math.max(5, head.y - head.size)) : 200, footer: foot ? tw(Math.max(5, p.h - foot.y - foot.size * 0.3)) : 200 } } }, headers: strip(head) ?? { default: new D.Header({ children: [] }) }, footers: strip(foot) ?? { default: new D.Footer({ children: [] }) }, children: kidsOut });
  });
  if (scans.length) notes.push(scanNote(scans, n)); tell('Writing the Word file');
  const doc = new D.Document({ styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } }, numbering: useBul ? { config: [{ reference: 'dots', levels: [0, 1, 2].map(l => ({ level: l, format: 'bullet', text: ['•', '◦', '▪'][l], alignment: 'left', style: { paragraph: { indent: { left: 360 * (l + 1), hanging: 260 } } } })) }] } : undefined, sections });
  return { blob: await D.Packer.toBlob(doc), pages: n, notes, ext: 'docx' };
}
const size = (D, p) => ({ width: Math.round(Math.min(p.w, p.h) * 20), height: Math.round(Math.max(p.w, p.h) * 20), orientation: p.w > p.h ? 'landscape' : 'portrait' });
function columns(ps, L, R) {
  // paragraphs() works on whole lines, so split lines that hold two columns of prose first
  const split = ps.filter(p => p.rows.some(r => r.segs.length === 2 && r.segs.every(s => s.s.length > 24))); if (split.length < 4) return ps;
  const gx = median(split.flatMap(p => p.rows.filter(r => r.segs.length === 2).map(r => (r.segs[0].x1 + r.segs[1].x) / 2))), y0 = Math.min(...split.map(p => p.y)), y1 = ps.filter(p => p.rows.some(r => r.segs.length === 2 && r.segs[0].x1 < gx && r.segs[1].x > gx)).reduce((m, p) => p.y - m < 30 ? Math.max(m, p.y1) : m, Math.max(...split.map(p => p.y1))), out = ps.filter(p => p.y1 <= y0 || p.y >= y1), inside = ps.filter(p => !out.includes(p)).flatMap(p => p.rows);
  const side = f => inside.map(r => { const g = r.segs.filter(f); return g.length ? { ...r, segs: g, x: g[0].x, x1: g.at(-1).x1 } : null; }).filter(Boolean), l = side(s => s.x < gx), r = side(s => s.x >= gx);
  const mk = (rows, k) => rows.length ? paragraphs(rows, Math.min(...rows.map(q => q.x)), Math.max(...rows.map(q => q.x1))).map((p, i) => ({ ...p, x: L, col: y0, ord: k * 10000 + i })) : [];
  return [...out, ...mk(l, 0), ...mk(r, 1)];
}

export async function pdfToExcel(file, tell) {
  const wb = new ExcelJS.Workbook(); let any = false;
  const { n, notes, scans } = await each(file, tell, false, async (p, i) => {
    if (blank(p)) return; any = true;
    const ws = wb.addWorksheet(`Page ${i}`), { tables, rows } = boxed(p);
    // One set of column edges for the page, taken from its tables.
    const edges = uniq(tables.flatMap(t => t.xs.slice(0, -1)), 9), col = x => { let c = 0; while (c + 1 < edges.length && edges[c + 1] <= x + 5) c++; return c + 1; };
    const blocks = [...rows.map(r => ({ y: r.y, r })), ...tables.map(t => ({ y: t.y, t }))].sort((a, b) => a.y - b.y); let at = 1; const wide = {};
    const put = (r, c, runs, text, bg, al) => { const cell = ws.getCell(r, c), v = value(text); cell.value = v.v; if (v.f) cell.numFmt = v.f; const t = runs[0]; cell.font = { name: t.font, size: Math.round(t.size * 2) / 2, bold: t.bold, italic: t.italic, color: { argb: 'FF' + t.c.slice(1).toUpperCase() } }; if (bg) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + bg.slice(1).toUpperCase() } }; if (al !== 'left' && al) cell.alignment = { horizontal: al, vertical: 'middle' }; return cell; };
    for (const b of blocks) {
      if (b.r) { let used = 0; for (const s of b.r.segs) { const c = Math.max(used + 1, edges.length ? col(s.x) : b.r.segs.indexOf(s) + 1); put(at, c, s.runs, s.s); used = c; } at++; continue; }
      const t = b.t, e = { style: 'thin', color: { argb: 'FF999999' } };
      for (const c of t.cells) {
        const c1 = col(t.xs[c.c]), c2 = Math.max(c1, c.c + c.cs < t.xs.length - 1 ? col(t.xs[c.c + c.cs]) - 1 : c1 + c.cs - 1), text = c.lines.map(l => l.segs.map(s => s.s).join(' ')).join('\n'), r = at + c.r;
        const cell = c.lines.length ? put(r, c1, c.lines[0].segs[0].runs, text, c.bg, c.al) : ws.getCell(r, c1); if (/\n/.test(text)) cell.alignment = { ...cell.alignment, wrapText: true, vertical: 'top' };
        if (!c.lines.length && c.bg) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + c.bg.slice(1).toUpperCase() } };
        if (t.ruled) for (let y = r; y < r + c.rs; y++) for (let x = c1; x <= c2; x++) ws.getCell(y, x).border = { top: e, bottom: e, left: e, right: e };
        if (c.rs > 1 || c2 > c1) try { ws.mergeCells(r, c1, r + c.rs - 1, c2); } catch { /* overlapping cells stay separate */ }
        if (c1 === c2) wide[c1] = Math.max(wide[c1] || 0, ...text.split('\n').map(s => s.length));
      }
      at += t.ys.length - 1;
    }
    edges.forEach((x, k) => { const w = (edges[k + 1] ?? Math.max(...tables.map(t => t.x1))) - x; ws.getColumn(k + 1).width = Math.min(70, Math.max(6, w / 5.4, (wide[k + 1] || 0) * 1.05 + 2)); });
    if (!edges.length) ws.getColumn(1).width = 60;
    if (p.w > p.h) ws.pageSetup.orientation = 'landscape';
  });
  if (!any) throw new Error('This PDF has no text, only pictures of pages, so there is nothing to put into a spreadsheet. Try PDF to Word to keep the pages as pictures.');
  if (scans.length) notes.push(`${scans.length === 1 ? 'Page' : 'Pages'} ${scans.join(', ')} had no text and ${scans.length === 1 ? 'was' : 'were'} skipped.`);
  notes.push('Totals are plain numbers. A PDF does not keep the original formulas.'); tell('Writing the Excel file');
  return { blob: new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), pages: n, notes, ext: 'xlsx' };
}
export function value(s) { // turn text into a number only when nothing would be lost
  const t = s.trim(), m = /^(\()?([-+−]?)\s*(RM|S\$|US\$|HK\$|A\$|[$€£¥₹])?\s*([-−]?)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?)\s*(%)?(\))?$/.exec(t);
  if (!m || !!m[1] !== !!m[8]) return { v: s }; const raw = m[5].replace(/,/g, ''); if (/^0\d/.test(raw) || raw.replace('.', '').length > 15 || m[2] === '+') return { v: s };
  const dec = m[6] ? '.' + '0'.repeat(m[6].length) : '', neg = m[1] || /[-−]/.test(m[2] + m[4]) ? -1 : 1, sep = /,/.test(m[5]) ? '#,##0' : '0'; let v = neg * parseFloat(raw), f = sep + dec;
  if (m[7]) { v = +(v / 100).toPrecision(15); f = '0' + dec + '%'; } else if (m[3]) f = `"${m[3]}"` + f;
  if (m[1]) f = `${f}_);(${f})`; return { v, f: f === '0' ? undefined : f };
}

export async function pdfToPowerpoint(file, tell) {
  const P = new PptxGenJS(); let made = false;
  const { n, notes, scans } = await each(file, tell, true, async p => {
    if (!made) { P.defineLayout({ name: 'P', width: p.w / 72, height: p.h / 72 }); P.layout = 'P'; made = [p.w, p.h]; }
    const s = P.addSlide(), k = Math.min(made[0] / p.w, made[1] / p.h) / 72, ox = (made[0] / 72 - p.w * k) / 2, oy = (made[1] / 72 - p.h * k) / 2, b = r => ({ x: ox + r.x * k, y: oy + r.y * k, w: Math.max(r.w * k, 0.01), h: Math.max(r.h * k, 0.01) });
    const img = u => { let t = ''; for (let i = 0; i < u.length; i += 32768) t += String.fromCharCode(...u.subarray(i, i + 32768)); return 'image/png;base64,' + btoa(t); };
    if (blank(p)) { s.addImage({ data: img(await snapshot(p)), ...b({ x: 0, y: 0, w: p.w, h: p.h }) }); return; }
    const inTable = [], q = { ...p, texts: p.texts }, tables = ruledTables(q);
    for (const t of tables) inTable.push(t);
    for (const g of [...p.fills.map(f => ({ ...f, f: 1 })), ...p.pics].sort((a, c) => a.z - c.z)) {
      if (g.f && g.w > p.w * 0.98 && g.h > p.h * 0.98) { s.background = { color: g.c.slice(1) }; continue; }
      if (g.f && inTable.some(t => g.x >= t.x - 3 && g.y >= t.y - 3 && g.x + g.w <= t.x1 + 3 && g.y + g.h <= t.y1 + 3)) continue;
      if (g.f) s.addShape('rect', { ...b(g), fill: { color: g.c.slice(1) }, line: { type: 'none' } }); else s.addImage({ data: img(g.png), ...b(g) });
    }
    for (const l of p.lines) if (!inTable.some(t => l.v ? l.x > t.x - 3 && l.x < t.x1 + 3 && l.a > t.y - 5 && l.b < t.y1 + 5 : l.y > t.y - 3 && l.y < t.y1 + 3 && l.a > t.x - 5 && l.b < t.x1 + 5)) s.addShape('line', { ...(l.v ? b({ x: l.x, y: l.a, w: 0, h: l.b - l.a }) : b({ x: l.a, y: l.y, w: l.b - l.a, h: 0 })), line: { color: l.c.slice(1), width: 0.75 } });
    const fs = v => Math.max(1, Math.round(v * k * 72 * 10) / 10), opt = t => ({ fontSize: fs(t.size), bold: t.bold, italic: t.italic, color: t.c.slice(1), fontFace: t.font });
    for (const t of tables) { const rows = []; for (let r = 0; r < t.ys.length - 1; r++) rows.push(t.cells.filter(c => c.r === r).map(c => ({ text: c.lines.length ? cellRows(c).flatMap((l, i, a) => runsOf([l]).map((u, j, z) => ({ text: u.s, options: { ...opt(u), breakLine: j === z.length - 1 && i < a.length - 1 } }))) : '', options: { colspan: c.cs, rowspan: c.rs, align: c.al || 'left', valign: 'middle', margin: [0, 0.06, 0, 0.06], fill: c.bg ? { color: c.bg.slice(1) } : undefined, border: { type: 'solid', pt: 0.5, color: '999999' } } })));
      s.addTable(rows, { x: ox + t.x * k, y: oy + t.y * k, w: (t.x1 - t.x) * k, colW: t.xs.slice(1).map((x, i) => (x - t.xs[i]) * k), rowH: t.ys.slice(1).map((y, i) => (y - t.ys[i]) * k) }); }
    // Each run of nearby lines that share an edge becomes one text box.
    const segs = toLines(p.texts.filter(t => !t.used)).flatMap(r => r.segs), boxes = [];
    for (const g of segs) { const o = boxes.findLast(o => { const l = o.at(-1), gap = g.y - l.y; return near(l.size, g.size, 1) && gap > 0 && gap < g.size * 1.9 && (near(l.x, g.x, 3) || near((l.x + l.x1) / 2, (g.x + g.x1) / 2, 3) || BUL.test(l.s) && g.x - l.x < g.size * 2.5 && g.x > l.x); }); if (o) o.push(g); else boxes.push([g]); }
    for (const o of boxes) {
      const x = Math.min(...o.map(g => g.x)), x1 = Math.max(...o.map(g => g.x1)), y = o[0].y - o[0].size * 0.95, h = o.at(-1).y + o.at(-1).size * 0.3 - y, ctr = o.length > 1 && !near(o[0].x, o[1].x, 3) && near((o[0].x + o[0].x1) / 2, (o[1].x + o[1].x1) / 2, 3), pad = ctr ? 12 : 0;
      s.addText(o.flatMap((g, i) => runsOf([g]).map((u, j, z) => ({ text: u.s.replace(/[\uf0b7\uf0a7]/g, '•'), options: { ...opt(u), breakLine: j === z.length - 1 && i < o.length - 1 } }))), { ...b({ x: x - pad, y, w: Math.min((x1 - x) * 1.06 + 8 + 2 * pad, p.w - x + pad), h }), margin: 0, valign: 'top', align: ctr ? 'center' : 'left', wrap: false, lineSpacing: o.length > 1 ? fs((o.at(-1).y - o[0].y) / (o.length - 1)) : undefined });
    }
  });
  if (scans.length) notes.push(scanNote(scans, n)); tell('Writing the PowerPoint file');
  return { blob: await P.write({ outputType: 'blob' }), pages: n, notes: [...notes, 'Shapes with curved or slanted edges may come back as plain rectangles.'], ext: 'pptx' };
}
