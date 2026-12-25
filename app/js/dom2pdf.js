// Turns laid-out HTML into a PDF with real, selectable text.
// The browser does the layout; we read back where everything landed and draw it.
import { blobBytes } from './pictures.js';
const { PDFDocument, rgb } = PDFLib; // loaded by app.js before this file
const K = 0.75; // CSS px to PDF points

const FAMILIES = {
  sans: { file: 'sans', match: /arial|helvetica|liberation sans|verdana|tahoma|segoe|roboto|sans/i },
  carlito: { file: 'carlito', match: /calibri|carlito|aptos|candara|corbel/i },
  caladea: { file: 'caladea', match: /cambria|caladea|constantia/i },
  mono: { file: 'mono', match: /courier|consol|mono|menlo/i },
  serif: { file: 'serif', match: /times|serif|georgia|garamond|roman|palatino|book antiqua/i },
};
const STYLE = ['Regular', 'Bold', 'Italic', 'BoldItalic'];
const fontBytes = {}, metrics = {};

export function familyFor(css, fallback = 'carlito') {
  const first = String(css || '').split(',')[0].replace(/["']/g, '').trim();
  for (const k of ['carlito', 'caladea', 'mono', 'sans', 'serif']) if (FAMILIES[k].match.test(first)) return k;
  return fallback;
}
async function loadFont(key) {
  if (!fontBytes[key]) fontBytes[key] = (async () => {
    const [fam, st] = key.split('-');
    const r = await fetch(`fonts/${FAMILIES[fam].file}-${STYLE[st]}.ttf`);
    if (!r.ok) throw new Error('A font could not be loaded. Check your connection and try again.');
    const buf = await r.arrayBuffer();
    const face = new FontFace('cv-' + fam, buf.slice(0), { weight: st & 1 ? '700' : '400', style: st & 2 ? 'italic' : 'normal' });
    await face.load(); document.fonts.add(face);
    return buf;
  })().catch(e => { delete fontBytes[key]; throw e; });
  return fontBytes[key];
}
const styleIndex = cs => (parseInt(cs.fontWeight) >= 600 ? 1 : 0) + (/italic|oblique/.test(cs.fontStyle) ? 2 : 0);

export function makeStage(width) {
  const host = document.createElement('div');
  host.setAttribute('aria-hidden', 'true');
  host.style.cssText = 'position:fixed;left:0;top:0;width:0;height:0;overflow:hidden;opacity:0;pointer-events:none;z-index:-1';
  document.body.append(host);
  const root = host.attachShadow({ mode: 'open' });
  const base = document.createElement('style');
  base.textContent = `.stage{all:initial;display:block;position:absolute;left:0;top:0;width:${width}px;color:#000;background:#fff;
    font:14.667px cv-carlito,sans-serif;-webkit-text-size-adjust:none;text-size-adjust:none}
    .stage *{font-kerning:none!important;font-variant-ligatures:none!important}`;
  const stage = document.createElement('div'); stage.className = 'stage';
  root.append(base, stage);
  return { root, stage, remove: () => host.remove() };
}

// Point every element at one of our fonts so that screen and PDF widths agree.
export async function settleFonts(stage, fallback) {
  const need = new Set(), todo = [];
  for (const el of [stage, ...stage.querySelectorAll('*')]) {
    if (!(el instanceof HTMLElement) || el.tagName === 'STYLE') continue;
    const cs = getComputedStyle(el), fam = familyFor(cs.fontFamily.replace(/^cv-/, 'cv-'), fallback);
    const known = /^"?cv-(\w+)/.exec(cs.fontFamily);
    const f = known ? known[1] : fam;
    todo.push([el, f]); need.add(f + '-' + styleIndex(cs)); need.add(f + '-0');
  }
  for (const [el, f] of todo) el.style.setProperty('font-family', `cv-${f}, sans-serif`, 'important');
  await Promise.all([...need].map(loadFont));
  for (const [el, f] of todo) { const m = ascentOf(f + '-0'); el.style.setProperty('--lh', (m.a + m.d).toFixed(3)); }
  await Promise.all([...stage.querySelectorAll('img')].map(i => i.decode ? i.decode().catch(() => {}) : 0));
}

// Word lists arrive as CSS counters, which cannot be measured. Write the numbers in as text.
const ALPHA = n => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(97 + (n - 1) % 26) + s; return s; };
const ROMAN = n => { let s = ''; for (const [v, r] of [[1000,'m'],[900,'cm'],[500,'d'],[400,'cd'],[100,'c'],[90,'xc'],[50,'l'],[40,'xl'],[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']]) while (n >= v) { s += r; n -= v; } return s; };
const fmt = (n, t = 'decimal') => /upper-(alpha|latin)/.test(t) ? ALPHA(n).toUpperCase() : /lower-(alpha|latin)/.test(t) ? ALPHA(n)
  : t === 'upper-roman' ? ROMAN(n).toUpperCase() : t === 'lower-roman' ? ROMAN(n) : t === 'decimal-leading-zero' ? String(n).padStart(2, '0') : String(n);
const SYMBOL = { '\uf0b7': '•', '\uf0a7': '▪', '\uf0d8': '►', '\uf0fc': '✓', '\uf0a8': '□', '\uf0b0': '°', '\uf0e0': '→', '\uf076': '◆', '\uf071': '□' };
const plainSymbols = s => s.replace(/[\uf000-\uf0ff]/g, c => SYMBOL[c] || '•');

export function writeOutCounters(stage) {
  const count = {}, out = [];
  const apply = (s, set) => { if (s && s !== 'none') for (const m of s.matchAll(/([^\s]+)\s+(-?\d+)/g)) count[m[1]] = set ? +m[2] : (count[m[1]] || 0) + +m[2]; };
  const touch = cs => { apply(cs.counterReset, 1); apply(cs.counterIncrement, 0); apply(cs.counterSet, 1); };
  for (const el of stage.querySelectorAll('*')) {
    touch(getComputedStyle(el));
    const b = getComputedStyle(el, '::before');
    if (!b.content || b.content === 'none' || b.content === 'normal') continue;
    touch(b);
    let text = '';
    for (const m of b.content.matchAll(/"((?:[^"\\]|\\.)*)"|counter\(([^,)]+)(?:,\s*([^)]+))?\)/g))
      text += m[2] ? fmt(count[m[2].trim()] || 0, (m[3] || 'decimal').trim()) : m[1].replace(/\\9\s?/g, '\t').replace(/\\(.)/g, '$1');
    if (text) out.push([el, plainSymbols(text), { display: b.display, minWidth: b.minWidth, width: b.width, textIndent: b.textIndent, fontSize: b.fontSize, fontWeight: b.fontWeight, fontStyle: b.fontStyle, fontFamily: b.fontFamily, color: b.color, marginLeft: b.marginLeft, tabSize: b.tabSize }]);
  }
  const off = document.createElement('style'); off.textContent = '.stage *::before{content:none!important}'; stage.append(off);
  for (const [el, text, css] of out) {
    const s = document.createElement('span'); s.textContent = text; s.style.whiteSpace = 'pre';
    if (/auto/.test(css.width) || css.display === 'inline') delete css.width;
    Object.assign(s.style, css); el.prepend(s);
  }
}

const color = s => {
  const m = /rgba?\(([^)]+)\)/.exec(s || ''); if (!m) return null;
  const v = m[1].split(/[\s,/]+/).filter(Boolean).map(Number), a = v[3] === undefined ? 1 : v[3];
  return a > 0.01 ? { c: rgb(v[0] / 255, v[1] / 255, v[2] / 255), a, css: s } : null;
};

function ascentOf(key) {
  if (!metrics[key]) {
    const [fam, st] = key.split('-');
    const x = document.createElement('canvas').getContext('2d');
    x.font = `${st & 2 ? 'italic ' : ''}${st & 1 ? 'bold ' : ''}200px cv-${fam}`;
    const m = x.measureText('Hg');
    metrics[key] = { a: m.fontBoundingBoxAscent / 200, d: m.fontBoundingBoxDescent / 200 };
  }
  return metrics[key];
}

// Read the position of every visible thing under `root`, relative to its top left corner.
export function collect(root, solidRows = true) {
  const o = root.getBoundingClientRect(), items = [], solid = [];
  const box = r => ({ x: r.left - o.left, y: r.top - o.top, w: r.width, h: r.height });
  const range = document.createRange();
  const textRuns = (node, cs, deco) => {
    const raw = node.data, pre = /pre/.test(cs.whiteSpace), col = color(cs.color); if (!col) return;
    const key = /cv-(\w+)/.exec(cs.fontFamily)?.[1] + '-' + styleIndex(cs), size = parseFloat(cs.fontSize);
    if (key.startsWith('undefined') || !size) return;
    const put = (text, r) => {
      if (!r || r.width <= 0) return;
      text = plainSymbols(text.replace(/[\u00ad\u200b-\u200d\ufeff]/g, '').replace(/[\n\r\t]/g, ' '));
      if (cs.textTransform === 'uppercase') text = text.toUpperCase(); else if (cs.textTransform === 'lowercase') text = text.toLowerCase();
      const b = box(r); items.push({ t: 'text', ...b, text, key, size, col, deco, ls: parseFloat(cs.letterSpacing) || 0 });
      if (text.trim()) solid.push([b.y, b.y + b.h]);
    };
    for (const m of raw.matchAll(pre ? /[^\S\u00a0]|[^\s]+/g : /[^\s]+[ ]?|\u00a0+/g)) {
      const a = m.index, z = a + m[0].length;
      range.setStart(node, a); range.setEnd(node, z);
      const rs = [...range.getClientRects()].filter(r => r.width > 0);
      if (!rs.length) continue;
      if (rs.every(r => Math.abs(r.top - rs[0].top) < 2) && rs.length === 1) { put(m[0], rs[0]); continue; }
      // The word wraps: walk it letter by letter and regroup by line.
      let cur = '', cr = null, i = a;
      for (const ch of m[0]) {
        range.setStart(node, i); range.setEnd(node, i += ch.length);
        const r = [...range.getClientRects()].find(q => q.width > 0); if (!r) continue;
        if (cr && Math.abs(r.top - cr.top) < 2) { cur += ch; cr = new DOMRect(cr.left, cr.top, r.right - cr.left, cr.height); }
        else { put(cur, cr); cur = ch; cr = DOMRect.fromRect(r); }
      }
      put(cur, cr);
    }
  };
  const walk = (el, deco) => {
    const cs = getComputedStyle(el);
    if (cs.display === 'none' || el.tagName === 'STYLE' || el.tagName === 'SCRIPT') return;
    const seen = cs.visibility !== 'hidden';
    const r = el.getBoundingClientRect(), b = box(r);
    if (/underline|line-through/.test(cs.textDecorationLine)) deco = [...deco, { line: cs.textDecorationLine, col: color(cs.textDecorationColor) }];
    if (seen && r.width > 0 && r.height > 0) {
      const inline = cs.display === 'inline';
      const rects = inline ? [...el.getClientRects()].map(box) : [b];
      const bg = color(cs.backgroundColor);
      if (bg && el !== root) for (const q of rects) items.push({ t: 'rect', ...q, col: bg, rad: Math.min(parseFloat(cs.borderTopLeftRadius) * (/%/.test(cs.borderTopLeftRadius) ? Math.min(q.w, q.h) / 100 : 1) || 0, q.w / 2, q.h / 2), ell: cs.borderTopLeftRadius === '50%' });
      if (el !== root) {
        const side = n => { const w = parseFloat(cs[`border${n}Width`]), st = cs[`border${n}Style`]; return w > 0 && !/none|hidden/.test(st) ? { w, col: color(cs[`border${n}Color`]), st } : null; };
        const s = { T: side('Top'), B: side('Bottom'), L: side('Left'), R: side('Right') };
        if (cs.borderTopLeftRadius !== '0px' && s.T && s.T.col) items.push({ t: 'frame', ...b, ...s.T, sw: s.T.w, w: b.w, ell: cs.borderTopLeftRadius === '50%', rad: Math.min(parseFloat(cs.borderTopLeftRadius) || 0, b.w / 2, b.h / 2) });
        else { const e = /^table/.test(cs.display) && cs.borderCollapse === 'collapse' ? 0 : 0.5; // merged table borders sit on the cell edge
          for (const q of rects) for (const [n, v] of Object.entries(s)) if (v && v.col) {
          const h = n === 'T' ? [q.x, q.y + v.w * e, q.x + q.w, q.y + v.w * e] : n === 'B' ? [q.x, q.y + q.h - v.w * e, q.x + q.w, q.y + q.h - v.w * e]
            : n === 'L' ? [q.x + v.w * e, q.y, q.x + v.w * e, q.y + q.h] : [q.x + q.w - v.w * e, q.y, q.x + q.w - v.w * e, q.y + q.h];
          items.push({ t: 'line', p: h, y: Math.min(h[1], h[3]), h: Math.abs(h[3] - h[1]), sw: v.w, col: v.col, st: v.st });
        } }
      }
      if (el.tagName === 'IMG' && el.naturalWidth) { items.push({ t: 'img', ...b, el }); solid.push([b.y, b.y + b.h]); return; }
      if (el.tagName === 'CANVAS') { items.push({ t: 'img', ...b, el }); solid.push([b.y, b.y + b.h]); return; }
      if (el.tagName.toLowerCase() === 'svg') { items.push({ t: 'svg', ...b, el }); solid.push([b.y, b.y + b.h]); return; }
      if (solidRows && el.tagName === 'TR') solid.push([b.y, b.y + b.h, 1]);
    }
    for (const n of el.childNodes) if (n.nodeType === 3) { if (seen) textRuns(n, cs, deco); } else if (n.nodeType === 1) walk(n, deco);
  };
  walk(root, []);
  return { items, solid, w: o.width, h: o.height };
}

// Choose page ends that never cut through a line of text, a picture or a table row.
export function slices(c, pageH) {
  const out = []; let from = 0;
  const bottom = Math.max(0, ...c.items.filter(i => i.t !== 'rect').map(i => i.y + i.h));
  const s = c.solid.filter(q => q[1] - q[0] < pageH * (q[2] ? 0.5 : 0.98));
  while (bottom - from > pageH + 1) {
    let to = from + pageH;
    for (let go = 1; go;) { go = 0; for (const [a, b] of s) if (a < to - 0.5 && b > to + 0.5 && a > from + 1) { to = a; go = 1; } }
    out.push([from, to]); from = to;
  }
  out.push([from, Math.max(bottom, from) + 2]);
  return out;
}

export class PdfWriter {
  async start() {
    this.doc = await PDFDocument.create(); this.doc.registerFontkit(fontkit);
    this.fonts = {}; this.cover = {}; this.images = new Map(); this.pictures = 0; return this;
  }
  page(w, h) { this.H = h; this.pg = this.doc.addPage([w * K, h * K]); return this.pg; }
  async font(key) {
    if (!this.fonts[key]) {
      this.fonts[key] = await this.doc.embedFont(await loadFont(key), { subset: true, features: { liga: false, kern: false, clig: false, calt: false } });
      this.cover[key] = new Set(this.fonts[key].getCharacterSet());
    }
    return this.fonts[key];
  }
  async image(el) {
    const k = el.src || el; if (this.images.has(k)) return this.images.get(k);
    let img = null;
    try {
      const bytes = el.src ? new Uint8Array(await (await fetch(el.src)).arrayBuffer()) : null;
      if (bytes && bytes[0] === 0xff && bytes[1] === 0xd8) img = await this.doc.embedJpg(bytes);
      else if (bytes && bytes[0] === 0x89 && bytes[1] === 0x50) img = await this.doc.embedPng(bytes);
    } catch { /* fall through to the canvas route */ }
    if (!img) try {
      const c = document.createElement('canvas'), w = el.naturalWidth || el.width, h = el.naturalHeight || el.height, s = Math.min(1, 2400 / Math.max(w, h));
      c.width = Math.max(1, w * s); c.height = Math.max(1, h * s); c.getContext('2d').drawImage(el, 0, 0, c.width, c.height);
      img = await this.doc.embedPng(await blobBytes(c));
    } catch { /* unsupported picture */ }
    this.images.set(k, img); return img;
  }
  async svg(it) {
    const s = it.el.cloneNode(true); s.removeAttribute('style'); s.setAttribute('xmlns', 'http://www.w3.org/2000/svg'); s.setAttribute('width', it.w); s.setAttribute('height', it.h);
    const i = new Image(it.w * 2, it.h * 2); i.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(new XMLSerializer().serializeToString(s));
    await i.decode(); const c = document.createElement('canvas'); c.width = Math.ceil(it.w * 2); c.height = Math.ceil(it.h * 2);
    c.getContext('2d').drawImage(i, 0, 0, c.width, c.height); return this.image(c);
  }
  // Letters our fonts lack (Chinese, emoji and so on) use the phone's own font, drawn as a sharp picture.
  async glyphPicture(text, it) {
    const [fam, st] = it.key.split('-'), k = [text, it.key, it.size, it.col.css].join('|');
    if (!this.images.has(k)) {
      const c = document.createElement('canvas'), x = c.getContext('2d'), f = `${st & 2 ? 'italic ' : ''}${st & 1 ? 'bold ' : ''}${it.size * 4}px cv-${fam}, sans-serif`;
      x.font = f; const w = x.measureText(text).width; c.width = Math.ceil(w) + 8; c.height = Math.ceil(it.size * 6);
      x.font = f; x.fillStyle = it.col.css; x.textBaseline = 'alphabetic'; x.fillText(text, 0, it.size * 4.4);
      const e = await this.doc.embedPng(await blobBytes(c)); this.images.set(k, { e, w: c.width / 4, h: c.height / 4, adv: w / 4 }); this.pictures += [...text].length;
    }
    return this.images.get(k);
  }
  // Draw collected items with their top left at (dx, dy), showing only the slice [from, to).
  async draw(c, dx, dy, from = 0, to = Infinity, scale = 1, swap) {
    const pg = this.pg, X = x => (dx + x * scale) * K, Y = y => (this.H - dy - (y - from) * scale) * K, S = scale * K;
    for (const it of c.items) {
      const mid = it.t === 'text' || it.t === 'img' || it.t === 'svg' ? it.y + it.h / 2 : null;
      if (mid !== null ? mid < from || mid >= to : it.y + it.h < from - 0.1 || it.y > to + 0.1) continue;
      if (it.t === 'rect') {
        const a = Math.max(it.y, from), b = Math.min(it.y + it.h, to); if (b <= a) continue;
        const o = { color: it.col.c, opacity: it.col.a };
        if (it.ell) pg.drawEllipse({ x: X(it.x + it.w / 2), y: Y(it.y + it.h / 2), xScale: it.w / 2 * S, yScale: it.h / 2 * S, ...o });
        else if (it.rad > 0.5) pg.drawSvgPath(roundPath(it.w, it.h, it.rad), { x: X(it.x), y: Y(it.y), scale: S, ...o });
        else pg.drawRectangle({ x: X(it.x), y: Y(b), width: it.w * S, height: (b - a) * S, ...o });
      } else if (it.t === 'frame') {
        const o = { borderColor: it.col.c, borderWidth: it.sw * S, borderOpacity: it.col.a };
        if (it.ell) pg.drawEllipse({ x: X(it.x + it.w / 2), y: Y(it.y + it.h / 2), xScale: it.w / 2 * S, yScale: it.h / 2 * S, ...o });
        else pg.drawSvgPath(roundPath(it.w, it.h, it.rad), { x: X(it.x), y: Y(it.y), scale: S, ...o, borderWidth: it.sw });
      } else if (it.t === 'line') {
        const [x1, y1, x2, y2] = it.p, cl = y => Math.min(Math.max(y, from), to), t = Math.max(it.sw * S, 0.3);
        pg.drawLine({ start: { x: X(x1), y: Y(cl(y1)) }, end: { x: X(x2), y: Y(cl(y2)) }, thickness: t, color: it.col.c, opacity: it.col.a, dashArray: it.st === 'dashed' ? [t * 3, t * 2] : it.st === 'dotted' ? [t, t] : undefined });
      } else if (it.t === 'img' || it.t === 'svg') {
        const e = await (it.t === 'svg' ? this.svg(it) : this.image(it.el)).catch(() => null);
        if (e) pg.drawImage(e, { x: X(it.x), y: Y(it.y + it.h), width: it.w * S, height: it.h * S });
      } else await this.text(swap ? { ...it, text: swap(it.text) } : it, X, Y, S);
    }
  }
  async text(it, X, Y, S) {
    const font = await this.font(it.key), have = this.cover[it.key], m = ascentOf(it.key), size = it.size * S;
    const base = it.y + (it.h - (m.a + m.d) * it.size) / 2 + m.a * it.size;
    let x = it.x; const parts = []; let cur = '', ok = null;
    for (const ch of it.text) { const has = have.has(ch.codePointAt(0)) || /\ufe0f/.test(ch) && ok; if (ok !== null && has !== ok) { parts.push([cur, ok]); cur = ''; } cur += ch; ok = has; }
    if (cur) parts.push([cur, ok]);
    for (const [s, good] of parts) {
      if (good) {
        const o = { y: Y(base), size, font, color: it.col.c, opacity: it.col.a };
        if (it.ls) for (const ch of s) { this.pg.drawText(ch, { x: X(x), ...o }); x += font.widthOfTextAtSize(ch, it.size) + it.ls; }
        else { this.pg.drawText(s, { x: X(x), ...o }); x += font.widthOfTextAtSize(s, it.size); }
      } else {
        const g = await this.glyphPicture(s, it);
        this.pg.drawImage(g.e, { x: X(x), y: Y(base - it.size * 1.1 + g.h), width: g.w * S, height: g.h * S }); x += g.adv;
      }
    }
    for (const d of it.deco) for (const [n, at] of [['underline', 0.12], ['line-through', -0.28]]) if (d.line.includes(n))
      this.pg.drawLine({ start: { x: X(it.x), y: Y(base + at * it.size) }, end: { x: X(it.x + it.w), y: Y(base + at * it.size) }, thickness: Math.max(0.4, size / 16), color: (d.col || it.col).c });
  }
  async finish(title) { this.doc.setTitle(title); this.doc.setProducer('File Converter'); return new Blob([await this.doc.save()], { type: 'application/pdf' }); }
}
const roundPath = (w, h, r) => `M${r},0H${w - r}Q${w},0 ${w},${r}V${h - r}Q${w},${h} ${w - r},${h}H${r}Q0,${h} 0,${h - r}V${r}Q0,0 ${r},0Z`;
