// Word, Excel, PowerPoint and email files to PDF.
import { PdfWriter, makeStage, settleFonts, writeOutCounters, collect, slices } from './dom2pdf.js';

const A4 = [793.7, 1122.5];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const wait = ms => new Promise(r => setTimeout(r, ms));
const zipOf = async file => { try { return await JSZip.loadAsync(await file.arrayBuffer()); } catch { throw new Error('This file could not be opened. It may be damaged, protected by a password, or saved in an older Office format.'); } };
const xml = s => new DOMParser().parseFromString(s, 'application/xml');
const kids = (n, name) => n ? [...n.children].filter(c => c.localName === name) : [];
const kid = (n, ...path) => { for (const p of path) n = n && kids(n, p)[0]; return n || null; };
const deep = (n, name) => n ? [...n.getElementsByTagNameNS('*', name)] : [];
const at = (n, name) => n ? n.getAttribute(name) : null;

/* ---------- Word ---------- */
const PAGE = '\ue100', PAGES = '\ue101';
// Page numbers are stored as a remembered value. Swap in markers so each page gets its own.
async function markPageFields(zip) {
  for (const name of Object.keys(zip.files).filter(n => /^word\/(header|footer)\d*\.xml$/.test(n))) {
    const d = xml(await zip.file(name).async('string')); let hit = false;
    const mark = instr => /^\s*PAGE\b/i.test(instr) ? PAGE : /^\s*(NUMPAGES|SECTIONPAGES)\b/i.test(instr) ? PAGES : null;
    for (const f of deep(d, 'fldSimple')) {
      const m = mark(f.getAttributeNS(f.namespaceURI, 'instr') || at(f, 'w:instr') || ''); if (!m) continue;
      let ts = deep(f, 't');
      if (!ts.length) { const r = d.createElementNS(f.namespaceURI, 'w:r'), t = d.createElementNS(f.namespaceURI, 'w:t'); r.append(t); f.append(r); ts = [t]; }
      ts.forEach((t, i) => t.textContent = i ? '' : m); hit = true;
      f.replaceWith(...f.childNodes);
    }
    for (const p of deep(d, 'p')) {
      let instr = '', state = 0, done = false, m = null;
      for (const r of deep(p, 'r')) {
        const ch = kid(r, 'fldChar'), type = ch && (ch.getAttributeNS(ch.namespaceURI, 'fldCharType'));
        if (type === 'begin') { state = 1; instr = ''; done = false; continue; }
        for (const i of kids(r, 'instrText')) instr += i.textContent;
        if (type === 'separate') { state = 2; m = mark(instr); continue; }
        if (type === 'end') {
          m = mark(instr);
          if (m && !done) { const t = d.createElementNS(r.namespaceURI, 'w:t'); t.textContent = m; const n = d.createElementNS(r.namespaceURI, 'w:r'); const pr = kid(r, 'rPr'); if (pr) n.append(pr.cloneNode(true)); n.append(t); r.after(n); hit = true; }
          state = 0; continue;
        }
        if (state === 2 && m) for (const t of kids(r, 't')) { t.textContent = done ? '' : m; done = true; hit = true; }
      }
    }
    if (hit) zip.file(name, new XMLSerializer().serializeToString(d));
  }
}
export async function wordToPdf(file, tell) {
  const zip = await zipOf(file); if (!zip.file('word/document.xml')) throw new Error('This does not look like a Word .docx file.');
  const notes = [];
  if (Object.keys(zip.files).some(n => /^word\/charts\/chart/.test(n))) notes.push('Charts in this document could not be drawn and are missing from the PDF.');
  await markPageFields(zip);
  const sx = zip.file('word/styles.xml'), W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const snug = sx ? deep(xml(await sx.async('string')), 'style').filter(s => kid(s, 'pPr', 'contextualSpacing')).map(s => s.getAttributeNS(W, 'styleId')) : [];
  tell('Laying out pages');
  const st = makeStage(2000);
  try {
    const css = document.createElement('div'), body = document.createElement('div'); st.stage.append(css, body);
    await docx.renderAsync(await zip.generateAsync({ type: 'blob' }), body, css, { inWrapper: false, experimental: true, useBase64URL: true, ignoreLastRenderedPageBreak: true, renderChanges: false });
    tableParts(body);
    // Word's "single" spacing is the font's own line height, not the letter size.
    const roomy = t => t.replace(/line-height:\s*([\d.]+)\s*(?=[;}"]|$)/g, 'line-height:calc($1 * var(--lh, 1.2))');
    css.querySelectorAll('style').forEach(e => e.textContent = roomy(e.textContent)); body.querySelectorAll('[style*="line-height"]').forEach(e => e.setAttribute('style', roomy(e.getAttribute('style'))));
    await settleFonts(st.stage, 'carlito'); writeOutCounters(st.stage); await settleFonts(st.stage, 'carlito');
    for (const id of snug) for (const p of body.querySelectorAll(`p[class~="docx_${CSS.escape(id.toLowerCase())}"]`)) if (p.nextElementSibling?.className === p.className) { p.style.marginBottom = '0'; p.nextElementSibling.style.marginTop = '0'; }
    await wait(600); // tab stops are placed a moment after the first layout
    const pdf = await new PdfWriter().start(), sheets = [];
    for (const sec of body.querySelectorAll('section')) {
      const cs = getComputedStyle(sec), W = sec.getBoundingClientRect().width || A4[0], H = parseFloat(cs.minHeight) || A4[1];
      const pt = parseFloat(cs.paddingTop), pb = parseFloat(cs.paddingBottom), pl = parseFloat(cs.paddingLeft);
      const head = sec.querySelector(':scope > header'), foot = sec.querySelector(':scope > footer');
      const hd = head && { c: collect(head), x: head.getBoundingClientRect().left - sec.getBoundingClientRect().left, y: head.getBoundingClientRect().top - sec.getBoundingClientRect().top };
      const fd = foot && { c: collect(foot), x: foot.getBoundingClientRect().left - sec.getBoundingClientRect().left };
      const footH = fd ? Math.max(0, ...fd.c.items.map(i => i.y + i.h)) : 0;
      const top = hd ? Math.max(pt, hd.y + hd.c.h) : pt;
      const main = document.createElement('div'); main.style.cssText = 'display:block;position:relative';
      const moved = [...sec.children].filter(n => n !== head && n !== foot); moved[0]?.before(main); main.append(...moved);
      const c = collect(main), x = main.getBoundingClientRect().left - sec.getBoundingClientRect().left || pl;
      const fy = fd ? footTop(foot, sec, H, footH, pb) : 0, room = Math.max(120, (fd ? Math.min(H - pb, fy) : H - pb) - top);
      for (const [a, b] of slices(c, room)) sheets.push({ W, H, c, a, b, x, top, hd, fd, fy });
    }
    if (!sheets.length) throw new Error('No pages were found in this document.');
    for (const [i, s] of sheets.entries()) {
      tell(`Writing page ${i + 1} of ${sheets.length}`); if (i % 4 === 3) await wait(0);
      const swap = t => t.replaceAll(PAGE, i + 1).replaceAll(PAGES, sheets.length);
      pdf.page(s.W, s.H);
      if (s.hd) await pdf.draw(s.hd.c, s.hd.x, s.hd.y, 0, Infinity, 1, swap);
      await pdf.draw(s.c, s.x, s.top, s.a, s.b);
      if (s.fd) await pdf.draw(s.fd.c, s.fd.x, s.fy, 0, Infinity, 1, swap);
    }
    return done(pdf, file, sheets.length, notes);
  } finally { st.remove(); }
}
const footTop = (foot, sec, H, footH, pb) => { const mb = Math.abs(parseFloat(getComputedStyle(foot).marginBottom)) || 0; return H - pb + (mb ? Math.max(0, mb - footH) : (pb - footH) / 2); };

// Header rows, first columns and stripes in Word table styles depend on these names being on each row and cell.
function tableParts(body) {
  for (const t of body.querySelectorAll('table')) {
    const on = n => t.classList.contains(n), rows = [...t.rows]; let band = 0;
    rows.forEach((r, i) => {
      const first = i === 0 && on('first-row'), last = i === rows.length - 1 && i > 0 && on('last-row');
      if (first) r.classList.add('first-row'); else if (last) r.classList.add('last-row'); else r.classList.add(band++ % 2 ? 'even-row' : 'odd-row');
      const cells = [...r.cells]; let cb = 0;
      cells.forEach((c, k) => { if (k === 0 && on('first-col')) c.classList.add('first-col'); else if (k === cells.length - 1 && on('last-col')) c.classList.add('last-col'); else c.classList.add(cb++ % 2 ? 'even-col' : 'odd-col'); });
    });
  }
}

/* ---------- Excel ---------- */
const OFFICE = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
const tinted = (hex, tint = 0) => '#' + [0, 2, 4].map(i => { let v = parseInt(hex.substr(i, 2), 16); v = tint < 0 ? v * (1 + tint) : v + (255 - v) * tint; return Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, '0'); }).join('');
const themeColours = d => { const s = deep(d, 'clrScheme')[0]; const f = n => { const e = kid(s, n)?.children[0]; return at(e, 'lastClr') || at(e, 'val') || '000000'; }; return s ? Object.fromEntries(['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(n => [n, f(n)])) : null; };
export async function excelToPdf(file, tell) {
  const zip = await zipOf(file); if (!zip.file('xl/workbook.xml')) throw new Error('This does not look like an Excel .xlsx file.');
  const notes = [], names = Object.keys(zip.files);
  if (names.some(n => /^xl\/charts\/chart/.test(n))) notes.push('Charts in this workbook could not be drawn and are missing from the PDF.');
  const wb = new ExcelJS.Workbook();
  try { await wb.xlsx.load(await file.arrayBuffer()); } catch { throw new Error('This workbook could not be read. Try saving it again in Excel or Google Sheets, then retry.'); }
  const tn = names.find(n => /^xl\/theme\/theme\d*\.xml$/.test(n)), th = tn && themeColours(xml(await zip.file(tn).async('string')));
  const pal = th ? [th.lt1, th.dk1, th.lt2, th.dk2, th.accent1, th.accent2, th.accent3, th.accent4, th.accent5, th.accent6, th.hlink, th.folHlink] : OFFICE;
  const col = (c, d) => !c ? d : c.argb ? '#' + c.argb.slice(-6) : c.theme !== undefined ? tinted(pal[c.theme] || '000000', c.tint) : d;
  const pdf = await new PdfWriter().start(); let pages = 0, missing = 0;
  for (const ws of wb.worksheets) {
    if (ws.state && ws.state !== 'visible') continue;
    tell(`Laying out ${ws.name}`);
    let maxR = 0, maxC = 0;
    ws.eachRow((r, i) => r.eachCell(c => { if (c.value !== null && c.value !== undefined || c.isMerged || c.fill?.fgColor || c.border && Object.keys(c.border).length) { maxR = Math.max(maxR, i); maxC = Math.max(maxC, c.col); } }));
    const pics = ws.getImages?.() || [];
    for (const p of pics) { maxR = Math.max(maxR, Math.ceil((p.range.br?.nativeRow ?? p.range.tl.nativeRow + 5)) + 1); maxC = Math.max(maxC, Math.ceil(p.range.br?.nativeCol ?? p.range.tl.nativeCol + 3) + 1); }
    if (!maxR) continue;
    if (maxR > 20000) throw new Error(`The sheet "${ws.name}" has ${maxR.toLocaleString()} rows, which is more than a phone can lay out. Split it into smaller files.`);
    const spans = {}, hidden = new Set();
    for (const m of ws.model.merges || []) {
      const [a, b = a] = m.split(':'), p = s => { const q = /([A-Z]+)(\d+)/.exec(s); return [+q[2], [...q[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0)]; };
      const [r1, c1] = p(a), [r2, c2] = p(b); spans[`${r1},${c1}`] = [r2, c2];
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (r !== r1 || c !== c1) hidden.add(`${r},${c}`);
    }
    const cols = []; for (let c = 1; c <= maxC; c++) if (!ws.getColumn(c).hidden) cols.push(c);
    const widths = cols.map(c => Math.round((ws.getColumn(c).width || ws.properties.defaultColWidth || 8.43) * 7 + 5));
    const rows = [];
    for (let r = 1; r <= maxR; r++) {
      const row = ws.getRow(r); if (row.hidden) continue;
      const tds = [];
      for (const [ci, c] of cols.entries()) {
        const k = `${r},${c}`; if (hidden.has(k)) continue;
        const cell = row.getCell(c), a = cell.alignment || {}, f = cell.font || {}, { text, kind, bad } = shown(cell, wb); if (bad) missing++;
        const sp = spans[k], cs = sp ? cols.filter(q => q >= c && q <= sp[1]).length : 1; let rs = 1;
        if (sp) for (let q = r + 1; q <= sp[0]; q++) if (!ws.getRow(q).hidden) rs++;
        const bg = cell.fill?.type === 'pattern' && cell.fill.pattern !== 'none' ? col(cell.fill.fgColor, '') : cell.fill?.type === 'gradient' ? col(cell.fill.stops?.[0]?.color, '') : '';
        const h = a.horizontal && !/general|fill/.test(a.horizontal) ? a.horizontal.replace('centerContinuous', 'center').replace('distributed', 'justify') : kind === 'n' ? 'right' : kind === 'b' ? 'center' : 'left';
        const v = { top: 'top', middle: 'middle', distributed: 'middle' }[a.vertical] || 'bottom';
        let css = `text-align:${h};vertical-align:${v};` + (bg ? `background:${bg};` : '') + (a.indent ? `padding-${h === 'right' ? 'right' : 'left'}:${a.indent * 9 + 3}px;` : '') + fontCss(f, col);
        for (const [n, b] of Object.entries(cell.border || {})) if (b?.style && /top|left|right|bottom/.test(n)) css += `border-${n}:${/thick/.test(b.style) ? 2.5 : /medium/.test(b.style) ? 1.8 : /double/.test(b.style) ? 3 : /hair/.test(b.style) ? 0.4 : 0.8}px ${/dash/i.test(b.style) ? 'dashed' : /dot/i.test(b.style) ? 'dotted' : 'solid'} ${col(b.color, '#000')};`;
        const next = cols[ci + 1], open = kind === 's' && h === 'left' && !a.wrapText && cs === 1 && text.length > 3 && (!next || !shown(row.getCell(next), wb).text);
        const inner = cell.value?.richText ? cell.value.richText.map(q => `<span style="${esc(fontCss(q.font || {}, col))}">${esc(q.text)}</span>`).join('') : esc(text);
        tds.push(`<td${cs > 1 ? ` colspan=${cs}` : ''}${rs > 1 ? ` rowspan=${rs}` : ''} style="${esc(css)}${a.wrapText || sp ? 'white-space:pre-wrap' : 'white-space:pre'}">${open ? `<div style="width:0">${inner}</div>` : inner}</td>`);
      }
      rows.push(`<tr style="height:${Math.round((row.height || ws.properties.defaultRowHeight || 15) / 0.75)}px">${tds.join('')}</tr>`);
    }
    const st = makeStage(20000);
    try {
      st.stage.innerHTML = `<style>table{border-collapse:collapse;border-spacing:0;table-layout:auto;width:auto}td{padding:1px 3px;font-size:14.667px;line-height:1.2;overflow-wrap:break-word}</style><div style="display:inline-block"><table><colgroup>${widths.map(w => `<col style="width:${w}px">`).join('')}</colgroup><tbody>${rows.join('')}</tbody></table></div>`;
      const table = st.stage.querySelector('table'), wrap = table.parentElement; wrap.style.position = 'relative';
      // Hold wrapped columns to their set width; others may grow so that no figure is cut off.
      table.querySelectorAll('td').forEach(td => { if (/pre-wrap/.test(td.style.whiteSpace) && td.colSpan === 1) td.style.maxWidth = (widths[td.cellIndex] || 64) + 'px'; });
      await settleFonts(st.stage, 'carlito');
      for (const p of pics) {
        const im = wb.getImage(p.imageId); if (!im?.buffer || !/png|jpe?g|gif/i.test(im.extension)) continue;
        const tl = p.range.tl, w0 = i => widths.slice(0, Math.floor(i)).reduce((s, w) => s + w, 0) + (i % 1) * (widths[Math.floor(i)] || 64), tr = table.rows;
        const y0 = i => { const t = tr[Math.min(Math.floor(i), tr.length - 1)]; return t.offsetTop + (i % 1) * t.offsetHeight; };
        const i = new Image(); i.src = URL.createObjectURL(new Blob([im.buffer], { type: `image/${im.extension.replace('jpg', 'jpeg')}` }));
        const x = w0(tl.col), y = y0(tl.row), w = p.range.ext?.width || w0(p.range.br.col) - x, h = p.range.ext?.height || y0(p.range.br.row) - y;
        i.style.cssText = `position:absolute;left:${x}px;top:${y}px;width:${w}px;height:${h}px`; wrap.append(i); await i.decode().catch(() => {});
      }
      const c = collect(wrap), full = Math.max(c.w, ...c.items.map(i => (i.x || 0) + (i.w || 0)));
      const land = ws.pageSetup?.orientation === 'landscape' || full > (A4[0] - 76) * 1.15, [W, H] = land ? [A4[1], A4[0]] : A4, m = 38;
      const scale = Math.min(1, (W - 2 * m) / full); if (scale < 0.45) notes.push(`"${ws.name}" is very wide, so its text is small in the PDF.`);
      for (const [a, b] of slices(c, (H - 2 * m) / scale)) { pdf.page(W, H); await pdf.draw(c, m, m, a, b, scale); tell(`Writing page ${++pages}`); if (pages % 4 === 0) await wait(0); }
    } finally { st.remove(); }
  }
  if (!pages) throw new Error('This workbook has no visible content to convert.');
  if (missing) notes.push(`${missing} formula ${missing === 1 ? 'cell has' : 'cells have'} no saved result, so ${missing === 1 ? 'it is' : 'they are'} blank. Open and save the file in Excel or Google Sheets first to fix this.`);
  return done(pdf, file, pages, notes);
}
const fontCss = (f, col) => (f.name ? `font-family:'${f.name.replace(/['";]/g, '')}';` : '') + (f.size ? `font-size:${f.size / 0.75}px;` : '') + (f.bold ? 'font-weight:700;' : '') + (f.italic ? 'font-style:italic;' : '')
  + (f.underline || f.strike ? `text-decoration:${f.underline ? 'underline ' : ''}${f.strike ? 'line-through' : ''};` : '') + (f.color ? `color:${col(f.color, '#000')};` : '');
function shown(cell, wb) {
  let v = cell.value; if (v === null || v === undefined) return { text: '', kind: 's' };
  if (typeof v === 'object' && !(v instanceof Date)) {
    if (v.richText) return { text: v.richText.map(r => r.text).join(''), kind: 's' };
    if (v.formula !== undefined || v.sharedFormula !== undefined) { if (v.result === undefined || v.result === null) return { text: '', kind: 's', bad: true }; v = v.result; }
    else if (v.hyperlink !== undefined) v = v.text?.richText ? v.text.richText.map(r => r.text).join('') : v.text;
    if (v && v.error) return { text: v.error, kind: 'b' };
  }
  if (v instanceof Date) v = (v.getTime() / 86400000) + 25569 - (wb.properties?.date1904 ? 1462 : 0);
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', kind: 'b' };
  if (typeof v === 'number') { try { return { text: SSF.format(cell.numFmt || 'General', v).trim(), kind: 'n' }; } catch { return { text: String(v), kind: 'n' }; } }
  return { text: String(v ?? ''), kind: 's' };
}

/* ---------- PowerPoint ---------- */
const EMU = 9525;
export async function powerpointToPdf(file, tell) {
  const zip = await zipOf(file); if (!zip.file('ppt/presentation.xml')) throw new Error('This does not look like a PowerPoint .pptx file.');
  const cache = {}, load = async p => cache[p] ??= zip.file(p) ? xml(await zip.file(p).async('string')) : null;
  const rels = async p => { const d = await load(p.replace(/([^/]+)$/, '_rels/$1.rels')), o = {}; for (const r of deep(d, 'Relationship')) { const t = at(r, 'Target'); o[at(r, 'Id')] = { type: at(r, 'Type').split('/').pop(), path: at(r, 'TargetMode') === 'External' ? null : new URL(t, 'http://x/' + p).pathname.slice(1) }; } return o; };
  const pres = await load('ppt/presentation.xml'), pr = await rels('ppt/presentation.xml'), sz = deep(pres, 'sldSz')[0], W = at(sz, 'cx') / EMU, H = at(sz, 'cy') / EMU;
  const pdf = await new PdfWriter().start(), notes = new Set(), ids = deep(pres, 'sldId'); let n = 0;
  for (const id of ids) {
    const path = pr[id.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')]?.path, sd = path && await load(path); if (!sd || at(sd.documentElement, 'show') === '0') continue;
    tell(`Drawing slide ${++n} of ${ids.length}`); await wait(0);
    const sr = await rels(path), find = (r, t) => Object.values(r).find(q => q.type === t)?.path;
    const lp = find(sr, 'slideLayout'), ld = lp && await load(lp), lr = lp ? await rels(lp) : {}, mp = find(lr, 'slideMaster'), md = mp && await load(mp), mr = mp ? await rels(mp) : {}, tp = find(mr, 'theme'), theme = tp && await load(tp);
    const st = makeStage(W);
    try {
      const html = await slideHtml({ zip, W, H, notes, slide: [sd, sr], layout: [ld, lr], master: [md, mr], theme, num: n });
      st.stage.innerHTML = DOMPurify.sanitize(html, { ADD_ATTR: ['style'] });
      const root = st.stage.firstElementChild; await settleFonts(st.stage, 'carlito');
      for (const b of root.querySelectorAll('[data-fit]')) shrink(b);
      const c = collect(root, false), bg = root.dataset.bg; pdf.page(W, H);
      if (bg) c.items.unshift({ t: 'rect', x: 0, y: 0, w: W, h: H, rad: 0, col: { c: PDFLib.rgb(...[1, 3, 5].map(i => parseInt(bg.substr(i, 2), 16) / 255)), a: 1 } });
      await pdf.draw(c, 0, 0);
    } finally { st.remove(); }
  }
  if (!n) throw new Error('This presentation has no visible slides.');
  return done(pdf, file, n, [...notes]);
}
function shrink(box) { // follow PowerPoint's "shrink text to fit"
  const inner = box.firstElementChild; if (!inner) return;
  for (let k = 0; k < 8 && inner.offsetHeight > box.clientHeight * 1.02 && box.clientHeight > 10; k++) for (const e of inner.querySelectorAll('p,span')) if (e.style.fontSize) e.style.fontSize = parseFloat(e.style.fontSize) * 0.93 + 'px';
}
async function slideHtml({ zip, W, H, notes, slide, layout, master, theme, num }) {
  const T = themeColours(theme) || { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' };
  const mapEl = kid(master[0]?.documentElement, 'clrMap'), over = kid(slide[0].documentElement, 'clrMapOvr', 'overrideClrMapping') || mapEl;
  const fonts = { major: at(deep(kid(deep(theme, 'fontScheme')[0], 'majorFont'), 'latin')[0], 'typeface') || 'Calibri', minor: at(deep(kid(deep(theme, 'fontScheme')[0], 'minorFont'), 'latin')[0], 'typeface') || 'Calibri' };
  const face = f => !f ? null : /^\+mj/.test(f) ? fonts.major : /^\+mn/.test(f) ? fonts.minor : f;
  const colour = (n, ph) => { // any colour element, or its parent
    if (!n) return null;
    const e = /Clr$/.test(n.localName) ? n : [...n.children].find(c => /Clr$/.test(c.localName)); if (!e) return null;
    let v = at(e, 'val'), hex = e.localName === 'srgbClr' ? v : e.localName === 'sysClr' ? at(e, 'lastClr') || '000000' : e.localName === 'schemeClr' ? (v === 'phClr' ? (ph || '#000000').slice(1) : T[at(over, v) || v] || T[{ tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' }[v]] || '000000') : e.localName === 'prstClr' ? { white: 'FFFFFF', black: '000000', red: 'FF0000', blue: '0000FF', green: '008000', yellow: 'FFFF00', gray: '808080' }[v] || '000000' : '000000';
    for (const m of e.children) if (/^(tint|shade)$/.test(m.localName)) { const q = at(m, 'val') / 100000; hex = [0, 2, 4].map(i => { const v = (parseInt(hex.substr(i, 2), 16) / 255) ** 2.2, w = m.localName === 'tint' ? v * q + 1 - q : v * q; return Math.round(255 * w ** (1 / 2.2)).toString(16).padStart(2, '0'); }).join(''); }
    let [h, s, l] = hsl(hex), a = 1;
    for (const m of e.children) { const q = at(m, 'val') / 100000; if (m.localName === 'lumMod') l *= q; else if (m.localName === 'lumOff') l += q; else if (m.localName === 'satMod') s = Math.min(1, s * q); else if (m.localName === 'alpha') a = q; }
    const c = unhsl(h, s, Math.min(1, Math.max(0, l))); return a < 1 ? c + Math.round(a * 255).toString(16).padStart(2, '0') : c;
  };
  const urls = {}, picture = async (rel, id) => { const p = rel[id]?.path; if (!p || !zip.file(p)) return null; const ext = p.split('.').pop().toLowerCase(); if (/emf|wmf|tiff?/.test(ext)) { notes.add('Some pictures use an old Windows format and are missing from the PDF.'); return null; }
    return urls[p] ??= `data:image/${ext.replace('jpg', 'jpeg').replace('svg', 'svg+xml')};base64,${await zip.file(p).async('base64')}`; };
  const EMB = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const fillOf = async (pr, rel, ph) => { for (const c of pr?.children || []) {
    if (c.localName === 'noFill') return { none: 1 }; if (c.localName === 'solidFill') return { c: colour(c, ph) };
    if (c.localName === 'gradFill') { const g = deep(c, 'gs'); return { c: colour(g[Math.floor(g.length / 2)], ph) }; }
    if (c.localName === 'pattFill') return { c: colour(kid(c, 'fgClr'), ph) };
    if (c.localName === 'blipFill') return { img: await picture(rel, kid(c, 'blip')?.getAttributeNS(EMB, 'embed')) }; } return null; };
  const phOf = sp => deep(sp, 'ph')[0], same = (d, ph) => { if (!d || !ph) return null; const t = at(ph, 'type') || 'body', i = at(ph, 'idx'); const all = deep(d, 'sp').filter(s => phOf(s));
    const ty = s => at(phOf(s), 'type') || 'body', eq = (a, b) => a === b || /^(ctrTitle|title)$/.test(a) && /^(ctrTitle|title)$/.test(b) || /^(body|subTitle|obj)$/.test(a) && /^(body|subTitle|obj)$/.test(b);
    return (i !== null && all.find(s => at(phOf(s), 'idx') === i)) || all.find(s => ty(s) === t) || all.find(s => eq(ty(s), t)) || null; };
  const bgOf = async () => { for (const [d, r] of [slide, layout, master]) { const b = kid(d?.documentElement, 'cSld', 'bg'); if (!b) continue; const p = kid(b, 'bgPr'); if (p) { const f = await fillOf(p, r); if (f && !f.none) return f; } const ref = kid(b, 'bgRef'); if (ref) return { c: colour(ref) }; } return { c: '#ffffff' }; };
  const back = await bgOf(), out = [];
  if (back.img) out.push(`<img src="${back.img}" style="position:absolute;left:0;top:0;width:${W}px;height:${H}px">`);
  const place = (x, t) => { const f = t || { sx: 1, sy: 1, dx: 0, dy: 0 }, o = kid(x, 'off'), e = kid(x, 'ext'); return o && e ? { x: at(o, 'x') / EMU * f.sx + f.dx, y: at(o, 'y') / EMU * f.sy + f.dy, w: at(e, 'cx') / EMU * f.sx, h: at(e, 'cy') / EMU * f.sy, rot: (at(x, 'rot') || 0) / 60000, fh: at(x, 'flipH') === '1', fv: at(x, 'flipV') === '1' } : null; };
  const pos = b => `position:absolute;box-sizing:border-box;left:${b.x}px;top:${b.y}px;width:${b.w}px;height:${b.h}px;`;
  const lineOf = async (pr, style, rel) => { const ln = kid(pr, 'ln'), ref = kid(style, 'lnRef'); if (kid(ln, 'noFill')) return ''; const f = ln && await fillOf(ln, rel), c = f?.c || (ref && at(ref, 'idx') !== '0' ? colour(ref) : null); return c ? { w: Math.max(0.7, (at(ln, 'w') || 9525) / EMU), c, d: at(kid(ln, 'prstDash'), 'val') } : ''; };

  const text = (body, sp, chain, box, base) => {
    if (!body) return '';
    const ph = phOf(sp), type = at(ph, 'type') || (ph ? 'body' : ''), ms = kid(master[0]?.documentElement, 'txStyles');
    const styles = kid(ms, /title/i.test(type) ? 'titleStyle' : /^(body|subTitle|obj)$/.test(type) ? 'bodyStyle' : 'otherStyle');
    const lists = [kid(body, 'lstStyle'), ...chain.map(s => kid(s, 'txBody', 'lstStyle')), styles].filter(Boolean);
    const bps = [kid(body, 'bodyPr'), ...chain.map(s => kid(s, 'txBody', 'bodyPr'))].filter(Boolean), bp = (k, d) => { for (const b of bps) if (b.hasAttribute(k)) return at(b, k); return d; };
    const ins = ['lIns', 'tIns', 'rIns', 'bIns'].map((k, i) => bp(k, i % 2 ? 45720 : 91440) / EMU), auto = kid(bps[0], 'normAutofit'), k0 = auto?.hasAttribute('fontScale') ? at(auto, 'fontScale') / 100000 : 1;
    const nums = {}; let ps = '';
    for (const p of kids(body, 'p')) {
      const pp = kid(p, 'pPr'), lvl = +(at(pp, 'lvl') || 0), src = [pp, ...lists.map(l => kid(l, `lvl${lvl + 1}pPr`) || null)].filter(Boolean);
      const get = (k, d) => { for (const s of src) if (s.hasAttribute(k)) return at(s, k); return d; };
      const run = (rp, k) => { for (const s of [rp, ...src.map(q => kid(q, 'defRPr'))]) if (s?.hasAttribute(k)) return at(s, k); return null; };
      const css = rp => { const srcs = [rp, ...src.map(q => kid(q, 'defRPr'))].filter(Boolean); let c = null, f = null;
        for (const s of srcs) { if (!c && !(base && styles?.contains(s)) && kid(s, 'solidFill')) c = colour(kid(s, 'solidFill')); if (!f && kid(s, 'latin')) f = face(at(kid(s, 'latin'), 'typeface')); }
        if (rp && kid(rp, 'hlinkClick')) c = '#' + T.hlink;
        const size = (run(rp, 'sz') || 1800) / 75 * k0, bl = +(run(rp, 'baseline') || 0), u = run(rp, 'u'), sk = run(rp, 'strike');
        return `font-size:${bl ? size * 0.65 : size}px;font-family:'${(f || (/title/i.test(type) ? fonts.major : fonts.minor)).replace(/['";<>]/g, '')}';color:${c || base || '#' + (T[at(over, 'tx1') || 'dk1'] || '000000')};` + (run(rp, 'b') === '1' ? 'font-weight:700;' : 'font-weight:400;') + (run(rp, 'i') === '1' ? 'font-style:italic;' : '') + (u && u !== 'none' || sk && sk !== 'noStrike' ? `text-decoration:${u && u !== 'none' ? 'underline ' : ''}${sk && sk !== 'noStrike' ? 'line-through' : ''};` : '') + (bl ? `vertical-align:${bl > 0 ? 'super' : 'sub'};` : '') + (run(rp, 'cap') === 'all' ? 'text-transform:uppercase;' : ''); };
      let inner = '', any = false, first = null;
      for (const r of p.children) {
        if (r.localName === 'r' || r.localName === 'fld') { const t = r.localName === 'fld' && /slidenum/.test(at(r, 'type')) ? String(num) : kid(r, 't')?.textContent || ''; first ??= kid(r, 'rPr'); if (t) any = true; inner += `<span style="${esc(css(kid(r, 'rPr')))}">${esc(t)}</span>`; }
        else if (r.localName === 'br') inner += '<br>';
      }
      const bu = src.map(s => [...s.children].find(c => /^bu(None|Char|AutoNum|Blip)$/.test(c.localName))).find(Boolean), mar = +get('marL', 0) / EMU, ind = +get('indent', 0) / EMU;
      let lead = '';
      if (any && bu && bu.localName !== 'buNone') {
        let t = bu.localName === 'buChar' ? at(bu, 'char') : '•';
        const bf = src.map(s => kid(s, 'buFont')).find(Boolean); if (/wingdings/i.test(at(bf, 'typeface') || '')) t = { '§': '▪', 'Ø': '►', 'ü': '✓', 'q': '□', 'v': '◆', 'à': '→' }[t] || '•';
        if (bu.localName === 'buAutoNum') { const n = nums[lvl] = (nums[lvl] ?? (+(at(bu, 'startAt') || 1) - 1)) + 1; for (const q in nums) if (q > lvl) delete nums[q]; const ty = at(bu, 'type') || ''; const v = /alpha/.test(ty) ? String.fromCharCode((/Uc/.test(ty) ? 64 : 96) + n) : n; t = /ParenBoth/.test(ty) ? `(${v})` : /ParenR/.test(ty) ? `${v})` : /Plain/.test(ty) ? v : `${v}.`; }
        const bc = src.map(s => kid(s, 'buClr')).find(Boolean);
        lead = `<span style="${esc(css(first))};text-decoration:none;font-style:normal;${bc ? `color:${colour(bc)};` : ''}display:inline-block;text-indent:0;min-width:${Math.max(0, -ind)}px">${esc(t)}</span>`;
      } else if (any) delete nums[lvl];
      const sp0 = (n, d) => { const e = src.map(s => kid(s, n)).find(Boolean), c = e?.children[0]; return c ? (c.localName === 'spcPct' ? { pct: at(c, 'val') / 100000 } : { px: at(c, 'val') / 75 }) : d; };
      const ls = sp0('lnSpc', { pct: 1 }), sb = sp0('spcBef', { px: 0 }), sa = sp0('spcAft', { px: 0 }), end = css(first || kid(p, 'endParaRPr')), fs = parseFloat(/font-size:([\d.]+)/.exec(end)[1]);
      const red = auto?.hasAttribute('lnSpcReduction') ? at(auto, 'lnSpcReduction') / 100000 : 0;
      ps += `<p style="margin:${ps ? (sb.px ?? sb.pct * fs) : 0}px 0 ${sa.px ?? sa.pct * fs}px;padding-left:${mar}px;text-indent:${ind}px;text-align:${{ ctr: 'center', r: 'right', just: 'justify' }[get('algn', 'l')] || 'left'};line-height:${ls.px ? ls.px + 'px' : (ls.pct - red) * 1.2};white-space:pre-wrap;${esc(end)}">${lead}${inner || '&nbsp;'}</p>`;
    }
    const anchor = bp('anchor', 't'), wrap = bp('wrap', 'square') !== 'none';
    return `<div ${auto || bps.some(b => kid(b, 'normAutofit')) ? 'data-fit="1"' : ''} style="${pos({ x: 0, y: 0, w: box.w, h: box.h })}display:flex;flex-direction:column;justify-content:${{ ctr: 'center', b: 'flex-end' }[anchor] || 'flex-start'};padding:${ins[1]}px ${ins[2]}px ${ins[3]}px ${ins[0]}px"><div style="${wrap ? '' : 'width:max-content;'}flex:none">${ps}</div></div>`;
  };
  const shapes = async (tree, rel, t, inherited) => {
    for (let s of tree?.children || []) {
      if (s.localName === 'AlternateContent') s = kid(s, 'Fallback')?.children[0] || kid(s, 'Choice')?.children[0]; if (!s) continue;
      if (at(deep(s, 'cNvPr')[0], 'hidden') === '1') continue;
      const ph = s.localName === 'sp' || s.localName === 'pic' ? phOf(s) : null; if (inherited && ph) continue;
      if (s.localName === 'grpSp') {
        const x = kid(s, 'grpSpPr', 'xfrm'), b = place(x, t), co = kid(x, 'chOff'), ce = kid(x, 'chExt');
        if (b && ce) { const sx = b.w / (at(ce, 'cx') / EMU || 1), sy = b.h / (at(ce, 'cy') / EMU || 1); await shapes(s, rel, { sx, sy, dx: b.x - at(co, 'x') / EMU * sx, dy: b.y - at(co, 'y') / EMU * sy }, inherited); } else await shapes(s, rel, t, inherited);
        continue;
      }
      if (s.localName === 'graphicFrame') {
        const b = place(kid(s, 'xfrm'), t), tb = deep(s, 'tbl')[0]; if (!b) continue;
        if (!tb) { notes.add('Charts and diagrams could not be drawn and are missing from the PDF.'); continue; }
        const cols = deep(kid(tb, 'tblGrid'), 'gridCol').map(c => at(c, 'w') / EMU), styled = !!deep(tb, 'tableStyleId')[0], head = at(kid(tb, 'tblPr'), 'firstRow') === '1', band = at(kid(tb, 'tblPr'), 'bandRow') === '1'; let r = '';
        for (const [ri, tr] of kids(tb, 'tr').entries()) { r += `<tr style="height:${at(tr, 'h') / EMU}px">`;
          for (const tc of kids(tr, 'tc')) { if (at(tc, 'hMerge') || at(tc, 'vMerge')) continue; const pr = kid(tc, 'tcPr'), f = await fillOf(pr, rel), hd = styled && head && ri === 0;
            const bg = f?.c || (f?.none ? '' : hd ? '#' + T.accent1 : styled && band && ri % 2 ? tinted(T.accent1, 0.8) : styled ? tinted(T.accent1, 0.9) : ''); let bs = '';
            for (const [e, n] of [['lnL', 'left'], ['lnR', 'right'], ['lnT', 'top'], ['lnB', 'bottom']]) { const l = kid(pr, e), c = l && !kid(l, 'noFill') && (await fillOf(l, rel))?.c; bs += c ? `border-${n}:${Math.max(0.7, (at(l, 'w') || 12700) / EMU)}px solid ${c};` : styled ? `border-${n}:1px solid #fff;` : ''; }
            const body = text(kid(tc, 'txBody'), s, [], { w: 0, h: 0 }, hd ? '#ffffff' : null).replace(/^<div[^>]*><div[^>]*>|<\/div><\/div>$/g, '');
            r += `<td colspan="${at(tc, 'gridSpan') || 1}" rowspan="${at(tc, 'rowSpan') || 1}" style="padding:4.8px 9.6px;vertical-align:${{ ctr: 'middle', b: 'bottom' }[at(pr, 'anchor')] || 'top'};${bg ? `background:${bg};` : ''}${bs}${hd ? 'font-weight:700' : ''}">${body}</td>`; }
          r += '</tr>'; }
        out.push(`<table style="position:absolute;left:${b.x}px;top:${b.y}px;width:${cols.reduce((a, c) => a + c, 0)}px;border-collapse:collapse;table-layout:fixed"><colgroup>${cols.map(c => `<col style="width:${c}px">`).join('')}</colgroup><tbody>${r}</tbody></table>`); continue;
      }
      if (!/^(sp|pic|cxnSp)$/.test(s.localName)) continue;
      const chain = ph && !inherited ? [same(layout[0], ph), null] : []; if (chain.length) chain[1] = same(master[0], chain[0] ? phOf(chain[0]) : ph); const up = chain.filter(Boolean);
      const pr = kid(s, 'spPr'), b = place(kid(pr, 'xfrm'), t) || up.map(u => place(kid(u, 'spPr', 'xfrm'))).find(Boolean); if (!b) continue;
      const turn = b.rot || b.fh && s.localName === 'pic' ? `transform:rotate(${b.rot}deg)` : '';
      if (b.rot) notes.add('Rotated shapes were drawn upright.');
      if (s.localName === 'pic') { const bf = kid(s, 'blipFill'), u = await picture(rel, kid(bf, 'blip')?.getAttributeNS(EMB, 'embed')), cr = kid(bf, 'srcRect'); if (u) out.push(`<img src="${await crop(u, ['l', 't', 'r', 'b'].map(k => (at(cr, k) || 0) / 100000))}" style="${pos(b)}">`); continue; }
      const style = kid(s, 'style'), geo = at(kid(pr, 'prstGeom'), 'prst') || 'rect', ln = await lineOf(pr, style, rel);
      if (s.localName === 'cxnSp' || geo === 'line') { if (ln) out.push(`<svg viewBox="0 0 ${b.w || 1} ${b.h || 1}" preserveAspectRatio="none" style="${pos({ x: b.x - 1, y: b.y - 1, w: Math.max(b.w, 1) + 2, h: Math.max(b.h, 1) + 2 })}overflow:visible"><line x1="0" y1="${b.fv !== b.fh ? b.h : 0}" x2="${b.w}" y2="${b.fv !== b.fh ? 0 : b.h}" stroke="${ln.c}" stroke-width="${ln.w}"/></svg>`); continue; }
      let f = await fillOf(pr, rel); for (const u of up) f ??= await fillOf(kid(u, 'spPr'), [layout[1], master[1]][up.indexOf(u)]); const ref = kid(style, 'fillRef'); if (!f && ref && at(ref, 'idx') !== '0') f = { c: colour(ref) };
      const poly = POLY[geo], rad = geo === 'ellipse' ? '50%' : /^round|flowChartAlternate/.test(geo) ? Math.min(b.w, b.h) * ((+/\d+/.exec(at(deep(pr, 'gd')[0], 'fmla') || '')?.[0] || 16667) / 100000) + 'px' : 0;
      const base = kid(style, 'fontRef') ? colour(kid(style, 'fontRef')) : null, body = text(kid(s, 'txBody'), s, up, b, base);
      if (f?.img) out.push(`<img src="${f.img}" style="${pos(b)}">`);
      if (poly && (f?.c || ln)) out.push(`<svg viewBox="0 0 ${b.w} ${b.h}" style="${pos(b)}"><polygon points="${poly.map(([x, y]) => `${x * b.w},${y * b.h}`).join(' ')}" fill="${f?.c || 'none'}" ${ln ? `stroke="${ln.c}" stroke-width="${ln.w}"` : ''}/></svg>`);
      out.push(`<div style="${pos(b)}${!poly && f?.c ? `background:${f.c};` : ''}${!poly && ln ? `border:${ln.w}px ${/dash/i.test(ln.d) ? 'dashed' : /dot/i.test(ln.d) ? 'dotted' : 'solid'} ${ln.c};` : ''}${rad ? `border-radius:${rad};` : ''}">${body}</div>`);
    }
  };
  const showMaster = at(slide[0].documentElement, 'showMasterSp') !== '0';
  if (showMaster && at(layout[0]?.documentElement, 'showMasterSp') !== '0') await shapes(kid(master[0]?.documentElement, 'cSld', 'spTree'), master[1], null, true);
  if (showMaster) await shapes(kid(layout[0]?.documentElement, 'cSld', 'spTree'), layout[1], null, true);
  await shapes(kid(slide[0].documentElement, 'cSld', 'spTree'), slide[1], null, false);
  return `<div data-bg="${(back.c || '').slice(0, 7)}" style="position:relative;width:${W}px;height:${H}px;overflow:hidden">${out.join('')}</div>`;
}
const POLY = { triangle: [[.5, 0], [1, 1], [0, 1]], rtTriangle: [[0, 0], [1, 1], [0, 1]], diamond: [[.5, 0], [1, .5], [.5, 1], [0, .5]], flowChartDecision: [[.5, 0], [1, .5], [.5, 1], [0, .5]], rightArrow: [[0, .25], [.6, .25], [.6, 0], [1, .5], [.6, 1], [.6, .75], [0, .75]], leftArrow: [[1, .25], [.4, .25], [.4, 0], [0, .5], [.4, 1], [.4, .75], [1, .75]], downArrow: [[.25, 0], [.25, .6], [0, .6], [.5, 1], [1, .6], [.75, .6], [.75, 0]], upArrow: [[.25, 1], [.25, .4], [0, .4], [.5, 0], [1, .4], [.75, .4], [.75, 1]], homePlate: [[0, 0], [.8, 0], [1, .5], [.8, 1], [0, 1]], chevron: [[0, 0], [.75, 0], [1, .5], [.75, 1], [0, 1], [.25, .5]], parallelogram: [[.25, 0], [1, 0], [.75, 1], [0, 1]], trapezoid: [[.2, 0], [.8, 0], [1, 1], [0, 1]], hexagon: [[.2, 0], [.8, 0], [1, .5], [.8, 1], [.2, 1], [0, .5]], pentagon: [[.5, 0], [1, .38], [.81, 1], [.19, 1], [0, .38]] };
async function crop(u, [l, t, r, b]) { if (l + t + r + b < 0.002) return u; const i = new Image(); i.src = u; try { await i.decode(); } catch { return u; } const c = document.createElement('canvas'), w = i.naturalWidth, h = i.naturalHeight; c.width = Math.max(1, w * (1 - l - r)); c.height = Math.max(1, h * (1 - t - b)); c.getContext('2d').drawImage(i, -w * l, -h * t); return c.toDataURL('image/png'); }
function hsl(x) { const [r, g, b] = [0, 2, 4].map(i => parseInt(x.substr(i, 2), 16) / 255), M = Math.max(r, g, b), m = Math.min(r, g, b), l = (M + m) / 2, d = M - m; if (!d) return [0, 0, l]; return [(M === r ? (g - b) / d + (g < b ? 6 : 0) : M === g ? (b - r) / d + 2 : (r - g) / d + 4) / 6, l > .5 ? d / (2 - M - m) : d / (M + m), l]; }
function unhsl(h, s, l) { const f = n => { const k = (n + h * 12) % 12; return Math.round(255 * (l - s * Math.min(l, 1 - l) * Math.max(-1, Math.min(k - 3, 9 - k, 1)))).toString(16).padStart(2, '0'); }; return '#' + f(0) + f(8) + f(4); }

/* ---------- Outlook and other email ---------- */
export async function emailToPdf(file, tell) {
  const buf = await file.arrayBuffer(), u = new Uint8Array(buf); let m; tell('Reading the email');
  if (u[0] === 0xd0 && u[1] === 0xcf) {
    const r = new MsgReader(buf), d = r.getFileData(); if (d.error) throw new Error('This Outlook message could not be read.');
    const list = t => (d.recipients || []).filter(q => (q.recipType || 'to') === t).map(q => q.name && q.smtpAddress && q.name !== q.smtpAddress ? `${q.name} <${q.smtpAddress}>` : q.name || q.smtpAddress || q.email).join('; ');
    const from = d.senderSmtpAddress || (/@/.test(d.senderEmail || '') ? d.senderEmail : '');
    m = { subject: d.subject, from: [d.senderName, from && `<${from}>`].filter(Boolean).join(' '), to: list('to'), cc: list('cc'), date: d.messageDeliveryTime || d.clientSubmitTime || d.creationTime, html: d.bodyHtml || (d.html ? new TextDecoder(d.internetCodepage === 65001 || !d.internetCodepage ? 'utf-8' : 'windows-1252').decode(d.html) : ''), text: d.body,
      files: (d.attachments || []).map(a => { let c = null; try { c = r.getAttachment(a).content; } catch { /* listed by name only */ } return { name: a.fileName || a.name || 'Attachment', cid: a.pidContentId, data: c, type: a.attachMimeTag }; }) };
  } else {
    const d = await new PostalMime().parse(buf), who = a => (a || []).map(q => q.name && q.address ? `${q.name} <${q.address}>` : q.address || q.name).join('; ');
    if (!d.from && !d.subject && !d.html && !d.text) throw new Error('No email was found in this file.');
    m = { subject: d.subject, from: d.from ? who([d.from]) : '', to: who(d.to), cc: who(d.cc), date: d.date, html: d.html, text: d.text, files: (d.attachments || []).map(a => ({ name: a.filename || 'Attachment', cid: a.contentId, data: a.content, type: a.mimeType })) };
  }
  const notes = [], used = new Set(); let html = m.html || '', remote = 0;
  const holder = new DOMParser().parseFromString(DOMPurify.sanitize(html, { WHOLE_DOCUMENT: true, FORBID_TAGS: ['form', 'input', 'button', 'select', 'textarea', 'video', 'audio', 'iframe'], ADD_URI_SAFE_ATTR: [], ALLOW_UNKNOWN_PROTOCOLS: true }), 'text/html');
  for (const i of holder.querySelectorAll('img')) {
    const s = i.getAttribute('src') || '', cid = s.startsWith('cid:') ? decodeURIComponent(s.slice(4)) : null, f = cid && m.files.find(a => (a.cid || '').replace(/[<>]/g, '') === cid);
    i.removeAttribute('srcset');
    if (f?.data) { used.add(f); const b = new Uint8Array(f.data), t = /^image\//.test(f.type || '') ? f.type : b[0] === 0xff ? 'image/jpeg' : b[0] === 0x47 ? 'image/gif' : 'image/png'; let s2 = ''; for (let k = 0; k < b.length; k += 32768) s2 += String.fromCharCode(...b.subarray(k, k + 32768)); i.src = `data:${t};base64,${btoa(s2)}`; }
    else if (!s.startsWith('data:')) { if (/^(https?:)?\/\//.test(s)) remote++; i.remove(); }
  }
  // Nothing may be fetched from the internet while an email is being laid out.
  const css = [...holder.querySelectorAll('style')].map(s => s.textContent.replace(/@import[^;]+;?/gi, '').replace(/url\([^)]*\)/gi, 'none').replace(/(^|[},\s])body\b/gi, '$1.mail')).join('\n');
  holder.querySelectorAll('style,link').forEach(s => s.remove()); holder.querySelectorAll('[style]').forEach(e => { if (/url\(/i.test(e.getAttribute('style'))) e.setAttribute('style', e.getAttribute('style').replace(/url\([^)]*\)/gi, 'none')); }); holder.querySelectorAll('[background]').forEach(e => e.removeAttribute('background'));
  if (remote) notes.push(`${remote} online ${remote === 1 ? 'picture was' : 'pictures were'} left out so the sender is not told you opened the email.`);
  const list = m.files.filter(f => !used.has(f)); if (list.length) notes.push('Attachments are listed by name in the PDF, not included in it.');
  const d = m.date && new Date(m.date), when = d && !isNaN(d) ? d.toLocaleString(undefined, { dateStyle: 'full', timeStyle: 'short' }) : '';
  const inner = holder.body.textContent.trim() || holder.body.querySelector('img') ? holder.body.innerHTML : `<div style="white-space:pre-wrap">${esc(m.text || '')}</div>`;
  const row = (a, b) => b ? `<tr><td style="padding:2px 14px 2px 0;font-weight:700;vertical-align:top;white-space:nowrap">${a}</td><td style="padding:2px 0;overflow-wrap:anywhere">${esc(b)}</td></tr>` : '';
  const W = A4[0], H = A4[1], g = 57, w = W - 2 * g, st = makeStage(w);
  try {
    st.stage.innerHTML = `<style>${css.replace(/<\//g, '')}</style><div style="position:relative;width:${w}px"><div style="font:700 24px Calibri;margin:0 0 12px;overflow-wrap:anywhere">${esc(m.subject || '(No subject)')}</div><table style="border-collapse:collapse;font:14px Calibri"><tbody>${row('From', m.from)}${row('To', m.to)}${row('Cc', m.cc)}${row('Date', when)}${row('Attachments', list.map(f => f.name).join(', '))}</tbody></table><div style="border-bottom:1px solid #999;margin:12px 0 16px;height:0"></div><div class="mail" style="overflow-wrap:break-word">${inner}</div></div>`;
    const root = st.stage.lastElementChild; await settleFonts(st.stage, 'sans'); writeOutCounters(st.stage); listMarks(root); await settleFonts(st.stage, 'sans');
    const c = collect(root, false), full = Math.max(w, ...c.items.map(i => (i.x || 0) + (i.w || 0))), scale = Math.min(1, w / full), pdf = await new PdfWriter().start(); let n = 0;
    for (const [a, b] of slices(c, (H - 2 * g) / scale)) { pdf.page(W, H); await pdf.draw(c, g, g, a, b, scale); tell(`Writing page ${++n}`); }
    return done(pdf, file, n, notes);
  } finally { st.remove(); }
}
function listMarks(root) { for (const li of root.querySelectorAll('li')) { const cs = getComputedStyle(li); if (cs.listStyleType === 'none') continue; const ol = li.parentElement?.tagName === 'OL', i = [...li.parentElement.children].filter(q => q.tagName === 'LI').indexOf(li) + (+li.parentElement.getAttribute('start') || 1), s = document.createElement('span'); s.textContent = ol ? `${i}.` : '•'; s.style.cssText = 'position:absolute;left:-1.5em;width:1.2em;text-align:right;text-indent:0'; li.style.position = 'relative'; li.style.listStyle = 'none'; li.prepend(s); } }

async function done(pdf, file, pages, notes) {
  if (pdf.pictures) notes.push('Some characters, such as Chinese letters or emoji, are drawn as pictures. They look right but cannot be selected or searched.');
  return { blob: await pdf.finish(file.name.replace(/\.[^.]+$/, '')), pages, notes, ext: 'pdf' };
}
