// Runs the app inside a locked-down frame, as on claude.ai, with a stand-in for its save feature.
import { chromium, devices } from 'playwright-core'; import http from 'http'; import fs from 'fs'; import path from 'path';
const T = { html: 'text/html', js: 'text/javascript', css: 'text/css', json: 'application/json', ttf: 'font/ttf', woff2: 'font/woff2', png: 'image/png' };
const srv = http.createServer((q, r) => { const u = new URL(q.url, 'http://x').pathname, H = { 'access-control-allow-origin': '*' };
  if (u === '/host') { r.writeHead(200, { 'content-type': 'text/html' }); return r.end('<body style="margin:0"><iframe src="/" sandbox="allow-scripts" style="border:0;width:100vw;height:98vh">'); }
  fs.readFile(path.join('app', u === '/' ? 'index.html' : u), (e, b) => { if (e) { r.writeHead(404, H); return r.end(); } if (u === '/') { b = String(b).replace('<head>', '<head><script>window.claude={use:async()=>({save:async f=>{window.saved=[f.filename,f.data.size]}})}</script>'); H['content-security-policy'] = "default-src 'self' data: blob: 'unsafe-inline' 'unsafe-eval'; connect-src 'self'; worker-src 'self' blob:"; } r.writeHead(200, { ...H, 'content-type': T[u === '/' ? 'html' : u.split('.').pop()] || 'application/octet-stream' }); r.end(b); }); }).listen(0);
const b = await chromium.launch({ executablePath: '/usr/bin/google-chrome' }); let bad = 0;
await Promise.all([['report.docx'], ['sales.xlsx'], ['deck.pptx'], ['mail.eml'], ['lo/report.pdf', 'word'], ['lo/sales.pdf', 'excel'], ['lo/deck.pdf', 'powerpoint']].map(async ([f, t]) => {
  const c = await b.newContext({ ...devices['iPhone 13'], defaultBrowserType: undefined }), p = await c.newPage(), log = []; p.on('console', m => log.push(m.text())); p.on('pageerror', e => log.push(e.message)); p.setDefaultTimeout(30000);
  await p.goto(`http://localhost:${srv.address().port}/host`); const w = p.frames()[1]; await w.waitForLoadState(); await w.setInputFiles('#file', 'test/in/' + f); if (t) await w.check('#to-' + t, { force: true });
  await w.click('#go'); await w.waitForSelector('#out:not([hidden])'); const h = await w.textContent('#rh'); if (h === 'Ready') { await w.click('#save'); await w.waitForFunction(() => window.saved); } else bad++;
  console.log('framed', f, h, JSON.stringify(await w.evaluate(() => window.saved)), await w.textContent('#stat'), [...new Set(log)].slice(0, 3).join(' | ').slice(0, 500)); await c.close(); }));
await b.close(); srv.close(); process.exit(bad ? 1 : 0);
