// After one visit the app must open and convert with the network off. Also takes screenshots.
import { chromium, devices } from 'playwright-core'; import http from 'http'; import fs from 'fs'; import path from 'path';
fs.mkdirSync('test/v', { recursive: true });
const T = { html: 'text/html', js: 'text/javascript', css: 'text/css', json: 'application/json', webmanifest: 'application/manifest+json', png: 'image/png' };
const srv = http.createServer((q, r) => fs.readFile(path.join('app', new URL(q.url, 'http://x').pathname.replace(/\/$/, '/index.html')), (e, b) => { r.writeHead(e ? 404 : 200, { 'content-type': T[q.url.split('.').pop()] || (q.url.endsWith('/') ? 'text/html' : 'application/octet-stream') }); r.end(b); })).listen(0);
const b = await chromium.launch({ executablePath: '/usr/bin/google-chrome' }), c = await b.newContext({ ...devices['iPhone 13'], defaultBrowserType: undefined }), p = await c.newPage(); p.setDefaultTimeout(20000);
await p.goto(`http://localhost:${srv.address().port}/`); await p.evaluate(() => navigator.serviceWorker.ready); await p.waitForFunction(() => navigator.serviceWorker.controller); await p.screenshot({ path: 'test/v/ui1.png' });
await c.setOffline(true); srv.close(); srv.closeAllConnections(); await p.reload(); 
let ok = true;
for (const [f, t] of [['mail.eml'], ['report.docx'], ['sales.xlsx'], ['deck.pptx'], ['lo/sales.pdf', 'word'], ['lo/sales.pdf', 'excel'], ['lo/sales.pdf', 'powerpoint']]) {
  await p.setInputFiles('#file', 'test/in/' + f); if (t) await p.check('#to-' + t, { force: true }); if (t === 'word') await p.screenshot({ path: 'test/v/ui2.png', fullPage: true });
  await p.click('#go'); await p.waitForSelector('#out:not([hidden])'); const h = await p.textContent('#rh'); ok &&= h === 'Ready'; console.log('offline', f, t || 'pdf', h, await p.textContent('#stat'));
}
await p.screenshot({ path: 'test/v/ui3.png', fullPage: true }); const w = await p.evaluate(() => document.documentElement.scrollWidth - innerWidth); console.log('sideways overflow', w);
await p.emulateMedia({ colorScheme: 'dark' }); await p.screenshot({ path: 'test/v/ui4.png', fullPage: true }); await b.close(); process.exit(ok && w <= 0 ? 0 : 1);
