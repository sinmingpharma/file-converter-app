// Photos: several become one PDF the right way up, the backup address is remembered, and the share sheet gets the file.
import { chromium, devices } from 'playwright-core'; import http from 'http'; import fs from 'fs'; import path from 'path'; import assert from 'assert';
const T = { html: 'text/html', js: 'text/javascript', css: 'text/css', webmanifest: 'application/manifest+json', png: 'image/png' };
const srv = http.createServer((q, r) => fs.readFile(path.join('app', new URL(q.url, 'http://x').pathname.replace(/\/$/, '/index.html')), (e, b) => { r.writeHead(e ? 404 : 200, { 'content-type': T[q.url.split('.').pop()] || (q.url.endsWith('/') ? 'text/html' : 'application/octet-stream') }); r.end(b); })).listen(0);
fs.mkdirSync('test/v', { recursive: true }); fs.mkdirSync('test/out', { recursive: true });
const b = await chromium.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome' }), c = await b.newContext({ ...devices['iPhone 13'], defaultBrowserType: undefined, acceptDownloads: true }), p = await c.newPage(), errs = []; p.setDefaultTimeout(20000); p.on('pageerror', e => errs.push(e.message));
await p.addInitScript(() => { navigator.canShare = () => true; navigator.share = async d => { window.shared = { name: d.files[0].name, type: d.files[0].type, size: d.files[0].size }; }; Object.defineProperty(navigator, 'clipboard', { value: { writeText: async t => { window.copied = t; } } }); });
await p.goto(`http://localhost:${srv.address().port}/`); await p.evaluate(() => navigator.serviceWorker.ready); await p.waitForFunction(() => navigator.serviceWorker.controller); await p.screenshot({ path: 'test/v/ph1.png', fullPage: true });
await c.setOffline(true); await p.reload();
const [fc] = await Promise.all([p.waitForEvent('filechooser'), p.click('#snap')]); await fc.setFiles('test/in/turned.jpg');
const [g] = await Promise.all([p.waitForEvent('filechooser'), p.click('#gallery')]); assert(g.isMultiple()); await g.setFiles(['test/in/wide.jpg', 'test/in/pic.png']); assert.equal(await p.locator('#shots li').count(), 3);
await p.click('#shots li:nth-child(3) button'); assert.equal(await p.textContent('#fname'), '2 photos'); await p.screenshot({ path: 'test/v/ph2.png', fullPage: true });
await p.click('#go'); await p.waitForSelector('#out:not([hidden])'); assert.equal(await p.textContent('#rh'), 'Ready'); assert.match(await p.textContent('#stat'), /2 pages/);
const [d] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); await d.saveAs('test/out/photos.pdf'); assert.match(d.suggestedFilename(), /^Photo \d{4}-\d\d-\d\d .*\.pdf$/);
await p.click('#mail'); await p.screenshot({ path: 'test/v/ph3.png', fullPage: true }); await p.fill('#addr', 'backup@example.com'); await p.click('#mailset button'); assert.equal(await p.evaluate(() => window.shared), undefined);
await p.click('#mail'); const s = await p.evaluate(() => [window.shared, window.copied]); assert.equal(s[1], 'backup@example.com'); assert.equal(s[0].type, 'application/pdf'); assert(s[0].size > 5000); await p.screenshot({ path: 'test/v/ph4.png', fullPage: true });
assert.equal(await p.evaluate(() => document.documentElement.scrollWidth - innerWidth), 0);
await p.click('#again'); assert.equal(await p.textContent('#fname'), 'Choose a file'); assert(await p.isHidden('#shots'));
// The address survives closing the app, and a bad picture is refused clearly.
await p.reload(); await p.setInputFiles('#file', 'test/in/report.docx'); await p.click('#go'); await p.waitForSelector('#out:not([hidden])'); assert.equal(await p.textContent('#mailto'), 'backup@example.com');
await p.setInputFiles('#file', { name: 'bad.jpg', mimeType: 'image/jpeg', buffer: Buffer.from('no') }); await p.click('#go'); await p.waitForSelector('#out:not([hidden])'); assert.match(await p.textContent('#stat'), /could not be opened as a photo/); assert(await p.isHidden('#mail'));
assert.deepEqual(errs, []); console.log('photos ok'); await b.close(); srv.close(); srv.closeAllConnections();
