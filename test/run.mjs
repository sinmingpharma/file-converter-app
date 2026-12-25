// Drives the real app in a phone-sized browser: picks each file, converts it and checks the result.
import { chromium, devices } from 'playwright-core'; import http from 'http'; import fs from 'fs'; import path from 'path';
const T = { html: 'text/html', js: 'text/javascript', css: 'text/css', json: 'application/json', ttf: 'font/ttf', woff2: 'font/woff2', png: 'image/png', webmanifest: 'application/manifest+json' };
const srv = http.createServer((q, r) => { const f = path.join('app', decodeURIComponent(new URL(q.url, 'http://x').pathname).replace(/\/$/, '/index.html')); fs.readFile(f, (e, b) => e ? (r.writeHead(404), r.end()) : (r.writeHead(200, { 'content-type': T[f.split('.').pop()] || 'application/octet-stream' }), r.end(b))); }).listen(0);
const url = `http://localhost:${srv.address().port}/`, br = await chromium.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome' });
fs.mkdirSync('test/out', { recursive: true });
const jobs = [['report.docx'], ['sales.xlsx'], ['deck.pptx'], ['mail.eml'], ...['report', 'sales', 'deck'].flatMap(n => ['word', 'excel', 'powerpoint'].map(t => [`lo/${n}.pdf`, t]))].filter(j => !process.argv[2] || j.join(' ').includes(process.argv[2]));
// `expect` runs awkward files: a third value is the refusal the person should see.
if (process.argv[2] === 'expect') jobs.splice(0, 99, ['scan.pdf', 'word'], ['scan.pdf', 'powerpoint'], ['columns.pdf', 'word'], ['mixed.docx'], ['long.xlsx'], ['scan.pdf', 'excel', 'no text'], ['locked.pdf', 'word', 'password'], ['fake.pdf', 'word', 'could not be opened'], ['broken.docx', '', 'could not be opened'], ['empty.xlsx', '', 'no visible content']);
else if (process.argv[3]) jobs.splice(0, 99, ...process.argv.slice(3).map(a => a.split(':')));
let bad = 0;
await Promise.all([0, 1, 2].map(async w => { for (let j; (j = jobs.shift());) {
  const c = await br.newContext({ ...devices['iPhone 13'], defaultBrowserType: undefined, acceptDownloads: true }), p = await c.newPage(), errs = [], outside = []; p.on('pageerror', e => errs.push(e.stack)); p.on('console', m => m.type() === 'error' && errs.push(m.text())); p.on('request', q => { if (!q.url().startsWith(url) && !/^(data|blob):/.test(q.url())) outside.push(q.url()); });
  p.setDefaultTimeout(15000); await p.goto(url); await p.setInputFiles('#file', 'test/in/' + j[0]); if (j[1]) await p.check('#to-' + j[1], { force: true });
  const t0 = Date.now(); await p.click('#go').catch(async e => { console.log(errs, await p.textContent('#finfo')); throw e; }); await p.waitForSelector('#out:not([hidden])', { timeout: 60000 });
  const h = await p.textContent('#rh'), st = await p.textContent('#stat'), notes = await p.$$eval('#notes li', a => a.map(e => e.textContent)); let name = '';
  if (j[2]) { if (h === 'Ready' || !st.includes(j[2])) bad++; else { console.log('ok   refused', j[0], j[1]); await c.close(); continue; } }
  if (h === 'Ready') { const [d] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); name = 'test/out/' + d.suggestedFilename(); await d.saveAs(name); } else bad++;
  if (outside.length || errs.length) bad++;
  console.log(h === 'Ready' ? 'ok  ' : 'FAIL', j.join(' > '), Date.now() - t0 + 'ms', st, notes.join(' | '), errs.slice(0, 2).join('\n'), outside.join(' ')); await c.close();
} })); await br.close(); srv.close(); process.exit(bad ? 1 : 0);
