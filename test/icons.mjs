// Draws the app icons from test/icon.svg.
import { chromium } from 'playwright-core'; import fs from 'fs';
const b = await chromium.launch({ executablePath: '/usr/bin/google-chrome' }), font = fs.readFileSync('app/fonts/figtree.woff2').toString('base64');
for (const s of [180, 192, 512]) { const p = await b.newPage({ viewport: { width: s, height: s } }); await p.setContent(`<style>@font-face{font-family:Figtree;src:url(data:font/woff2;base64,${font});font-weight:300 900}body{margin:0}svg{display:block;width:100vw}</style>${fs.readFileSync('test/icon.svg', 'utf8')}`); await p.evaluate(() => document.fonts.load('800 20px Figtree', 'PDF')); await p.screenshot({ path: `app/icon-${s}.png` }); }
await b.close();
