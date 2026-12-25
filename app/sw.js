// Keeps the whole app on the phone so that it also works with no connection.
const V = 'converter-4';
const FONTS = ['sans', 'serif', 'mono', 'carlito', 'caladea'].flatMap(f => ['Regular', 'Bold', 'Italic', 'BoldItalic'].map(s => `fonts/${f}-${s}.ttf`));
const FILES = ['./', 'style.css', 'manifest.webmanifest', 'icon-180.png', 'icon-192.png', 'icon-512.png', 'fonts/figtree.woff2', 'js/app.js', 'js/dom2pdf.js', 'js/pictures.js', 'js/to-pdf.js', 'js/from-pdf.js', 'js/photos.js',
  ...['pdf-lib.min.js', 'fontkit.umd.min.js', 'jszip.min.js', 'docx-preview.min.js', 'docx.min.js', 'exceljs.min.js', 'mail-and-numbers.min.js', 'purify.min.js', 'pptxgen.min.js', 'pdf.min.js', 'pdf.worker.min.js', 'pdf-data.json'].map(f => 'vendor/' + f), ...FONTS];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== V).map(n => caches.delete(n)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => { if (e.request.method === 'GET' && new URL(e.request.url).origin === location.origin) e.respondWith(caches.match(e.request, { ignoreSearch: true }).then(r => r || fetch(e.request))); });
