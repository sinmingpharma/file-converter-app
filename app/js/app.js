const $ = id => document.getElementById(id);
const KINDS = {
  word: { name: 'Word', ext: /\.docx$/i, to: ['pdf'] }, excel: { name: 'Excel', ext: /\.xlsx$/i, to: ['pdf'] },
  powerpoint: { name: 'PowerPoint', ext: /\.pptx$/i, to: ['pdf'] }, email: { name: 'Email', ext: /\.(msg|eml)$/i, to: ['pdf'] },
  pdf: { name: 'PDF', ext: /\.pdf$/i, to: ['word', 'excel', 'powerpoint'] },
};
const NEEDS = {
  'word>pdf': ['pdf-lib.min.js', 'fontkit.umd.min.js', 'jszip.min.js', 'docx-preview.min.js'],
  'excel>pdf': ['pdf-lib.min.js', 'fontkit.umd.min.js', 'jszip.min.js', 'exceljs.min.js', 'mail-and-numbers.min.js'],
  'powerpoint>pdf': ['pdf-lib.min.js', 'fontkit.umd.min.js', 'jszip.min.js', 'purify.min.js'],
  'email>pdf': ['pdf-lib.min.js', 'fontkit.umd.min.js', 'purify.min.js', 'mail-and-numbers.min.js'],
  'pdf>word': ['docx.min.js'], 'pdf>excel': ['exceljs.min.js'], 'pdf>powerpoint': ['jszip.min.js', 'pptxgen.min.js'],
};
const loaded = {};
function script(name) {
  return loaded[name] ??= new Promise((ok, no) => {
    const s = document.createElement('script'); s.src = 'vendor/' + name;
    s.onload = () => { if (name === 'docx.min.js') { globalThis.docx_ = globalThis.docx; } ok(); };
    s.onerror = () => { delete loaded[name]; s.remove(); no(new Error('Part of the app could not be loaded. Check your connection and try again.')); };
    document.head.append(s);
  });
}
export async function convert(file, from, to, tell = () => {}) {
  tell('Getting ready');
  for (const n of NEEDS[`${from}>${to}`]) {
    // Both Word libraries call themselves "docx", so put the right one back before use.
    await script(n); if (n === 'docx-preview.min.js') globalThis.docxView ??= globalThis.docx;
  }
  if (from === 'pdf') { const m = await import('./from-pdf.js'); return { word: m.pdfToWord, excel: m.pdfToExcel, powerpoint: m.pdfToPowerpoint }[to](file, tell); }
  if (from === 'word') globalThis.docx = globalThis.docxView;
  const m = await import('./to-pdf.js'); return { word: m.wordToPdf, excel: m.excelToPdf, powerpoint: m.powerpointToPdf, email: m.emailToPdf }[from](file, tell);
}

let file, from, result, busy = false;
const bytes = n => n < 1e6 ? `${Math.max(1, Math.round(n / 1e3))} KB` : `${(n / 1e6).toFixed(1)} MB`;
function choose(f) {
  if (!f || busy) return; file = f; result = null; $('s3').hidden = true; $('notes').textContent = '';
  from = Object.keys(KINDS).find(k => KINDS[k].ext.test(f.name));
  $('fname').textContent = f.name;
  if (!from) {
    const old = /\.(doc|xls|ppt)$/i.test(f.name); $('finfo').textContent = old ? 'This is an older Office format. Open it in Office or Google Drive, save it as a newer file (.docx, .xlsx or .pptx), then choose that one.' : 'This kind of file cannot be converted. Choose a Word, Excel, PowerPoint, email or PDF file.';
    $('s2').hidden = true; delete $('map').dataset.on; return;
  }
  $('finfo').textContent = `${KINDS[from].name}, ${bytes(f.size)}. Tap to change.`;
  $('to').innerHTML = KINDS[from].to.map((k, i) => `<label style="--k:var(--${k})"><input type="radio" name="to" id="to-${k}" value="${k}" ${i ? '' : 'checked'}><span>${KINDS[k].name}</span></label>`).join('');
  $('s2').hidden = false; colour();
}
const target = () => document.querySelector('#to input:checked')?.value;
function colour() {
  const t = target(), other = from === 'pdf' ? t : from; $('map').dataset.on = '1';
  document.querySelectorAll('#map path').forEach(p => p.classList.toggle('on', p.classList.contains('pdf') || p.classList.contains(other)));
  $('s1').style.setProperty('--c', `var(--${from})`); $('s2').style.setProperty('--c', `var(--${t})`); $('bar').firstElementChild.style.background = `var(--${t})`;
}
$('to').addEventListener('change', () => { if (busy) return; colour(); $('s3').hidden = true; });
$('file').addEventListener('change', e => { choose(e.target.files[0]); e.target.value = ''; });
for (const [ev, on] of [['dragover', 1], ['dragleave', 0], ['drop', 0]]) $('pick').addEventListener(ev, e => { e.preventDefault(); $('pick').classList.toggle('over', !!on); if (ev === 'drop') choose(e.dataTransfer.files[0]); });

const downloads = globalThis.claude?.use ? claude.use('downloads').catch(() => null) : null;
$('go').addEventListener('click', async () => {
  if (busy || !file) return; busy = true; $('go').disabled = $('file').disabled = true; document.querySelectorAll('#to input').forEach(i => i.disabled = true);
  const to = target(); $('s3').hidden = false; $('out').hidden = true; $('bar').hidden = false; $('notes').textContent = ''; $('rh').textContent = 'Converting';
  $('s3').scrollIntoView({ behavior: matchMedia('(prefers-reduced-motion:reduce)').matches ? 'auto' : 'smooth', block: 'nearest' });
  try {
    await new Promise(r => setTimeout(r, 30));
    const r = await convert(file, from, to, t => $('stat').textContent = t); const name = file.name.replace(/\.[^.]+$/, '') + '.' + r.ext;
    result = new File([r.blob], name, { type: r.blob.type }); $('rh').textContent = 'Ready';
    $('stat').textContent = `${name}, ${r.pages} ${from === 'powerpoint' ? 'slide' : 'page'}${r.pages === 1 ? '' : 's'}, ${bytes(result.size)}`;
    for (const n of r.notes) { const li = document.createElement('li'); li.textContent = n; $('notes').append(li); }
    let share = false; try { share = !downloads && !!navigator.canShare?.({ files: [result] }); } catch { /* not offered */ }
    $('share').hidden = !share; $('save').hidden = false; $('out').hidden = false;
  } catch (e) {
    console.error(e); $('rh').textContent = 'That did not work';
    $('stat').textContent = /^[A-Z][^\n]*[.]$/.test(e?.message || '') ? e.message : 'Something in this file could not be converted. Try saving it again in its own app, then retry.';
    $('save').hidden = $('share').hidden = true; $('out').hidden = false;
  } finally { busy = false; $('go').disabled = $('file').disabled = false; document.querySelectorAll('#to input').forEach(i => i.disabled = false); $('bar').hidden = true; $('rh').focus({ preventScroll: true }); $('s3').scrollIntoView({ block: 'nearest' }); }
});
$('save').addEventListener('click', async () => {
  if (!result) return;
  if (downloads) {
    const d = await downloads; if (!d) { $('stat').textContent = 'Saving is not available in this view. Open the app from its own link and try again.'; return; }
    try { await d.save({ filename: result.name, data: result }); $('stat').textContent = `${result.name} was handed to your phone to save.`; } catch (e) { $('stat').textContent = /unavailable|not_enabled|not_granted|disabled/.test(e?.code || '') ? 'This app cannot save files here. Open the link in Safari or Chrome instead and try again.' : 'The file was not saved. Tap Save file to try again.'; console.warn(e); }
    return;
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(result); a.download = result.name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
});
$('share').addEventListener('click', () => navigator.share({ files: [result] }).catch(() => {}));
$('again').addEventListener('click', () => { $('file').click(); });

if (!downloads && 'serviceWorker' in navigator && isSecureContext) navigator.serviceWorker.register('sw.js').catch(() => {});
