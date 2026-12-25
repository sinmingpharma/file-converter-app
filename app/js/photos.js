// Photos to PDF: one page each, turned the right way up and fitted to A4.
import { blobBytes } from './pictures.js';
const LONG = 2400, A4 = [595.28, 841.89], EDGE = 18;
async function open(file) {
  const url = URL.createObjectURL(file), i = new Image(); i.src = url;
  try { await i.decode(); return i; } catch { throw new Error(`The picture ${file.name} could not be opened as a photo. Try a JPG or PNG picture.`); } finally { URL.revokeObjectURL(url); }
}
export async function photosToPdf(files, tell) {
  const pdf = await PDFLib.PDFDocument.create(), c = document.createElement('canvas'), x = c.getContext('2d'); pdf.setCreator('File Converter');
  for (const [n, f] of files.entries()) {
    tell(files.length > 1 ? `Photo ${n + 1} of ${files.length}` : 'Reading the photo');
    const i = await open(f), k = Math.min(1, LONG / Math.max(i.naturalWidth, i.naturalHeight));
    c.width = Math.max(1, Math.round(i.naturalWidth * k)); c.height = Math.max(1, Math.round(i.naturalHeight * k));
    x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(i, 0, 0, c.width, c.height);
    const size = c.width > c.height ? [A4[1], A4[0]] : A4, s = Math.min((size[0] - 2 * EDGE) / c.width, (size[1] - 2 * EDGE) / c.height), w = c.width * s, h = c.height * s;
    pdf.addPage(size).drawImage(await pdf.embedJpg(await blobBytes(c, 'image/jpeg', 0.85)), { x: (size[0] - w) / 2, y: (size[1] - h) / 2, width: w, height: h });
  }
  c.width = c.height = 0; // gives the memory back on phones
  return { blob: new Blob([await pdf.save()], { type: 'application/pdf' }), ext: 'pdf', pages: files.length, notes: [] };
}
