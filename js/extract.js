// PDF -> Word, Excel, PowerPoint, text. Rebuilds lines, paragraphs, columns and tables from letter positions.
import { need, asset, getPdfjs, renderPage, canvasBytes, toBlob, el, tick, fontSet, covers, upright, decodeImage } from './lib.js';

const BULLET = /^([•▪○●◦■□➢✓–\-*·]|\(?(\d{1,3}|[a-zA-Z]|[ivx]{1,5})[.)])$/;
const styleOf = font => {
  const raw = (font?.name || '').replace(/^[A-Z]{6}\+/, '');
  const family = raw.split(/[-,]/)[0].replace(/(PS)?MT$|PS$/, '').replace(/(Bold|Italic|Oblique|Regular)+$/, '').replace(/([a-z])([A-Z])/g, '$1 $2').trim();
  return {
    bold: !!font?.bold || /bold|black|heavy|semibd|demi/i.test(raw), italic: !!font?.italic || /italic|oblique/i.test(raw),
    font: /^(Helvetica|Arimo|Liberation ?Sans|g_|[A-Z]?\d|$)/i.test(family) ? 'Arial' : /^(Times|Tinos|Liberation ?Serif|Nimbus ?Rom)/i.test(family) ? 'Times New Roman' : /^Carlito/i.test(family) ? 'Calibri' : family,
  };
};

// Pieces of text with position, in points from the top left of the page as seen.
export async function pageItems(page) {
  const { Util } = await getPdfjs(), vp = page.getViewport({ scale: 1 });
  const ops = await page.getOperatorList(); // also loads the fonts
  const content = await page.getTextContent(), fonts = {}, items = [];
  for (const i of content.items) {
    if (!i.str || !i.str.trim()) continue;
    const [a, b, c, d, x, y] = Util.transform(vp.transform, i.transform);
    if (Math.abs(b) > Math.abs(a) * .1) continue; // sideways text, usually stamps
    const f = fonts[i.fontName] ??= styleOf(page.commonObjs.has(i.fontName) ? page.commonObjs.get(i.fontName) : null);
    items.push({ str: i.str, x, y, w: i.width, size: Math.hypot(c, d), ...f });
  }
  return { items, ops, width: vp.width, height: vp.height, vp };
}

const segText = s => s.runs.map(r => r.str).join('');
function segments(items) {
  const lines = [];
  for (const i of [...items].sort((a, b) => a.y - b.y || a.x - b.x)) {
    let l = null;
    for (let k = lines.length - 1; k >= Math.max(0, lines.length - 6); k--) if (Math.abs(lines[k].y - i.y) < Math.min(lines[k].size, i.size) * .4) { l = lines[k]; break; }
    if (l) l.items.push(i); else lines.push({ y: i.y, size: i.size, items: [i] });
  }
  const out = [];
  for (const l of lines) {
    let s = null;
    for (const i of l.items.sort((a, b) => a.x - b.x)) {
      const gap = s ? i.x - s.x2 : 0;
      if (s && gap < -s.size * .5 && s.runs.at(-1).str === i.str) continue; // fake bold: same word drawn twice
      const marker = s && BULLET.test(segText(s).trim()) && gap < i.size * 4;
      if (!s || (gap > i.size * 1.1 && !marker)) out.push(s = { x: i.x, x2: i.x + i.w, y: l.y, size: i.size, runs: [], list: false });
      else if ((gap > i.size * .16 || marker) && !/\s$/.test(segText(s)) && !/^\s/.test(i.str)) s.runs.at(-1).str += ' ';
      if (marker) s.list = true;
      const p = s.runs.at(-1);
      if (p && p.bold === i.bold && p.italic === i.italic && p.font === i.font && Math.abs(p.size - i.size) < .6) p.str += i.str;
      else s.runs.push({ str: i.str, bold: i.bold, italic: i.italic, font: i.font, size: i.size });
      s.x2 = Math.max(s.x2, i.x + i.w); s.size = Math.max(s.size, i.size);
    }
  }
  return out;
}

// Two newspaper-style columns? Returns groups of segments in reading order.
function readingOrder(segs, W) {
  let best = null;
  for (let g = W * .35; g <= W * .65; g += 4) {
    const L = segs.filter(s => s.x2 <= g), R = segs.filter(s => s.x >= g), cross = segs.length - L.length - R.length;
    if (L.length < 8 || R.length < 8 || cross > segs.length * .2) continue;
    const avg = a => a.reduce((t, s) => t + s.x2 - s.x, 0) / a.length;
    if (avg(L) < W * .24 || avg(R) < W * .24) continue;
    if (!best || cross < best.cross) best = { g, cross };
  }
  if (!best) return [segs];
  const groups = []; let L = [], R = [];
  const flush = () => { if (L.length) groups.push(L); if (R.length) groups.push(R); L = []; R = []; };
  let full = null;
  for (const s of segs) {
    if (s.x < best.g && s.x2 > best.g) { flush(); if (!full) groups.push(full = []); full.push(s); }
    else { full = null; (s.x2 <= best.g ? L : R).push(s); }
  }
  flush();
  return groups;
}
function toLines(segs) {
  const lines = [];
  for (const s of segs) { const l = lines.at(-1); if (l && Math.abs(l.y - s.y) < 1) l.segs.push(s); else lines.push({ y: s.y, segs: [s] }); }
  return lines;
}
function tableFrom(lines) {
  const most = Math.max(...lines.map(l => l.segs.length)), cols = [];
  for (const s of lines.filter(l => l.segs.length >= most * .6).flatMap(l => l.segs).sort((a, b) => a.x - b.x)) {
    const c = cols.at(-1);
    if (c && s.x < c[1] - 1) c[1] = Math.max(c[1], s.x2); else cols.push([s.x, s.x2]);
  }
  if (cols.length < 2) return null;
  const rows = [];
  for (const l of lines) {
    const row = cols.map(() => null);
    for (const s of l.segs) {
      let k = 0, score = -Infinity;
      cols.forEach(([a, b], i) => { const o = Math.min(b, s.x2) - Math.max(a, s.x); if (o > score + .01) { score = o; k = i; } });
      row[k] = row[k] ? { ...row[k], x2: s.x2, runs: [...row[k].runs, { ...s.runs[0], str: ' ' }, ...s.runs] } : s;
    }
    const prev = rows.at(-1);
    if (prev && l.segs.length === 1 && !row[0] && l.y - prev.y < l.segs[0].size * 1.45) { // a cell that wraps to a second line
      const k = row.findIndex(Boolean), s = row[k];
      prev.cells[k] = prev.cells[k] ? { ...prev.cells[k], runs: [...prev.cells[k].runs, { ...s.runs[0], str: ' ' }, ...s.runs] } : s;
      prev.y = l.y;
    } else rows.push({ y: l.y, cells: row });
  }
  return { type: 'table', y: lines[0].y - lines[0].segs[0].size, cols, rows: rows.map(r => r.cells) };
}

// -> [{type:'para'|'table', ...}] in reading order
export function layout(items, W) {
  const blocks = [];
  for (const group of readingOrder(segments(items), W)) {
    const lines = toLines(group);
    const left = Math.min(...group.map(s => s.x)), right = Math.max(...group.map(s => s.x2)), width = right - left;
    let para = null;
    for (let i = 0; i < lines.length; i++) {
      if (lines[i].segs.length > 1) {
        let j = i + 1, multi = 1;
        for (; j < lines.length; j++) {
          const l = lines[j], gap = l.y - lines[j - 1].y, s = l.segs[0];
          if (gap > s.size * 4) break;
          if (l.segs.length > 1) multi++;
          else if (!(gap < s.size * 1.45 && s.x > left + width * .08)) { // one lone cell, then more rows?
            if (lines[j + 1]?.segs.length > 1 && s.x2 - s.x < width * .4 && gap < s.size * 2.6) continue;
            break;
          }
        }
        const t = multi > 1 && tableFrom(lines.slice(i, j));
        if (t) { blocks.push(t); i = j - 1; para = null; continue; }
      }
      const l = lines[i], s = l.segs[0], x = s.x, x2 = l.segs.at(-1).x2, prev = para?.lines.at(-1);
      const runs = l.segs.flatMap((g, k) => k ? [{ ...g.runs[0], str: '\t' }, ...g.runs] : g.runs);
      const centred = x - left > width * .06 && Math.abs((x + x2) / 2 - (left + right) / 2) < width * .03;
      const bullet = s.list || /^[•▪●○◦➢✓]/.test(segText(s).trim());
      const joins = prev && l.segs.length === 1 && !bullet && Math.abs(prev.size - s.size) < 1 && l.y - prev.y < s.size * 1.75 &&
        l.y - prev.y > 0 && prev.x2 > right - width * .16 && !centred && !para.centred && (para.list ? x >= para.x - 1 : x <= para.x + 2) && prev.runs.at(-1).bold === s.runs[0].bold;
      const line = { x, x2, y: l.y, size: s.size, runs };
      if (joins) para.lines.push(line);
      else blocks.push(para = { type: 'para', x, y: l.y - s.size, left, right, centred, list: bullet, rightAligned: x - left > width * .45 && right - x2 < 4, gap: prev ? Math.max(0, l.y - prev.y - s.size * 1.3) : 0, size: s.size, lines: [line] });
    }
  }
  return blocks;
}
const paraRuns = p => p.lines.flatMap((l, i) => i && !/[\s-]$/.test(p.lines[i - 1].runs.at(-1).str) ? [{ ...l.runs[0], str: ' ' }, ...l.runs] : l.runs);
const cellText = c => c ? c.runs.map(r => r.str).join('').replace(/\s+/g, ' ').trim() : '';

export function plainText(blocks) {
  return blocks.map(b => b.type === 'table' ? b.rows.map(r => r.map(cellText).join('\t')).join('\n') : paraRuns(b).map(r => r.str).join('').trim()).join('\n');
}

/* ---------- pictures inside a PDF page ---------- */
async function pageImages(page, ops, vp) {
  const { OPS, Util } = await getPdfjs(), out = [], stack = []; let m = [1, 0, 0, 1, 0, 0];
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i], a = ops.argsArray[i];
    if (fn === OPS.save) stack.push(m);
    else if (fn === OPS.restore) m = stack.pop() || m;
    else if (fn === OPS.transform) m = Util.transform(m, a);
    else if (fn === OPS.paintFormXObjectBegin) { stack.push(m); if (a[0]) m = Util.transform(m, a[0]); }
    else if (fn === OPS.paintFormXObjectEnd) m = stack.pop() || m;
    else if (fn === OPS.paintImageXObject) {
      const t = Util.transform(vp.transform, m), xs = [t[4], t[4] + t[0], t[4] + t[2], t[4] + t[0] + t[2]], ys = [t[5], t[5] + t[1], t[5] + t[3], t[5] + t[1] + t[3]];
      const x = Math.min(...xs), y = Math.min(...ys), w = Math.max(...xs) - x, h = Math.max(...ys) - y;
      if (w < 12 || h < 12 || w * h > vp.width * vp.height * .85) continue;
      const store = a[0].startsWith('g_') ? page.commonObjs : page.objs;
      const img = await Promise.race([new Promise(r => store.get(a[0], r)), new Promise(r => setTimeout(r, 5000))]);
      if (!img) continue;
      const c = el('canvas', { width: img.width, height: img.height }), cx = c.getContext('2d');
      if (img.bitmap) cx.drawImage(img.bitmap, 0, 0);
      else if (img.data) {
        const n = img.width * img.height, d = cx.createImageData(img.width, img.height), step = img.data.length / n;
        if (step !== 3 && step !== 4) continue;
        for (let p = 0; p < n; p++) { for (let q = 0; q < 3; q++) d.data[p * 4 + q] = img.data[p * step + q]; d.data[p * 4 + 3] = step === 4 ? img.data[p * 4 + 3] : 255; }
        cx.putImageData(d, 0, 0);
      } else continue;
      // Pictures are stored upright; turn them when the page or the drawing is turned.
      const ang = Math.round(Math.atan2(t[1], t[0]) / (Math.PI / 2)) * 90;
      let cv = c;
      if (ang) {
        cv = el('canvas', ang % 180 ? { width: c.height, height: c.width } : { width: c.width, height: c.height });
        const q = cv.getContext('2d'); q.translate(cv.width / 2, cv.height / 2); q.rotate(ang * Math.PI / 180); q.drawImage(c, -c.width / 2, -c.height / 2);
      }
      out.push({ type: 'image', x, y, w, h, data: await canvasBytes(cv) });
    }
  }
  return out;
}

/* ---------- reading scans ---------- */
export async function ocrWorker(langs, say) {
  const T = await need.ocr();
  say('Loading the text reader');
  return T.createWorker(langs, 1, {
    workerPath: asset('vendor/ocr/worker.min.js'), corePath: asset('vendor/ocr'), langPath: asset('vendor/ocr'),
    workerBlobURL: false, gzip: true, cacheMethod: 'none', logger: m => m.status === 'recognizing text' && say(null, m.progress),
  });
}
async function ocrCanvas(worker, canvas, scale) {
  const { data } = await worker.recognize(canvas, {}, { blocks: true, text: false });
  const items = [];
  for (const b of data.blocks || []) for (const p of b.paragraphs) for (const l of p.lines) {
    const words = l.words.filter(w => w.text.trim() && w.confidence > 25); if (!words.length) continue;
    const hs = words.map(w => w.bbox.y1 - w.bbox.y0).sort((a, b) => a - b), size = Math.max(6, Math.round(hs[Math.floor(hs.length / 2)] / scale * 1.25 * 2) / 2);
    const y = (l.baseline ? (l.baseline.y0 + l.baseline.y1) / 2 : l.bbox.y1) / scale;
    for (const w of words) items.push({ str: w.text, x: w.bbox.x0 / scale, y, w: (w.bbox.x1 - w.bbox.x0) / scale, size, bold: false, italic: false, font: 'Arial' });
  }
  return items;
}

// Reads every page. Each result: { items, blocks, images, width, height }
export async function readPdf(pdf, { pictures = false, ocr = null, say = () => { } } = {}) {
  const pages = [];
  const worker = ocr && await ocrWorker(ocr, say);
  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      say(`${ocr ? 'Reading words on' : 'Reading'} page ${n} of ${pdf.numPages}`, (n - 1) / pdf.numPages);
      const page = await pdf.getPage(n);
      if (worker) {
        const vp = page.getViewport({ scale: 1 }), scale = Math.min(300 / 72, 3400 / Math.max(vp.width, vp.height));
        const items = await ocrCanvas(worker, await renderPage(page, scale), scale);
        pages.push({ items, images: [], width: vp.width, height: vp.height, blocks: layout(items, vp.width) });
      } else {
        const p = await pageItems(page);
        pages.push({ ...p, page, images: pictures ? await pageImages(page, p.ops, p.vp) : [], blocks: layout(p.items, p.width) });
      }
      if (!pictures) page.cleanup();
      await tick();
    }
  } finally { await worker?.terminate(); }
  return pages;
}
export const hasText = pages => pages.some(p => p.items.length);

/* ---------- outputs ---------- */
export async function toWord(pages) {
  const D = await need.docx(), TW = 20, clean = s => s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '');
  const runs = rs => rs.map(r => r.str === '\t' ? new D.TextRun({ children: [new D.Tab()] }) : new D.TextRun({ text: clean(r.str), bold: r.bold, italics: r.italic, font: r.font, size: Math.max(2, Math.round(r.size * 2)) }));
  const sections = pages.map(p => {
    const all = [...p.items.map(i => [i.x, i.x + i.w, i.y - i.size, i.y]), ...p.images.map(i => [i.x, i.x + i.w, i.y, i.y + i.h])];
    const clamp = (v, hi) => Math.round(Math.min(hi, Math.max(18, v)));
    const left = clamp(Math.min(p.width, ...all.map(a => a[0])), p.width * .25), right = clamp(p.width - Math.max(0, ...all.map(a => a[1])) - 4, 72), top = clamp(Math.min(p.height, ...all.map(a => a[2])), p.height * .3);
    const room = p.width - left - right;
    const parts = [...p.blocks];
    for (const im of p.images) { const at = parts.findIndex(b => b.y > im.y + im.h / 2); parts.splice(at < 0 ? parts.length : at, 0, im); }
    const children = [];
    for (const b of parts) {
      if (b.type === 'image') {
        const k = Math.min(1, room / b.w) * 96 / 72;
        children.push(new D.Paragraph({ alignment: Math.abs(b.x + b.w / 2 - p.width / 2) < 20 ? 'center' : b.x > p.width * .55 ? 'right' : 'left', children: [new D.ImageRun({ type: 'png', data: b.data, transformation: { width: Math.round(b.w * k), height: Math.round(b.h * k) } })] }));
      } else if (b.type === 'table') {
        const edges = b.cols.map((c, i) => i ? (b.cols[i - 1][1] + c[0]) / 2 : c[0]), widths = edges.map((e, i) => Math.round(((edges[i + 1] ?? Math.max(b.cols.at(-1)[1] + 6, left + room)) - e) * TW));
        // A column whose right edges line up better than its left edges is right aligned.
        const spread = (i, k) => { const v = b.rows.map(r => r[i]?.[k]).filter(q => q != null); return Math.max(...v) - Math.min(...v); };
        const align = b.cols.map((_, i) => spread(i, 'x2') < spread(i, 'x') - 2 ? 'right' : 'left');
        children.push(new D.Table({
          columnWidths: widths, width: { size: widths.reduce((a, c) => a + c, 0), type: 'dxa' }, layout: 'fixed',
          rows: b.rows.map(r => new D.TableRow({ cantSplit: true, children: r.map((c, i) => new D.TableCell({ width: { size: widths[i], type: 'dxa' }, children: [new D.Paragraph({ alignment: align[i], children: c ? runs(c.runs) : [] })] })) })),
        }), new D.Paragraph({ spacing: { after: 0, line: 120, lineRule: 'exact' }, children: [] }));
      } else {
        const indent = Math.max(0, b.x - left), hang = b.list ? 14 : 0;
        children.push(new D.Paragraph({
          alignment: b.centred ? 'center' : b.rightAligned ? 'right' : 'left', spacing: { before: Math.round(Math.min(40, b.gap) * TW), after: 40 },
          indent: b.centred || b.rightAligned ? undefined : { left: Math.round((indent + hang) * TW), hanging: hang * TW, right: b.right - b.left < room * .6 && b.lines.length > 2 ? Math.round(Math.max(0, left + room - b.right - 6) * TW) : 0 }, children: runs(paraRuns(b)),
        }));
      }
    }
    return { properties: { page: { size: { width: Math.round(p.width * TW), height: Math.round(p.height * TW) }, margin: { left: left * TW, right: right * TW, top: top * TW, bottom: 36 * TW, header: 200, footer: 200 } } }, children: children.length ? children : [new D.Paragraph('')] };
  });
  return D.Packer.toBlob(new D.Document({ sections }));
}

function cellValue(s) {
  const t = s.replace(/\s/g, ''), m = t.match(/^\(?([-−+]?)((?:\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?)(%?)\)?$/);
  if (!m || /^0\d/.test(m[2]) || m[2].replace(/\D/g, '').length > 15 || (t[0] === '(') !== t.endsWith(')')) return s;
  const neg = m[1] === '-' || m[1] === '−' || t[0] === '(', dp = (m[3] || '.').length - 1;
  const v = +m[2].replace(/,/g, '') / (m[4] ? 100 : 1) * (neg ? -1 : 1);
  return { t: 'n', v: m[4] ? +v.toFixed(dp + 2) : v, z: (m[2].includes(',') ? '#,##0' : '0') + (dp ? '.' + '0'.repeat(dp) : '') + m[4] };
}
export async function toExcel(pages, { onlyTables = false } = {}) {
  const X = await need.xlsx(), book = X.utils.book_new(); let tables = 0;
  for (const [n, p] of pages.entries()) {
    const rows = [];
    for (const b of p.blocks) {
      if (b.type === 'table') { tables++; if (rows.length) rows.push([]); for (const r of b.rows) rows.push(r.map(c => cellValue(cellText(c)))); rows.push([]); }
      else if (!onlyTables) rows.push([paraRuns(b).map(r => r.str).join('').trim()]);
    }
    if (!rows.length) continue;
    const sheet = X.utils.aoa_to_sheet(rows), widths = [];
    for (const r of rows) if (r.length > 1) r.forEach((c, i) => widths[i] = Math.min(60, Math.max(widths[i] || 9, String(c?.v ?? c).length + 2)));
    sheet['!cols'] = Array.from(widths, w => ({ wch: w || 9 }));
    X.utils.book_append_sheet(book, sheet, `Page ${n + 1}`);
  }
  if (!book.SheetNames.length) throw new Error(onlyTables ? 'No tables were found in this PDF. Try again with “Only tables” turned off.' : 'No text was found in this PDF.');
  return { blob: new Blob([X.write(book, { type: 'array', bookType: 'xlsx' })], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), tables };
}

export async function toSlides(pages, say = () => { }) {
  const P = await need.pptx(), deck = new P(), W = pages[0].width / 72, H = pages[0].height / 72;
  // PowerPoint allows slides from 1 to 56 inches.
  const fit = Math.min(1, 56 / Math.max(W, H));
  deck.defineLayout({ name: 'PDF', width: W * fit, height: H * fit }); deck.layout = 'PDF';
  for (const [n, p] of pages.entries()) {
    say(`Making slide ${n + 1} of ${pages.length}`, n / pages.length); await tick();
    const slide = deck.addSlide(), scale = Math.min(2, 2000 / Math.max(p.width, p.height));
    const k = Math.min(W * fit * 72 / p.width, H * fit * 72 / p.height), ox = (W * fit * 72 - p.width * k) / 2, oy = (H * fit * 72 - p.height * k) / 2;
    const full = await renderPage(p.page, scale);
    // The same page with its words left out becomes the slide background.
    const bare = await renderPage(p.page, scale, { prepare: ctx => { ctx.fillText = ctx.strokeText = () => { }; } });
    const A = full.getContext('2d'), B = bare.getContext('2d');
    const jpeg = await toBlob(bare, 'image/jpeg', .9), url = await new Promise(r => { const f = new FileReader(); f.onload = () => r(f.result); f.readAsDataURL(jpeg); });
    slide.addImage({ data: url, x: ox / 72, y: oy / 72, w: p.width * k / 72, h: p.height * k / 72 });
    const colour = s => { // the colour that differs most between the two pictures
      const x = Math.max(0, Math.floor(s.x * scale)), y = Math.max(0, Math.floor((s.y - s.size) * scale)), w = Math.min(full.width - x, Math.ceil((s.x2 - s.x) * scale)), h = Math.min(full.height - y, Math.ceil(s.size * 1.2 * scale));
      if (w < 1 || h < 1) return '000000';
      const a = A.getImageData(x, y, w, h).data, b = B.getImageData(x, y, w, h).data; let top = 40, c = null;
      for (let i = 0; i < a.length; i += 4) { const d = Math.abs(a[i] - b[i]) + Math.abs(a[i + 1] - b[i + 1]) + Math.abs(a[i + 2] - b[i + 2]); if (d > top) { top = d; c = [a[i], a[i + 1], a[i + 2]]; } }
      return c && c.map(v => v.toString(16).padStart(2, '0')).join('');
    };
    for (const s of segments(p.items)) {
      const c = colour(s); if (!c) continue; // words drawn as shapes are already in the background
      slide.addText(s.runs.map(r => ({ text: r.str, options: { bold: r.bold, italic: r.italic, fontFace: r.font, fontSize: Math.max(1, Math.round(r.size * k * 10) / 10), color: c } })),
        { x: (ox + s.x * k) / 72, y: (oy + (s.y - s.size * .98) * k) / 72, w: ((s.x2 - s.x) * 1.06 + 4) * k / 72, h: s.size * 1.25 * k / 72, margin: 0, wrap: false, valign: 'top', fit: 'none' });
    }
  }
  return deck.write({ outputType: 'blob' });
}

// Puts invisible, selectable words over the scanned pages.
export async function addTextLayer(doc, pages) {
  const { pushGraphicsState, popGraphicsState, setTextRenderingMode, setCharacterSqueeze, TextRenderingMode } = window.PDFLib;
  const fonts = await fontSet(doc), f = await fonts('arimo');
  for (const [n, page] of doc.getPages().entries()) await upright(page, (w, h) => {
    for (const i of pages[n]?.items || []) {
      if (!covers(f, i.str)) continue;
      const natural = f.font.widthOfTextAtSize(i.str, i.size) || 1;
      page.pushOperators(pushGraphicsState(), setTextRenderingMode(TextRenderingMode.Invisible), setCharacterSqueeze(i.w / natural * 100));
      page.drawText(i.str + ' ', { x: i.x, y: h - i.y, size: i.size, font: f.font });
      page.pushOperators(popGraphicsState());
    }
  });
}
export async function imageToCanvas(file) {
  const img = await decodeImage(file), k = Math.min(1, 4000 / Math.max(img.width, img.height));
  const c = el('canvas', { width: Math.round(img.width * k), height: Math.round(img.height * k) }), x = c.getContext('2d');
  x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(img, 0, 0, c.width, c.height);
  return c;
}
