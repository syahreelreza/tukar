// The list of tools and what each one does. run(files, opts, say) -> [{ name, blob, note? }]
import { need, viewPdf, closePdf, loadPdf, renderPage, toBlob, canvasBytes, pdfBlob, stem, size, tick, plural, parseRanges, embedImage, fontSet, putText, textWidth, upright, el } from './lib.js';
import { wordToPdf, excelToPdf } from './office.js';
import { readPdf, hasText, toWord, toExcel, toSlides, plainText, addTextLayer, imageToCanvas } from './extract.js';

const PDF = '.pdf,application/pdf', IMG = 'image/*,.jpg,.jpeg,.png,.webp,.gif,.bmp', WORD = '.docx', SHEET = '.xlsx,.xls,.xlsm,.csv,.ods';
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
export const kindOf = f => {
  const n = f.name.toLowerCase();
  return /\.pdf$/.test(n) || f.type === 'application/pdf' ? 'pdf' : /\.docx?$/.test(n) ? 'word' : /\.(xlsx?|xlsm|csv|ods)$/.test(n) ? 'sheet' : /^image\//.test(f.type) || /\.(jpe?g|png|webp|gif|bmp|avif|heic)$/.test(n) ? 'image' : 'other';
};
const save = async doc => pdfBlob(await doc.save());
const create = async () => (await need.pdf()).PDFDocument.create();

async function addPicture(doc, file, { paper = 'a4', margin = 0 } = {}) {
  const img = await embedImage(doc, file);
  let W = img.width * .75, H = img.height * .75;
  if (paper === 'fit') { const k = Math.min(1, 2000 / Math.max(W, H)); W *= k; H *= k; }
  else { [W, H] = paper === 'letter' ? [612, 792] : [595.28, 841.89]; if (img.width > img.height) [W, H] = [H, W]; }
  const k = Math.min((W - 2 * margin) / img.width, (H - 2 * margin) / img.height), w = img.width * k, h = img.height * k;
  doc.addPage([W, H]).drawImage(img, { x: (W - w) / 2, y: (H - h) / 2, width: w, height: h });
}
export async function appendAny(doc, f, say) {
  const kind = kindOf(f.file);
  if (kind === 'pdf') { const src = await loadPdf(f.bytes); for (const p of await doc.copyPages(src, src.getPageIndices())) doc.addPage(p); }
  else if (kind === 'image') await addPicture(doc, f.file);
  else if (kind === 'word') await wordToPdf(f.file, doc, say);
  else if (kind === 'sheet') await excelToPdf(f.file, doc, {}, say);
  else throw new Error(`“${f.file.name}” can’t be turned into a PDF here.`);
}
// list: [{ f, index, turn }]
export async function buildPages(list) {
  const doc = await create(), { degrees } = await need.pdf(), src = new Map();
  for (const { f } of list) if (!src.has(f)) src.set(f, await loadPdf(f.bytes));
  const made = new Map();
  for (const f of src.keys()) { const mine = list.filter(p => p.f === f), copies = await doc.copyPages(src.get(f), mine.map(p => p.index)); mine.forEach((p, i) => made.set(p, copies[i])); }
  for (const p of list) { const page = made.get(p); if (p.turn) page.setRotation(degrees((page.getRotation().angle + p.turn + 360) % 360)); doc.addPage(page); }
  return save(doc);
}
export async function zip(outs) {
  const Z = await need.zip(), z = new Z(), seen = {};
  for (const o of outs) { let n = o.name; if (seen[n]) n = n.replace(/(\.[^.]+)$/, ` (${seen[n] + 1})$1`); seen[o.name] = (seen[o.name] || 0) + 1; z.file(n, o.blob); }
  return z.generateAsync({ type: 'blob' });
}
const each = (files, say, fn) => files.reduce(async (acc, f, i) => {
  const out = await acc;
  if (files.length > 1) say(`File ${i + 1} of ${files.length}: ${f.file.name}`, i / files.length);
  const r = await fn(f, i); return out.concat(r);
}, Promise.resolve([]));
async function withView(f, fn) { const pdf = await viewPdf(f.bytes); try { return await fn(pdf); } finally { closePdf(pdf); } }

/* ---------- compress: shrink the pictures, keep the text sharp ---------- */
function unfilter(data, w, n) { // PNG row filters
  const row = w * n, rows = Math.floor(data.length / (row + 1)), out = new Uint8Array(row * rows);
  for (let y = 0; y < rows; y++) {
    const t = data[y * (row + 1)];
    for (let x = 0; x < row; x++) {
      const v = data[y * (row + 1) + 1 + x], a = x >= n ? out[y * row + x - n] : 0, b = y ? out[(y - 1) * row + x] : 0, c = x >= n && y ? out[(y - 1) * row + x - n] : 0;
      let p = 0;
      if (t === 1) p = a; else if (t === 2) p = b; else if (t === 3) p = (a + b) >> 1;
      else if (t === 4) { const q = a + b - c, pa = Math.abs(q - a), pb = Math.abs(q - b), pc = Math.abs(q - c); p = pa <= pb && pa <= pc ? a : pb <= pc ? b : c; }
      out[y * row + x] = v + p;
    }
  }
  return out;
}
export async function compress(bytes, { max, q }, say) {
  const L = await need.pdf(), doc = await loadPdf(bytes), { PDFName: N, PDFRawStream, PDFArray, PDFNumber, PDFDict } = L, ctx = doc.context;
  const get = (d, k) => d.lookup(N.of(k)), num = (d, k) => get(d, k) instanceof PDFNumber ? get(d, k).asNumber() : 0;
  const all = ctx.enumerateIndirectObjects(), masks = new Set();
  for (const [, o] of all) if (o instanceof PDFRawStream) for (const k of ['SMask', 'Mask']) { const r = o.dict.get(N.of(k)); if (r) masks.add(String(r)); }
  const pics = all.filter(([ref, o]) => o instanceof PDFRawStream && String(get(o.dict, 'Subtype')) === '/Image' && !masks.has(String(ref)));
  let done = 0;
  for (const [ref, o] of pics) {
    say(`Shrinking picture ${++done} of ${pics.length}`, done / pics.length); if (done % 4 === 0) await tick();
    try {
      const d = o.dict, w = num(d, 'Width'), h = num(d, 'Height');
      if (!w || !h || w * h < 4096 || get(d, 'ImageMask') || get(d, 'Decode') || get(d, 'Mask') instanceof PDFArray) continue;
      let cs = get(d, 'ColorSpace'), n = 0;
      if (cs instanceof PDFArray && String(cs.lookup(0)) === '/ICCBased') n = num(cs.lookup(1).dict, 'N');
      else n = { '/DeviceRGB': 3, '/DeviceGray': 1, '/CalRGB': 3 }[String(cs)] || 0;
      if (n !== 1 && n !== 3) continue;
      let f = get(d, 'Filter'); if (f instanceof PDFArray) { if (f.size() !== 1) continue; f = f.lookup(0); }
      const k = Math.min(1, max / Math.max(w, h)); let src;
      if (String(f) === '/DCTDecode') src = await createImageBitmap(new Blob([o.contents], { type: 'image/jpeg' }), { imageOrientation: 'none' });
      else if (String(f) === '/FlateDecode' && num(d, 'BitsPerComponent') === 8 && w * h < 4e7) {
        let raw = L.decodePDFRawStream(o).decode(); const p = get(d, 'DecodeParms');
        const pred = p instanceof PDFDict ? num(p, 'Predictor') : 0;
        if (pred === 2) continue; if (pred >= 10) raw = unfilter(raw, w, n);
        if (raw.length < w * h * n) continue;
        const im = new ImageData(w, h), px = im.data;
        for (let i = 0, j = 0; i < w * h; i++, j += n) { px[i * 4] = raw[j]; px[i * 4 + 1] = raw[n === 3 ? j + 1 : j]; px[i * 4 + 2] = raw[n === 3 ? j + 2 : j]; px[i * 4 + 3] = 255; }
        src = await createImageBitmap(im);
      } else continue;
      const c = el('canvas', { width: Math.max(1, Math.round(w * k)), height: Math.max(1, Math.round(h * k)) }), x = c.getContext('2d');
      x.imageSmoothingQuality = 'high'; x.drawImage(src, 0, 0, c.width, c.height); src.close();
      const jpg = await canvasBytes(c, 'image/jpeg', q);
      if (jpg.length > o.contents.length * .92) continue;
      const nd = d.clone(ctx);
      for (const key of ['DecodeParms', 'Length', 'Intent']) nd.delete(N.of(key));
      nd.set(N.of('Filter'), N.of('DCTDecode')); nd.set(N.of('ColorSpace'), N.of('DeviceRGB')); nd.set(N.of('BitsPerComponent'), PDFNumber.of(8));
      nd.set(N.of('Width'), PDFNumber.of(c.width)); nd.set(N.of('Height'), PDFNumber.of(c.height));
      ctx.assign(ref, PDFRawStream.of(nd, jpg));
    } catch (e) { console.warn('Picture left as it was', e); }
  }
  say('Saving');
  return doc.save({ useObjectStreams: true });
}

async function repair(f, say) {
  try {
    const src = await loadPdf(f.bytes, { throwOnInvalidObject: false, ignoreEncryption: false });
    const doc = await create();
    for (const p of await doc.copyPages(src, src.getPageIndices())) doc.addPage(p);
    const bytes = await doc.save(), check = await viewPdf(bytes);
    let ok = check.numPages > 0, ink = false; const blank = [];
    for (let i = 1; i <= check.numPages; i++) { const ops = await (await check.getPage(i)).getOperatorList(); if (ops.fnArray.length > 1) ink = true; else blank.push(i); }
    const orig = await viewPdf(f.bytes).catch(() => null);
    if (orig && orig.numPages > check.numPages) ok = false;
    closePdf(check); closePdf(orig);
    if (ok && ink) return { bytes, note: `Rebuilt ${plural(check.numPages, 'page')}.${blank.length ? ` ${blank.length > 1 ? 'Pages' : 'Page'} ${blank.join(', ')} came out empty, so what was there may be lost.` : ''}` };
  } catch (e) { console.warn('Simple repair failed', e); }
  say('Trying a deeper repair');
  const pdf = await viewPdf(f.bytes, { stopAtErrors: false }).catch(() => { throw new Error('This file is too badly damaged to repair.'); });
  const doc = await create(); let lost = 0;
  for (let i = 1; i <= pdf.numPages; i++) {
    say(`Recovering page ${i} of ${pdf.numPages}`, i / pdf.numPages);
    try {
      const page = await pdf.getPage(i), vp = page.getViewport({ scale: 1 }), c = await renderPage(page, 2);
      doc.addPage([vp.width, vp.height]).drawImage(await doc.embedJpg(await canvasBytes(c, 'image/jpeg', .88)), { x: 0, y: 0, width: vp.width, height: vp.height });
    } catch { lost++; }
  }
  closePdf(pdf);
  if (!doc.getPageCount()) throw new Error('This file is too badly damaged to repair.');
  return { bytes: await doc.save(), note: `Recovered ${plural(doc.getPageCount(), 'page')} as pictures, so the text can no longer be selected.${lost ? ` ${plural(lost, 'page')} could not be saved.` : ''}` };
}

const SPOTS = [['tl', 'Top left'], ['tc', 'Top centre'], ['tr', 'Top right'], ['bl', 'Bottom left'], ['bc', 'Bottom centre'], ['br', 'Bottom right']];
const SCAN_HINT = 'This PDF is a scan, so it holds pictures of words, not text. Use “Scan to text” instead.';
async function readable(f, say, { next, ...opts }) { return withView(f, async pdf => { const pages = await readPdf(pdf, { ...opts, say }); if (!hasText(pages)) throw new Error(SCAN_HINT); return next ? next(pages) : pages; }); }

export const GROUPS = [['organise', 'Organise pages'], ['to', 'Convert to PDF'], ['from', 'Convert from PDF'], ['edit', 'Edit and sign'], ['secure', 'Protect and fix']];
export const TOOLS = [
  { id: 'merge', group: 'organise', name: 'Merge PDF', desc: 'Join PDFs, Word, Excel and pictures into one PDF', accept: [PDF, WORD, SHEET, IMG].join(), multi: true, min: 2, sort: true, action: 'Merge files', words: 'combine join gabung',
    async run(files, o, say) { const doc = await create(); for (const [i, f] of files.entries()) { say(`Adding ${f.file.name}`, i / files.length); await appendAny(doc, f, t => say(t)); } return [{ name: 'merged.pdf', blob: await save(doc) }]; } },
  { id: 'split', group: 'organise', name: 'Split PDF', desc: 'Take out pages, or cut one PDF into several', accept: PDF, view: 'split', action: 'Split PDF', words: 'extract separate cut pisah' },
  { id: 'organise', group: 'organise', name: 'Organise pages', desc: 'Move, turn, delete or add pages', accept: PDF, multi: true, view: 'organise', action: 'Save PDF', words: 'reorder delete remove rearrange susun' },
  { id: 'rotate', group: 'organise', name: 'Rotate PDF', desc: 'Turn sideways pages the right way up', accept: PDF, view: 'organise', rotate: true, action: 'Save PDF', words: 'turn pusing' },

  { id: 'jpg-to-pdf', group: 'to', name: 'JPG to PDF', desc: 'Turn photos and pictures into one PDF', accept: IMG, multi: true, sort: true, action: 'Make PDF', words: 'image picture photo png gambar',
    options: [{ id: 'paper', label: 'Page size', type: 'pick', value: 'a4', of: [['a4', 'A4'], ['letter', 'Letter'], ['fit', 'Same as picture']] }, { id: 'margin', label: 'Margin', type: 'pick', value: '0', of: [['0', 'None'], ['24', 'Small'], ['54', 'Large']] }],
    async run(files, o, say) { const doc = await create(); for (const [i, f] of files.entries()) { say(`Adding picture ${i + 1} of ${files.length}`, i / files.length); await addPicture(doc, f.file, { paper: o.paper, margin: +o.margin }); } return [{ name: files.length > 1 ? 'pictures.pdf' : stem(files[0].file.name) + '.pdf', blob: await save(doc) }]; } },
  { id: 'word-to-pdf', group: 'to', name: 'Word to PDF', desc: 'Turn a .docx document into a PDF', accept: WORD, multi: true, action: 'Convert to PDF', words: 'docx document',
    run: (files, o, say) => each(files, say, async f => { const doc = await create(); await wordToPdf(f.file, doc, say); return { name: stem(f.file.name) + '.pdf', blob: await save(doc) }; }) },
  { id: 'excel-to-pdf', group: 'to', name: 'Excel to PDF', desc: 'Turn a spreadsheet into neat PDF tables', accept: SHEET, multi: true, action: 'Convert to PDF', words: 'xlsx csv spreadsheet table jadual',
    options: [{ id: 'orient', label: 'Page direction', type: 'pick', value: 'auto', of: [['auto', 'Best fit'], ['portrait', 'Portrait'], ['landscape', 'Landscape']] }, { id: 'grid', label: 'Show grid lines', type: 'check', value: true }],
    run: (files, o, say) => each(files, say, async f => { const doc = await create(); await excelToPdf(f.file, doc, o, say); return { name: stem(f.file.name) + '.pdf', blob: await save(doc) }; }) },

  { id: 'pdf-to-word', group: 'from', name: 'PDF to Word', desc: 'Get a Word document you can edit', accept: PDF, multi: true, action: 'Convert to Word', words: 'docx document',
    run: (files, o, say) => each(files, say, f => readable(f, say, { pictures: true, next: async pages => { say('Writing the Word file'); return { name: stem(f.file.name) + '.docx', blob: await toWord(pages) }; } })) },
  { id: 'pdf-to-excel', group: 'from', name: 'PDF to Excel', desc: 'Pull tables into a spreadsheet', accept: PDF, multi: true, action: 'Convert to Excel', words: 'xlsx csv spreadsheet table jadual',
    options: [{ id: 'onlyTables', label: 'Only tables, leave out other text', type: 'check', value: false }],
    run: (files, o, say) => each(files, say, f => readable(f, say, { next: async pages => { const r = await toExcel(pages, o); return { name: stem(f.file.name) + '.xlsx', blob: r.blob, note: r.tables ? `Found ${plural(r.tables, 'table')}.` : 'No tables were found, so each line of text is in its own row.' }; } })) },
  { id: 'pdf-to-powerpoint', group: 'from', name: 'PDF to PowerPoint', desc: 'Turn each page into a slide with editable text', accept: PDF, multi: true, action: 'Convert to PowerPoint', words: 'pptx slides presentation',
    run: (files, o, say) => each(files, say, f => withView(f, async pdf => { const pages = await readPdf(pdf, { say, pictures: true }); return { name: stem(f.file.name) + '.pptx', blob: await toSlides(pages, say), note: hasText(pages) ? '' : 'This PDF is a scan, so the slides are pictures.' }; })) },
  { id: 'pdf-to-jpg', group: 'from', name: 'PDF to JPG', desc: 'Save each page as a picture', accept: PDF, multi: true, action: 'Make pictures', words: 'image picture png gambar',
    options: [{ id: 'type', label: 'Picture type', type: 'pick', value: 'jpeg', of: [['jpeg', 'JPG'], ['png', 'PNG']] }, { id: 'dpi', label: 'Quality', type: 'pick', value: '150', of: [['96', 'Small file'], ['150', 'Good'], ['300', 'Best, for print']] }],
    run: (files, o, say) => each(files, say, f => withView(f, async pdf => {
      const out = [], pad = String(pdf.numPages).length;
      for (let i = 1; i <= pdf.numPages; i++) { say(`Page ${i} of ${pdf.numPages}`, i / pdf.numPages); const p = await pdf.getPage(i), c = await renderPage(p, o.dpi / 72); out.push({ name: `${stem(f.file.name)}-${String(i).padStart(pad, '0')}.${o.type === 'png' ? 'png' : 'jpg'}`, blob: await toBlob(c, `image/${o.type}`, .9) }); c.width = 0; p.cleanup(); }
      return out;
    })) },
  { id: 'pdf-to-text', group: 'from', name: 'PDF to text', desc: 'Copy out just the words', accept: PDF, multi: true, action: 'Get the text', words: 'txt words copy',
    run: (files, o, say) => each(files, say, async f => ({ name: stem(f.file.name) + '.txt', blob: new Blob([(await readable(f, say, {})).map(p => plainText(p.blocks)).join('\n\n')], { type: 'text/plain' }) })) },
  { id: 'scan-to-text', group: 'from', name: 'Scan to text', desc: 'Read the words in scans and photos (OCR)', accept: [PDF, IMG].join(), multi: true, action: 'Read the words', words: 'ocr scanned photocopy word searchable imbas',
    options: [{ id: 'to', label: 'Save as', type: 'pick', value: 'word', of: [['word', 'Word'], ['pdf', 'Searchable PDF'], ['excel', 'Excel'], ['text', 'Text']] }, { id: 'lang', label: 'Language in the scan', type: 'pick', value: 'eng', of: [['eng', 'English'], ['msa', 'Malay'], ['eng+msa', 'Both']] }],
    run: (files, o, say) => each(files, say, async f => {
      let bytes = f.bytes;
      if (kindOf(f.file) === 'image') { const doc = await create(), c = await imageToCanvas(f.file); await addPicture(doc, new File([await toBlob(c, 'image/jpeg', .93)], 'scan.jpg', { type: 'image/jpeg' })); bytes = await doc.save(); }
      return withView({ bytes }, async pdf => {
        const pages = await readPdf(pdf, { ocr: o.lang.split('+'), say }), n = stem(f.file.name);
        if (!hasText(pages)) throw new Error('No words could be read. Try a sharper, straighter scan.');
        if (o.to === 'word') return { name: n + '.docx', blob: await toWord(pages) };
        if (o.to === 'excel') return { name: n + '.xlsx', blob: (await toExcel(pages)).blob };
        if (o.to === 'text') return { name: n + '.txt', blob: new Blob([pages.map(p => plainText(p.blocks)).join('\n\n')], { type: 'text/plain' }) };
        const doc = await loadPdf(bytes); await addTextLayer(doc, pages);
        return { name: n + '-searchable.pdf', blob: await save(doc) };
      });
    }) },

  { id: 'edit', group: 'edit', name: 'Edit PDF', desc: 'Add text, ticks and pictures, highlight or cover things', accept: PDF, view: 'editor', mode: 'edit', action: 'Save PDF', words: 'type write fill form whiteout highlight isi' },
  { id: 'sign', group: 'edit', name: 'Sign PDF', desc: 'Draw, type or upload your signature', accept: PDF, view: 'editor', mode: 'sign', action: 'Save signed PDF', words: 'signature stamp chop tandatangan' },
  { id: 'page-numbers', group: 'edit', name: 'Page numbers', desc: 'Number every page', accept: PDF, preview: true, action: 'Add numbers', words: 'nombor',
    options: [{ id: 'spot', label: 'Where', type: 'pick', value: 'bc', of: SPOTS }, { id: 'style', label: 'Style', type: 'pick', value: 'n', of: [['n', '1'], ['of', '1 of 9'], ['page', 'Page 1']] }, { id: 'start', label: 'Start from', type: 'number', value: 1, min: 0 }, { id: 'skip', label: 'Leave the first page without a number', type: 'check', value: false }],
    run: (files, o, say) => each(files, say, async f => {
      const doc = await loadPdf(f.bytes), fonts = await fontSet(doc), pages = doc.getPages(), first = +o.start || 0, s = o.skip ? 1 : 0, last = first + pages.length - 1 - s;
      for (const [i, p] of pages.entries()) if (i >= s) await upright(p, async (W, H) => {
        const n = first + i - s, t = o.style === 'of' ? `${n} of ${last}` : o.style === 'page' ? `Page ${n}` : `${n}`, w = await textWidth(fonts, t, { size: 11 });
        await putText(doc, p, fonts, t, { size: 11, x: { l: 36, c: (W - w) / 2, r: W - 36 - w }[o.spot[1]], y: o.spot[0] === 't' ? H - 32 : 24 });
      });
      return { name: stem(f.file.name) + '-numbered.pdf', blob: await save(doc) };
    }) },
  { id: 'watermark', group: 'edit', name: 'Add watermark', desc: 'Stamp words like DRAFT or COPY across pages', accept: PDF, preview: true, action: 'Add watermark', words: 'stamp draft copy',
    options: [{ id: 'text', label: 'Words', type: 'text', value: 'DRAFT', max: 60 }, { id: 'layout', label: 'Layout', type: 'pick', value: 'slant', of: [['slant', 'Slanted'], ['flat', 'Straight'], ['tile', 'Repeated']] }, { id: 'color', label: 'Colour', type: 'color', value: '#d21f3c' }, { id: 'opacity', label: 'Strength', type: 'range', value: 22, min: 5, max: 100, unit: '%' }],
    run: (files, o, say) => each(files, say, async f => {
      const text = o.text.trim(); if (!text) throw new Error('Type the words for the watermark.');
      const doc = await loadPdf(f.bytes), fonts = await fontSet(doc), unit = await textWidth(fonts, text, { size: 100, bold: true });
      for (const p of doc.getPages()) await upright(p, async (W, H) => {
        const look = { bold: true, color: o.color, opacity: o.opacity / 100 };
        const at = async (cx, cy, sz, ang) => { const w = unit * sz / 100, a = ang * Math.PI / 180, up = sz * .35; await putText(doc, p, fonts, text, { ...look, size: sz, angle: ang, x: cx - Math.cos(a) * w / 2 + Math.sin(a) * up, y: cy - Math.sin(a) * w / 2 - Math.cos(a) * up }); };
        if (o.layout === 'tile') { const sz = 22, w = unit * sz / 100 + 60; for (let y = 40, r = 0; y < H + 80; y += 110, r++) for (let x = r % 2 ? 0 : w / 2; x < W + w; x += w) await at(x, y, sz, 30); }
        else { const ang = o.layout === 'slant' ? Math.atan2(H, W) * 180 / Math.PI : 0, span = o.layout === 'slant' ? Math.hypot(W, H) * .62 : W * .75; await at(W / 2, H / 2, Math.min(160, span / unit * 100), ang); }
      });
      return { name: stem(f.file.name) + '-watermark.pdf', blob: await save(doc) };
    }) },
  { id: 'redact', group: 'edit', name: 'Redact PDF', desc: 'Black out private details for good', accept: PDF, view: 'editor', mode: 'redact', action: 'Black out and save', words: 'hide remove private censor' },

  { id: 'protect', group: 'secure', name: 'Protect PDF', desc: 'Lock a PDF with a password', accept: PDF, multi: true, action: 'Lock PDF', words: 'password encrypt lock kunci',
    options: [{ id: 'pass', label: 'New password', type: 'password' }, { id: 'again', label: 'Type it again', type: 'password' }, { id: 'print', label: 'Allow printing', type: 'check', value: true }, { id: 'copy', label: 'Allow copying text', type: 'check', value: true }],
    note: 'Nobody can recover a forgotten password, so keep it somewhere safe.',
    run: (files, o, say) => each(files, say, async f => {
      if (!o.pass) throw new Error('Type a password first.'); if (o.pass !== o.again) throw new Error('The two passwords do not match.');
      const doc = await loadPdf(f.bytes), owner = o.print && o.copy ? o.pass : [...crypto.getRandomValues(new Uint8Array(18))].map(b => b.toString(36)).join('');
      doc.encrypt({ userPassword: o.pass, ownerPassword: owner, permissions: { printing: o.print ? 'highResolution' : false, copying: o.copy, modifying: o.print && o.copy, annotating: true, fillingForms: true, contentAccessibility: true, documentAssembly: o.print && o.copy } });
      return { name: stem(f.file.name) + '-locked.pdf', blob: await save(doc) };
    }) },
  { id: 'unlock', group: 'secure', name: 'Unlock PDF', desc: 'Remove a password you know', accept: PDF, multi: true, action: 'Save without password', words: 'password decrypt remove buka',
    run: (files, o, say) => each(files, say, async f => ({ name: stem(f.file.name) + '-unlocked.pdf', blob: pdfBlob(f.bytes), note: f.wasLocked ? 'The password is gone.' : 'This PDF had no password.' })) },
  { id: 'compress', group: 'secure', name: 'Compress PDF', desc: 'Make big files small enough to email', accept: PDF, multi: true, action: 'Make it smaller', words: 'smaller reduce size kecil email',
    options: [{ id: 'level', label: 'How small', type: 'pick', value: 'mid', of: [['low', 'A little, best quality'], ['mid', 'Smaller'], ['high', 'Smallest']] }],
    run: (files, o, say) => each(files, say, async f => {
      const b = await compress(f.bytes, { low: { max: 2400, q: .82 }, mid: { max: 1500, q: .68 }, high: { max: 900, q: .5 } }[o.level], say), was = f.bytes.length, less = 1 - b.length / was;
      return less < .01 ? { name: f.file.name, blob: pdfBlob(f.bytes), note: 'This PDF is already as small as it can get here, so it was left unchanged.' } : { name: stem(f.file.name) + '-small.pdf', blob: pdfBlob(b), note: `${size(was)} to ${size(b.length)}, ${Math.round(less * 100)}% smaller.` };
    }) },
  { id: 'repair', group: 'secure', name: 'Repair PDF', desc: 'Try to fix a PDF that will not open', accept: PDF, multi: true, raw: true, action: 'Repair PDF', words: 'fix damaged corrupt broken baiki',
    run: (files, o, say) => each(files, say, async f => { const r = await repair(f, say); return { name: stem(f.file.name) + '-repaired.pdf', blob: pdfBlob(r.bytes), note: r.note }; }) },
];
export { parseRanges };
