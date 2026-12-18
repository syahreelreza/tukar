// Shared helpers. Everything works on bytes in memory; nothing is sent anywhere.
const base = new URL('../', import.meta.url).href;
export const asset = p => new URL(p, base).href;

// Load a library once and keep hold of its global (two libraries share the name "docx").
const loaded = {};
const grab = (src, name) => loaded[src] ??= new Promise((ok, no) => {
  const s = document.createElement('script');
  s.src = asset(src);
  s.onload = () => ok(window[name]);
  s.onerror = () => { delete loaded[src]; s.remove(); no(new Error('Part of the site could not load. Check your connection and try again.')); };
  document.head.append(s);
});
export const need = {
  pdf: () => grab('vendor/pdf-lib.min.js', 'PDFLib'),
  fontkit: () => grab('vendor/fontkit.min.js', 'fontkit'),
  zip: () => grab('vendor/jszip.min.js', 'JSZip'),
  docx: () => grab('vendor/docx.iife.js', 'docx'),
  docxView: async () => { await need.zip(); return grab('vendor/docx-preview.min.js', 'docx'); },
  xlsx: () => grab('vendor/xlsx.full.min.js', 'XLSX'),
  pptx: async () => { await need.zip(); return grab('vendor/pptxgen.min.js', 'PptxGenJS'); },
  ocr: () => grab('vendor/ocr/tesseract.min.js', 'Tesseract'),
};

// pdf.js draws in animation frames, which browsers pause in background tabs. Fall back to a timer
// so a long conversion keeps going when the person switches tabs.
const frame = window.requestAnimationFrame.bind(window);
window.requestAnimationFrame = fn => {
  let ran = false; const once = t => { if (!ran) { ran = true; clearTimeout(timer); fn(t); } };
  const timer = setTimeout(() => once(performance.now()), document.hidden ? 0 : 250);
  return frame(once);
};

let pdfjs;
export async function getPdfjs() {
  if (!pdfjs) {
    pdfjs = await import(asset('vendor/pdfjs/pdf.min.js'));
    pdfjs.GlobalWorkerOptions.workerSrc = asset('vendor/pdfjs/pdf.worker.min.js');
  }
  return pdfjs;
}
export async function viewPdf(bytes, opts = {}) {
  const lib = await getPdfjs();
  return lib.getDocument({
    data: bytes.slice(), cMapUrl: asset('vendor/pdfjs/cmaps/'), cMapPacked: true,
    standardFontDataUrl: asset('vendor/pdfjs/standard_fonts/'), wasmUrl: asset('vendor/pdfjs/wasm/'),
    iccUrl: asset('vendor/pdfjs/iccs/'), enableXfa: false, ...opts,
  }).promise;
}
export const closePdf = doc => doc?.loadingTask?.destroy?.();

export async function loadPdf(bytes, opts = {}) {
  const { PDFDocument } = await need.pdf();
  return PDFDocument.load(bytes, { updateMetadata: false, ...opts });
}

// Keeps canvases within what phones can allocate.
const MAX_AREA = 16e6;
export async function renderPage(page, scale, { background = '#fff', prepare, ...rest } = {}) {
  let vp = page.getViewport({ scale });
  const area = vp.width * vp.height;
  if (area > MAX_AREA) vp = page.getViewport({ scale: scale * Math.sqrt(MAX_AREA / area) });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(vp.width));
  canvas.height = Math.max(1, Math.round(vp.height));
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  prepare?.(ctx);
  await page.render({ canvas: null, canvasContext: ctx, viewport: vp, background, ...rest }).promise;
  return canvas;
}
export const toBlob = (canvas, type = 'image/png', q) => new Promise((ok, no) =>
  canvas.toBlob(b => b ? ok(b) : no(new Error('This picture is too large for your browser.')), type, q));
export const canvasBytes = async (c, type, q) => new Uint8Array(await (await toBlob(c, type, q)).arrayBuffer());

export const pdfBlob = bytes => new Blob([bytes], { type: 'application/pdf' });
export const stem = name => name.replace(/\.[^.]+$/, '') || 'file';
export const size = n => n < 1024 ? `${n} B` : n < 1048576 ? `${Math.round(n / 1024)} KB` : `${(n / 1048576).toFixed(n < 1e7 ? 2 : 1)} MB`;
export const tick = () => new Promise(r => setTimeout(r));
export const plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;

export function el(tag, props = {}, ...kids) {
  const n = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (v == null || v === false) continue;
    if (k === 'class') n.className = v;
    else if (k === 'style') n.style.cssText = v;
    else if (k.startsWith('on')) n.addEventListener(k.slice(2), v);
    else if (k in n && k !== 'list' && k !== 'form') n[k] = v;
    else n.setAttribute(k, v === true ? '' : v);
  }
  n.append(...kids.flat().filter(k => k != null && k !== false));
  return n;
}

// "1-3, 5, 8-" -> [[0,1,2],[4],[7,...]]
export function parseRanges(text, count) {
  const out = [];
  for (const part of text.replace(/\s*[-–]\s*/g, '-').split(/[,;\s]+/).filter(Boolean)) {
    const m = part.match(/^(\d*)(-?)(\d*)$/);
    if (!m || (!m[1] && !m[3])) throw new Error(`“${part}” is not a page range. Try something like 1-3, 5.`);
    const a = m[1] ? +m[1] : 1, b = m[2] ? (m[3] ? +m[3] : count) : a;
    if (a < 1 || b < 1 || a > count || b > count) throw new Error(`“${part}” is outside this PDF, which has ${plural(count, 'page')}.`);
    const r = [], step = a <= b ? 1 : -1;
    for (let i = a; i !== b + step; i += step) r.push(i - 1);
    out.push(r);
  }
  if (!out.length) throw new Error('Type the pages you want, for example 1-3, 5.');
  return out;
}

/* ---------- pictures ---------- */
export async function decodeImage(blob) {
  try { return await createImageBitmap(blob, { imageOrientation: 'from-image' }); } catch { /* try <img> */ }
  const url = URL.createObjectURL(blob);
  try { const i = new Image(); i.src = url; await i.decode(); return i; }
  catch { throw new Error(`${blob.name ? `“${blob.name}”` : 'This picture'} could not be opened. Your browser may not support this picture format.`); }
  finally { URL.revokeObjectURL(url); }
}
// A JPEG can go in untouched only when it carries no EXIF turn and is not CMYK.
function plainJpeg(b) {
  let i = 2;
  while (i < b.length - 9 && b[i] === 0xff) {
    const m = b[i + 1], len = b[i + 2] << 8 | b[i + 3];
    if (m === 0xe1) return false;
    if (m >= 0xc0 && m <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(m)) return b[i + 9] !== 4;
    i += 2 + len;
  }
  return false;
}
export async function embedImage(doc, blob) {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  const photo = bytes[0] === 0xff && bytes[1] === 0xd8;
  if (photo && plainJpeg(bytes)) return doc.embedJpg(bytes);
  const img = await decodeImage(blob), w = img.width || 1000, h = img.height || 1000;
  const k = Math.min(1, Math.sqrt(MAX_AREA / (w * h)));
  const c = el('canvas', { width: Math.round(w * k), height: Math.round(h * k) }), x = c.getContext('2d');
  if (photo) { x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); }
  x.drawImage(img, 0, 0, c.width, c.height);
  return photo ? doc.embedJpg(await canvasBytes(c, 'image/jpeg', .92)) : doc.embedPng(await canvasBytes(c));
}

/* ---------- fonts: real text where the font has the letters, a picture where it doesn't ---------- */
export const FAMILIES = { arimo: 'Arimo', tinos: 'Tinos', carlito: 'Carlito', cousine: 'Cousine' };
const fontBytes = {};
const fontData = key => fontBytes[key] ??= fetch(asset(`vendor/fonts/${key}.ttf`)).then(async r => {
  if (!r.ok) throw 0;
  return new Uint8Array(await r.arrayBuffer());
}).catch(() => { delete fontBytes[key]; throw new Error('A font could not load. Check your connection and try again.'); });

export async function fontSet(doc) {
  const kit = await need.fontkit();
  doc.registerFontkit(kit);
  const cache = {};
  return (family = 'arimo', bold = false, italic = false) => {
    const key = `${family}-${(bold ? 'b' : '') + (italic ? 'i' : '') || 'r'}`;
    return cache[key] ??= (async () => {
      const data = await fontData(key), raw = kit.create(data);
      const font = await doc.embedFont(data, { subset: true, features: { liga: false, clig: false, dlig: false, kern: false } });
      return { font, chars: new Set(raw.characterSet), asc: raw.ascent / raw.unitsPerEm, desc: -raw.descent / raw.unitsPerEm };
    })();
  };
}
export const covers = (f, s) => { for (const ch of s) if (!f.chars.has(ch.codePointAt(0))) return false; return true; };

export function textPicture(text, { size: s, family = 'arimo', bold, italic, color = '#000' }) {
  const k = 4, css = `${italic ? 'italic ' : ''}${bold ? '700 ' : ''}${s * k}px ${FAMILIES[family]}, "Segoe UI", "Noto Sans", sans-serif`;
  const c = el('canvas'), x = c.getContext('2d');
  x.font = css;
  c.width = Math.ceil(x.measureText(text).width) + 2; c.height = Math.ceil(s * k * 1.5);
  x.font = css; x.fillStyle = color; x.fillText(text, 0, s * k * 1.1);
  return { canvas: c, width: c.width / k, height: c.height / k, below: c.height / k - s * 1.1 };
}
export const hex = h => { const n = parseInt(h.slice(1), 16); return window.PDFLib.rgb((n >> 16) / 255, (n >> 8 & 255) / 255, (n & 255) / 255); };

// One line of text from a baseline point, with rotation (degrees) and opacity.
export async function putText(doc, page, fonts, text, o) {
  const rotate = window.PDFLib.degrees(o.angle || 0), opacity = o.opacity ?? 1;
  const f = await fonts(o.family, o.bold, o.italic);
  if (covers(f, text)) return page.drawText(text, { x: o.x, y: o.y, size: o.size, font: f.font, color: hex(o.color || '#000000'), opacity, rotate });
  const p = textPicture(text, o), a = (o.angle || 0) * Math.PI / 180;
  const img = await doc.embedPng(await canvasBytes(p.canvas));
  page.drawImage(img, { x: o.x + Math.sin(a) * p.below, y: o.y - Math.cos(a) * p.below, width: p.width, height: p.height, opacity, rotate });
}
export async function textWidth(fonts, text, o) {
  const f = await fonts(o.family, o.bold, o.italic);
  return covers(f, text) ? f.font.widthOfTextAtSize(text, o.size) : textPicture(text, o).width;
}

/* ---------- draw on the page as the reader sees it, whatever its rotation or crop ---------- */
export function pageBox(page) {
  const { x, y, width: w, height: h } = page.getCropBox(), r = ((page.getRotation().angle % 360) + 360) % 360;
  return { x, y, w, h, r, width: r % 180 ? h : w, height: r % 180 ? w : h };
}
export async function upright(page, draw) {
  const { pushGraphicsState, popGraphicsState, concatTransformationMatrix } = window.PDFLib, b = pageBox(page);
  const m = {
    0: [1, 0, 0, 1, b.x, b.y], 90: [0, 1, -1, 0, b.x + b.w, b.y],
    180: [-1, 0, 0, -1, b.x + b.w, b.y + b.h], 270: [0, -1, 1, 0, b.x, b.y + b.h],
  }[b.r];
  page.pushOperators(pushGraphicsState(), concatTransformationMatrix(...m));
  await draw(b.width, b.height);
  page.pushOperators(popGraphicsState());
}
