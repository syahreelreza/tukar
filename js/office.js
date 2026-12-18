// Word / Excel -> PDF. The browser lays the document out; we copy every word, line and picture
// from that layout into a PDF, so the text stays real, selectable text.
import { need, asset, fontSet, covers, textPicture, canvasBytes, embedImage, el, tick, FAMILIES } from './lib.js';

const PX = 72 / 96;
let faces;
export const loadFaces = () => faces ??= Promise.all(Object.entries(FAMILIES).flatMap(([k, name]) =>
  [['r', 400, 'normal'], ['b', 700, 'normal'], ['i', 400, 'italic'], ['bi', 700, 'italic']].map(async ([s, weight, style]) =>
    document.fonts.add(await new FontFace(name, `url(${asset(`vendor/fonts/${k}-${s}.ttf`)})`, { weight, style }).load()))
)).catch(() => { faces = null; throw new Error('The fonts could not load. Check your connection and try again.'); });

// Map any font to the closest one we can embed (same letter widths as Arial, Times, Calibri, Courier).
function familyFor(css) {
  const f = css.toLowerCase().split(',')[0];
  if (/carlito|calibri|aptos/.test(f)) return 'carlito';
  if (/cousine|courier|consol|mono/.test(f)) return 'cousine';
  if (/tinos|times|cambria|georgia|garamond|book|roman|palatino|serif/.test(f) && !/sans/.test(f)) return 'tinos';
  return 'arimo';
}
function rgba(css) {
  const [r, g, b, a = 1] = (css.match(/[\d.]+/g) || [0, 0, 0, 0]).map(Number);
  return a === 0 ? null : { r, g, b, a };
}
async function stage(width) {
  await loadFaces();
  const host = el('div', { class: 'print-stage', 'aria-hidden': 'true', style: `width:${width}px` });
  document.body.append(host);
  return host;
}

// Everything drawable under root, in px relative to (ox, oy).
function collect(root, ox, oy, skip = () => false) {
  const items = [], range = document.createRange();
  const walk = node => {
    if (node.nodeType === 3) return text(node);
    if (node.nodeType !== 1 || skip(node) || /^(style|script|svg)$/i.test(node.tagName)) return;
    const cs = getComputedStyle(node);
    if (cs.display === 'none' || cs.visibility === 'hidden') return;
    const bg = rgba(cs.backgroundColor);
    for (const r of cs.display === 'inline' ? node.getClientRects() : [node.getBoundingClientRect()]) {
      const x = r.left - ox, y = r.top - oy, X = x + r.width, Y = y + r.height;
      if (bg && r.width && r.height) items.push({ t: 'rect', x, y, w: r.width, h: r.height, c: bg });
      for (const [s, x1, y1, x2, y2] of [['Top', x, y, X, y], ['Bottom', x, Y, X, Y], ['Left', x, y, x, Y], ['Right', X, y, X, Y]]) {
        const lw = parseFloat(cs[`border${s}Width`]), c = rgba(cs[`border${s}Color`]);
        if (lw > 0 && c && !/none|hidden/.test(cs[`border${s}Style`])) items.push({ t: 'line', x: x1, y: y1, w: x2 - x1, h: y2 - y1, lw, c });
      }
    }
    if (node.tagName === 'IMG') {
      const r = node.getBoundingClientRect();
      if (r.width && r.height && node.naturalWidth) items.push({ t: 'img', x: r.left - ox, y: r.top - oy, w: r.width, h: r.height, src: node.src });
    } else for (const k of node.childNodes) walk(k);
  };
  const text = node => {
    if (!node.data.trim()) return;
    const p = node.parentElement, cs = getComputedStyle(p), size = parseFloat(cs.fontSize), c = rgba(cs.color) || { r: 0, g: 0, b: 0, a: 1 };
    const style = { size, bold: +cs.fontWeight >= 600, italic: cs.fontStyle !== 'normal', family: familyFor(cs.fontFamily), c };
    const deco = cs.textDecorationLine + (p.closest('u,a[href]') ? ' underline' : '');
    const put = (s, r) => {
      const x = r.left - ox, y = r.top - oy;
      items.push({ t: 'text', s: cs.textTransform === 'uppercase' ? s.toUpperCase() : s, x, y, w: r.width, h: r.height, ...style });
      for (const [d, at] of [['underline', .9], ['line-through', .55]])
        if (deco.includes(d)) items.push({ t: 'line', x, y: y + r.height * at, w: r.width, h: 0, lw: Math.max(.7, size / 16), c });
    };
    for (const m of node.data.matchAll(/\S+/g)) {
      range.setStart(node, m.index); range.setEnd(node, m.index + m[0].length);
      const rs = [...range.getClientRects()].filter(r => r.width > 0);
      if (rs.length === 1) { put(m[0], rs[0]); continue; }
      let cur = null, i = m.index; // the word is broken over lines: gather letters by line
      for (const ch of m[0]) {
        range.setStart(node, i); range.setEnd(node, i += ch.length);
        const r = range.getBoundingClientRect(); if (!r.width) continue;
        if (cur && Math.abs(cur.r.top - r.top) < 2) { cur.s += ch; cur.r = new DOMRect(cur.r.left, cur.r.top, r.right - cur.r.left, cur.r.height); }
        else { if (cur) put(cur.s, cur.r); cur = { s: ch, r }; }
      }
      if (cur) put(cur.s, cur.r);
    }
  };
  walk(root);
  return items;
}

// Page breaks that never cut through a line of text, a picture or a table row.
function paginate(items, height, top, rows) {
  const solid = [...items.filter(i => i.t === 'text' || i.t === 'img').map(i => [i.y, i.y + i.h]), ...rows]
    .filter(([a, b]) => b - a <= height).sort((a, b) => a[0] - b[0]);
  const end = items.reduce((m, i) => i.t === 'rect' ? m : Math.max(m, i.y + i.h), top), pages = [];
  let from = top;
  while (end - from > height + 1) {
    let cut = from + height, moved = true;
    while (moved) {
      moved = false;
      for (const [a, b] of solid) if (a < cut - .5 && b > cut + .5 && a > from + 1) { cut = a; moved = true; }
    }
    pages.push([from, cut]);
    const next = solid.find(([a]) => a >= cut - .5); // no blank gap at the top of the next page
    from = next && next[0] - cut < height ? Math.max(cut, next[0] - 1) : cut;
  }
  return [...pages, [from, Math.max(end, from) + 1]];
}

async function painter(doc) {
  const fonts = await fontSet(doc), { rgb } = await need.pdf(), pics = new Map();
  const col = c => rgb(c.r / 255, c.g / 255, c.b / 255);
  // dx, dy shift items (px); k turns px into points; clip is the visible band (px).
  return async (page, items, dx, dy, k, [lo, hi] = [-1e9, 1e9]) => {
    const H = page.getHeight(), X = v => (v + dx) * k, Y = v => H - (v + dy) * k;
    for (const pass of ['rect', 'img', 'line', 'text']) for (const i of items) {
      if (i.t !== pass) continue;
      let a = i.y, b = i.y + i.h;
      if (pass === 'text' || pass === 'img') { const mid = (a + b) / 2; if (mid < lo || mid >= hi) continue; }
      else {
        if (b < lo - .5 || a > hi + .5) continue;
        a = Math.max(a, lo); b = Math.max(a, Math.min(b, hi));
        if (i.h > 1 && b - a < .5) continue;
      }
      if (pass === 'rect') page.drawRectangle({ x: X(i.x), y: Y(b), width: i.w * k, height: (b - a) * k, color: col(i.c), opacity: i.c.a });
      else if (pass === 'line') page.drawLine({ start: { x: X(i.x), y: Y(a) }, end: { x: X(i.x + i.w), y: Y(b) }, thickness: i.lw * k, color: col(i.c) });
      else if (pass === 'img') {
        if (!pics.has(i.src)) pics.set(i.src, await fetch(i.src).then(r => r.blob()).then(x => embedImage(doc, x)).catch(() => null));
        const p = pics.get(i.src);
        if (p) page.drawImage(p, { x: X(i.x), y: Y(b), width: i.w * k, height: i.h * k });
      } else {
        const f = await fonts(i.family, i.bold, i.italic), size = i.size * k, s = i.s.replace(/[\u200b\u2060\ufeff\u00ad]/g, '');
        if (!s) continue;
        const y = Y(i.y + i.h * f.asc / (f.asc + f.desc));
        if (covers(f, s)) page.drawText(s + ' ', { x: X(i.x), y, size, font: f.font, color: col(i.c) });
        else {
          const t = textPicture(s, { ...i, size, color: `rgb(${i.c.r},${i.c.g},${i.c.b})` });
          page.drawImage(await doc.embedPng(await canvasBytes(t.canvas)), { x: X(i.x), y: y - t.below, width: t.width, height: t.height });
        }
      }
    }
  };
}
const rowsOf = (root, oy) => [...root.querySelectorAll('tr')].map(r => r.getBoundingClientRect()).map(r => [r.top - oy, r.bottom - oy]);

/* ---------- Word ---------- */
const roman = n => [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]
  .reduce((s, [v, r]) => { while (n >= v) { s += r; n -= v; } return s; }, '');
const alpha = n => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + n % 26) + s; n = Math.floor(n / 26); } return s; };
function number(n, style) {
  const s = /alpha|latin/.test(style) ? alpha(n) : /roman/.test(style) ? roman(n) : /zero/.test(style) ? String(n).padStart(2, '0') : /none/.test(style) ? '' : String(n);
  return /upper/.test(style) ? s.toUpperCase() : s;
}
// List numbers live in CSS ::before, which can't be measured. Work them out and insert real text.
function realNumbers(root) {
  const c = {}, jobs = [];
  const each = (s, fn) => { for (const m of (s || '').matchAll(/([^\s]+)\s+(-?\d+)/g)) fn(m[1], +m[2]); };
  const apply = cs => {
    each(cs.counterReset, (k, v) => c[k] = v);
    each(cs.counterIncrement, (k, v) => c[k] = (c[k] || 0) + v);
    each(cs.counterSet, (k, v) => c[k] = v);
  };
  for (const n of root.querySelectorAll('*')) {
    apply(getComputedStyle(n));
    const cs = getComputedStyle(n, '::before');
    if (!cs.content || cs.content === 'none' || cs.content === 'normal') continue;
    apply(cs);
    let s = '';
    for (const m of cs.content.matchAll(/counter\(([^,)]+)(?:,\s*([^)]+))?\)|"((?:[^"\\]|\\.)*)"/g))
      s += m[1] ? number(c[m[1].trim()] || 0, m[2] || 'decimal')
        : m[3].replace(/\\([0-9a-f]{1,6}) ?/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/\\(.)/g, '$1');
    s = s.replace(/[\uf000-\uf0ff]/g, ch => ({ '\uf0a7': '▪', '\uf0d8': '➢', '\uf0fc': '✓', '\uf06f': '○' }[ch] || '•')).replace(/\t/g, '\u00a0\u00a0');
    if (s.trim()) jobs.push([n, s, Object.fromEntries(['display', 'width', 'minWidth', 'textIndent', 'fontWeight', 'fontStyle', 'fontSize', 'color'].map(k => [k, cs[k]]))]);
  }
  for (const [n, s, style] of jobs) {
    n.classList.add('no-before');
    const sp = el('span', {}, s); Object.assign(sp.style, style, { whiteSpace: 'pre' });
    n.prepend(sp);
  }
}

export async function wordToPdf(blob, doc, say = () => { }) {
  say('Reading the document');
  const head = new Uint8Array(await blob.slice(0, 2).arrayBuffer());
  if (head[0] === 0xd0) throw new Error('This is an older .doc file or is locked with a password. Open it in Word, save it as a normal .docx, then try again.');
  if (head[0] !== 0x50) throw new Error('This does not look like a Word .docx file.');
  const view = await need.docxView(), host = await stage(1400);
  try {
    const css = el('div'), body = el('div');
    host.append(css, body);
    await view.renderAsync(blob, body, css, { inWrapper: false, useBase64URL: false, experimental: true })
      .catch(() => { throw new Error('This Word file could not be read. It may be damaged.'); });
    const all = [...body.querySelectorAll('*')], ff = all.map(n => FAMILIES[familyFor(getComputedStyle(n).fontFamily)]);
    all.forEach((n, i) => n.style.setProperty('font-family', ff[i], 'important'));
    await Promise.all([...body.querySelectorAll('img')].map(i => i.complete || new Promise(r => { i.onload = i.onerror = r; setTimeout(r, 8000); })));
    realNumbers(body);
    await new Promise(r => setTimeout(r, 700)); // docx-preview sizes tab stops on a timer
    const paint = await painter(doc), sections = [...body.querySelectorAll('section')], before = doc.getPageCount();
    for (const [n, sec] of sections.entries()) {
      say(`Laying out part ${n + 1} of ${sections.length}`); await tick();
      const cs = getComputedStyle(sec), box = sec.getBoundingClientRect(), W = box.width, H = parseFloat(cs.minHeight) || 1123;
      const header = sec.querySelector(':scope > header'), footer = sec.querySelector(':scope > footer');
      const hb = header?.getBoundingClientRect(), fb = footer?.getBoundingClientRect();
      const top = Math.max(parseFloat(cs.paddingTop), hb ? hb.bottom - box.top : 0);
      const bottom = Math.max(parseFloat(cs.paddingBottom), fb ? fb.height : 0);
      const main = collect(sec, box.left, box.top, x => x === header || x === footer).filter(i => !(i.t === 'rect' && i.w === W && i.y === 0));
      const hi = header ? collect(header, box.left, box.top) : [], fi = footer ? collect(footer, box.left, fb.top) : [];
      for (const band of paginate(main, Math.max(80, H - top - bottom), top, rowsOf(sec, box.top))) {
        const page = doc.addPage([W * PX, H * PX]);
        await paint(page, hi, 0, 0, PX);
        await paint(page, main, 0, top - band[0], PX, band);
        if (fb) await paint(page, fi, 0, H - bottom + Math.max(0, bottom - fb.height - 44), PX);
      }
    }
    if (doc.getPageCount() === before) throw new Error('This Word file has no pages to convert.');
  } finally { host.remove(); }
}

/* ---------- Excel ---------- */
async function readBook(blob, X) {
  try {
    if (/\.(csv|tsv|txt)$/i.test(blob.name || '')) return X.read(await blob.text(), { type: 'string', raw: true });
    return X.read(new Uint8Array(await blob.arrayBuffer()), { cellNF: true });
  } catch (e) {
    throw new Error(/password|encrypt/i.test(e.message) ? 'This spreadsheet is locked with a password. Remove it in Excel first.' : 'This spreadsheet could not be read. It may be damaged.');
  }
}
export async function excelToPdf(blob, doc, { orient = 'auto', grid = true } = {}, say = () => { }) {
  say('Reading the spreadsheet');
  const X = await need.xlsx(), book = await readBook(blob, X), paint = await painter(doc), before = doc.getPageCount();
  for (const [si, name] of book.SheetNames.entries()) {
    const sh = book.Sheets[name];
    if (book.Workbook?.Sheets?.[si]?.Hidden || !sh?.['!ref']) continue;
    const used = Object.keys(sh).filter(k => k[0] !== '!' && sh[k].v != null && sh[k].v !== '').map(X.utils.decode_cell);
    if (!used.length) continue;
    const from = X.utils.decode_range(sh['!ref']).s;
    const maxR = used.reduce((m, a) => Math.max(m, a.r), 0), maxC = used.reduce((m, a) => Math.max(m, a.c), 0);
    if ((maxR - from.r) * (maxC - from.c + 1) > 200000) throw new Error(`Sheet “${name}” is too large for one PDF. Split it into smaller sheets first.`);
    say(`Laying out sheet “${name}”`); await tick();
    const host = await stage(9000);
    try {
      const covered = new Set(), span = {};
      for (const m of sh['!merges'] || []) {
        span[`${m.s.r},${m.s.c}`] = m;
        for (let r = m.s.r; r <= Math.min(m.e.r, maxR); r++) for (let c = m.s.c; c <= Math.min(m.e.c, maxC); c++) if (r !== m.s.r || c !== m.s.c) covered.add(`${r},${c}`);
      }
      const tbl = el('table', { class: grid ? 'sheet grid' : 'sheet' }), tb = el('tbody'); tbl.append(tb);
      for (let r = from.r; r <= maxR; r++) {
        if (sh['!rows']?.[r]?.hidden) continue;
        const tr = el('tr');
        for (let c = from.c; c <= maxC; c++) {
          if (covered.has(`${r},${c}`) || sh['!cols']?.[c]?.hidden) continue;
          const cell = sh[X.utils.encode_cell({ r, c })], m = span[`${r},${c}`];
          const td = el('td', { class: m && m.e.c > m.s.c ? 'mid' : cell?.t === 'n' ? 'num' : '' }, cell ? String(X.utils.format_cell(cell) ?? '').trim() : '');
          if (m) { td.colSpan = Math.min(m.e.c, maxC) - c + 1; td.rowSpan = Math.min(m.e.r, maxR) - r + 1; }
          tr.append(td);
        }
        tb.append(tr);
      }
      host.append(tbl); await tick();
      const b = tbl.getBoundingClientRect(), wide = orient === 'landscape' || (orient === 'auto' && b.width > 720);
      const [PW, PH] = wide ? [841.89, 595.28] : [595.28, 841.89], M = 36, TITLE = 24, k = Math.min(PX, (PW - 2 * M) / b.width);
      const items = collect(tbl, b.left, b.top), bands = paginate(items, (PH - 2 * M - TITLE) / k, 0, rowsOf(tbl, b.top));
      for (const [n, band] of bands.entries()) {
        const page = doc.addPage([PW, PH]);
        const label = name + (bands.length > 1 ? ` (${n + 1} of ${bands.length})` : '');
        await paint(page, [{ t: 'text', s: label, x: M / PX, y: M / PX - 4, w: 1, h: 16, size: 13, bold: true, family: 'arimo', c: { r: 60, g: 64, b: 75, a: 1 } }], 0, 0, PX);
        await paint(page, items, M / k, (M + TITLE) / k - band[0], k, band);
        await tick();
      }
    } finally { host.remove(); }
  }
  if (doc.getPageCount() === before) throw new Error('This spreadsheet is empty.');
}
