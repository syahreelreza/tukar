// Page editor used by Edit, Sign and Redact. Positions are in PDF points from the top left of the page as seen.
import { el, need, viewPdf, closePdf, loadPdf, renderPage, canvasBytes, pdfBlob, embedImage, fontSet, putText, upright, hex, decodeImage } from './lib.js';
import { loadFaces } from './office.js';

const LINE = 1.2, BASE = .946; // line height, and where the baseline sits in the first line (Arimo)
let uid = 0;

export async function openEditor(root, f, mode, { icon, fail }) {
  await loadFaces();
  const pdf = await viewPdf(f.bytes), pages = [];
  let items = [], undo = [], selected = null, tool = mode === 'redact' ? 'redact' : null, colour = '#111111', size = 14, signature = null;
  const snap = () => { undo.push(items.map(i => ({ ...i }))); if (undo.length > 60) undo.shift(); back.disabled = false; };

  /* ---- toolbar ---- */
  const bar = el('div', { class: 'ed-bar', role: 'toolbar', 'aria-label': 'Editing tools' });
  const modes = {}, hint = el('p', { class: 'ed-hint', role: 'status' });
  const button = (id, label, ic, fn) => { const b = el('button', { type: 'button', class: 'tool-btn', onclick: fn, title: label }, icon(ic), el('span', {}, label)); if (id) modes[id] = b; return b; };
  const setTool = t => {
    tool = t; for (const [k, b] of Object.entries(modes)) b.setAttribute('aria-pressed', k === t);
    root.classList.toggle('placing', !!t);
    hint.textContent = { text: 'Click where the text should go.', tick: 'Click where the tick should go.', cross: 'Click where the cross should go.', date: 'Click where the date should go.', cover: 'Drag over what you want to cover with white.', highlight: 'Drag over the words to highlight.', redact: matchMedia('(pointer: coarse)').matches ? 'Drag over everything you want to black out. To scroll, tap “Black out” to switch it off.' : 'Drag over everything you want to black out.', sign: 'Click where the signature should go.' }[t] || 'Drag things to move them. Pull the corner to resize.';
  };
  const toggle = t => () => setTool(tool === t ? null : t);
  const pic = el('input', { type: 'file', accept: 'image/*', hidden: true, onchange: async () => {
    const file = pic.files[0]; pic.value = ''; if (!file) return;
    try { const im = await decodeImage(file); addImage(file, im.width, im.height, 180); } catch (e) { fail(e); }
  } });
  if (mode === 'sign') bar.append(button('sign', 'Signature', 'sign', () => signature ? toggle('sign')() : signDialog()), button(null, 'New signature', 'edit', () => signDialog()));
  if (mode !== 'redact') bar.append(button('text', 'Text', 'text', toggle('text')), button('date', 'Date', 'date', toggle('date')), button('tick', 'Tick', 'tick', toggle('tick')));
  if (mode === 'edit') bar.append(button('cross', 'Cross', 'close', toggle('cross')), button('highlight', 'Highlight', 'highlight', toggle('highlight')), button('cover', 'White out', 'cover', toggle('cover')), button(null, 'Picture', 'jpg-to-pdf', () => pic.click()), pic);
  if (mode === 'redact') bar.append(button('redact', 'Black out', 'redact', toggle('redact')));
  const ink = el('input', { type: 'color', value: colour, 'aria-label': 'Colour', oninput: () => { colour = ink.value; if (selected && 'color' in selected) { selected.color = colour; draw(selected); } }, onpointerdown: () => selected && snap() });
  const pt = el('input', { type: 'number', min: 5, max: 144, value: size, 'aria-label': 'Text size', onchange: () => { size = Math.min(144, Math.max(5, +pt.value || 14)); pt.value = size; if (selected?.size) { snap(); selected.size = size; draw(selected); } } });
  const back = el('button', { type: 'button', class: 'tool-btn', disabled: true, onclick: () => { items = undo.pop() || items; back.disabled = !undo.length; redraw(); } }, icon('undo'), el('span', {}, 'Undo'));
  const every = button(null, 'Put on every page', 'organise', () => { if (!selected) return; snap(); const s = selected; pages.forEach((p, n) => { if (n !== s.page) items.push({ ...s, id: ++uid, page: n, x: Math.min(s.x, p.w - 10), y: Math.min(s.y, p.h - 10) }); }); redraw(); });
  const del = button(null, 'Delete', 'bin', () => remove());
  if (mode !== 'redact') bar.append(el('span', { class: 'ed-set' }, ink, pt));
  bar.append(back, every, del);
  const strip = el('div', { class: 'ed-pages' });
  root.append(bar, hint, strip);

  /* ---- pages ---- */
  const seen = new IntersectionObserver(es => es.forEach(async e => {
    const p = pages[e.target.dataset.n]; p.near = e.isIntersecting;
    if (!e.isIntersecting || p.done) return;
    p.done = true;
    try { const c = await renderPage(await pdf.getPage(+e.target.dataset.n + 1), Math.min(3, p.node.clientWidth / p.w * Math.max(1.5, devicePixelRatio))); c.setAttribute('aria-hidden', 'true'); p.node.prepend(c); } catch (x) { p.done = false; fail(x); }
  }), { rootMargin: '600px' });
  const fit = new ResizeObserver(es => es.forEach(e => e.target.style.setProperty('--s', e.target.clientWidth / pages[e.target.dataset.n].w)));
  for (let n = 0; n < pdf.numPages; n++) {
    const vp = (await pdf.getPage(n + 1)).getViewport({ scale: 1 });
    const node = el('div', { class: 'ed-page', style: `aspect-ratio:${vp.width}/${vp.height};max-width:${Math.round(vp.width * 1.45)}px` }); node.dataset.n = n;
    pages.push({ node, w: vp.width, h: vp.height });
    strip.append(el('p', { class: 'ed-no' }, `Page ${n + 1} of ${pdf.numPages}`), node); seen.observe(node); fit.observe(node);
    node.addEventListener('pointerdown', e => press(e, n));
  }
  const point = (e, n) => { const r = pages[n].node.getBoundingClientRect(), k = pages[n].w / r.width; return [(e.clientX - r.left) * k, (e.clientY - r.top) * k]; };
  const current = () => { let best = 0, d = Infinity; pages.forEach((p, n) => { const r = p.node.getBoundingClientRect(), m = Math.abs((r.top + r.bottom) / 2 - innerHeight / 2); if (m < d) { d = m; best = n; } }); return best; };

  /* ---- items ---- */
  function add(i) { snap(); i.id = ++uid; items.push(i); draw(i); select(i); return i; }
  function remove(i = selected) { if (!i) return; snap(); items = items.filter(x => x !== i); node(i)?.remove(); select(null); }
  const node = i => root.querySelector(`[data-item="${i.id}"]`);
  function redraw() { root.querySelectorAll('.ed-item').forEach(n => n.remove()); items.forEach(draw); select(null); }
  function select(i) {
    if (selected && selected !== i) { const n = node(selected); n?.classList.remove('on'); if (n && selected.type === 'text') { n.firstChild.contentEditable = 'false'; if (!selected.text.trim()) { items = items.filter(x => x !== selected); n.remove(); } } }
    selected = i; del.disabled = !i; every.disabled = !i || pages.length < 2;
    if (i) { const n = node(i); n?.classList.add('on'); if (i.color && i.type === 'text') ink.value = colour = i.color; if (i.size) pt.value = size = i.size; }
  }
  function draw(i) {
    let n = node(i);
    if (!n) {
      n = el('div', { class: `ed-item ${i.type}`, tabIndex: 0 }); n.dataset.item = i.id;
      if (i.type === 'text') n.append(el('div', { class: 'ed-text', spellcheck: false }));
      if (i.type === 'image') n.append(el('img', { src: i.url, alt: i.label || 'Picture', draggable: false }));
      n.append(el('i', { class: 'ed-grip' }));
      pages[i.page].node.append(n);
      if (i.type === 'text') { const t = n.firstChild; t.textContent = i.text; t.addEventListener('input', () => { i.text = t.innerText.replace(/\n$/, ''); }); t.addEventListener('paste', e => { e.preventDefault(); document.execCommand('insertText', false, e.clipboardData.getData('text/plain')); }); }
      n.addEventListener('pointerdown', e => hold(e, i, n));
      n.addEventListener('focus', () => select(i));
      n.addEventListener('keydown', e => {
        if (n.firstChild.isContentEditable) { if (e.key === 'Escape') { n.firstChild.contentEditable = 'false'; n.focus(); } return; }
        const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
        if (d) { e.preventDefault(); if (!e.repeat) snap(); i.x += d[0] * (e.shiftKey ? 10 : 1); i.y += d[1] * (e.shiftKey ? 10 : 1); draw(i); }
        if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); remove(i); }
        if (e.key === 'Enter' && i.type === 'text') { e.preventDefault(); type(i); }
      });
    }
    const u = v => `calc(var(--s) * ${v}px)`;
    n.style.left = u(i.x); n.style.top = u(i.y);
    if (i.type === 'text') { n.style.fontSize = u(i.size); n.style.color = i.color; } else { n.style.width = u(i.w); n.style.height = u(i.h); }
    if (i.type === 'box') n.style.background = i.fill;
    if (i.type === 'box' && i.multiply) n.style.mixBlendMode = 'multiply';
  }
  function type(i) { select(i); const t = node(i).firstChild; t.contentEditable = 'true'; t.focus(); const r = document.createRange(); r.selectNodeContents(t); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
  function hold(e, i, n) {
    if (n.firstChild?.isContentEditable && e.target !== n.lastChild) { e.stopPropagation(); return; }
    if (tool === 'redact' || tool === 'cover' || tool === 'highlight') return; // start a new box on top
    e.stopPropagation(); e.preventDefault();
    const was = selected === i, grip = e.target === n.lastChild, [sx, sy] = point(e, i.page), o = { ...i }; let moved = false;
    select(i); n.focus({ preventScroll: true });
    const move = ev => {
      const [x, y] = point(ev, i.page), dx = x - sx, dy = y - sy, P = pages[i.page];
      if (!moved) { if (Math.hypot(dx, dy) < 2) return; moved = true; snap(); undo.at(-1).find(q => q.id === i.id) && Object.assign(undo.at(-1).find(q => q.id === i.id), o); }
      if (grip && i.type === 'text') { i.size = Math.round(Math.min(144, Math.max(5, o.size * (1 + dy / (n.offsetHeight / (P.node.clientWidth / P.w)))))); pt.value = size = i.size; }
      else if (grip && i.type === 'image') { i.w = Math.max(10, o.w + dx); i.h = i.w * o.h / o.w; }
      else if (grip) { i.w = Math.max(4, o.w + dx); i.h = Math.max(4, o.h + dy); }
      else { i.x = Math.min(P.w - 8, Math.max(-(o.w || 20) + 8, o.x + dx)); i.y = Math.min(P.h - 8, Math.max(-(o.h || 0), o.y + dy)); }
      draw(i);
    };
    const up = () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); removeEventListener('pointercancel', up); if (!moved && was && i.type === 'text') type(i); };
    addEventListener('pointermove', move); addEventListener('pointerup', up); addEventListener('pointercancel', up);
  }
  function addImage(blob, w, h, width, label, at) {
    const page = at?.page ?? current(), P = pages[page], W = Math.min(width, P.w * .6), H = W * h / w;
    add({ type: 'image', page, blob, label, url: URL.createObjectURL(blob), w: W, h: H, x: at ? at.x - W / 2 : (P.w - W) / 2, y: at ? at.y - H / 2 : P.h * .4 }); setTool(null);
  }
  function press(e, page) {
    if (e.button) return;
    const [x, y] = point(e, page);
    if (!tool) { select(null); return; }
    e.preventDefault();
    if (tool === 'sign') return addImage(signature.blob, signature.w, signature.h, 160, 'Signature', { page, x, y });
    const word = { text: '', tick: '✓', cross: '✗', date: new Date().toLocaleDateString(undefined, { day: 'numeric', month: 'long', year: 'numeric' }) }[tool];
    if (word !== undefined) {
      const sz = tool === 'tick' || tool === 'cross' ? Math.max(size, 18) : size;
      const i = add({ type: 'text', page, x: tool === 'text' || tool === 'date' ? x : x - sz * .4, y: y - sz * .6, text: word, size: sz, color: colour });
      if (tool === 'text') { setTool(null); type(i); } return;
    }
    const look = { cover: { fill: '#ffffff' }, highlight: { fill: '#ffe14d', multiply: true }, redact: { fill: '#000000' } }[tool];
    const i = add({ type: 'box', page, x, y, w: 1, h: 1, ...look });
    const move = ev => { const [a, b] = point(ev, page), P = pages[page], ax = Math.min(P.w, Math.max(0, a)), by = Math.min(P.h, Math.max(0, b)); i.x = Math.min(x, ax); i.y = Math.min(y, by); i.w = Math.abs(ax - x); i.h = Math.abs(by - y); draw(i); };
    const up = () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); removeEventListener('pointercancel', up); if (i.w < 3 || i.h < 3) { items = items.filter(q => q !== i); node(i)?.remove(); undo.pop(); back.disabled = !undo.length; select([...items].reverse().find(q => q.page === page && q.type === 'box' && x >= q.x && x <= q.x + q.w && y >= q.y && y <= q.y + q.h) || null); } };
    addEventListener('pointermove', move); addEventListener('pointerup', up); addEventListener('pointercancel', up);
  }

  /* ---- signature ---- */
  function signDialog() {
    const pad = el('canvas', { width: 900, height: 320, class: 'pad', 'aria-label': 'Draw your signature here' }), x = pad.getContext('2d');
    let inked = false, way = 'draw', last = null, upload = null;
    const begin = e => { e.preventDefault(); pad.setPointerCapture(e.pointerId); last = at(e); dot(last); inked = true; };
    const at = e => { const r = pad.getBoundingClientRect(); return [(e.clientX - r.left) * 900 / r.width, (e.clientY - r.top) * 320 / r.height]; };
    const pen = () => document.querySelector('input[name=pen]:checked')?.value || '#14213d';
    const dot = p => { x.fillStyle = pen(); x.beginPath(); x.arc(p[0], p[1], 3, 0, 7); x.fill(); };
    pad.addEventListener('pointerdown', begin);
    pad.addEventListener('pointermove', e => { if (!last) return; for (const q of e.getCoalescedEvents?.() || [e]) { const p = at(q), m = [(last[0] + p[0]) / 2, (last[1] + p[1]) / 2]; x.strokeStyle = pen(); x.lineWidth = 6; x.lineCap = x.lineJoin = 'round'; x.beginPath(); x.moveTo(...last); x.quadraticCurveTo(...m, ...p); x.stroke(); last = p; } });
    for (const ev of ['pointerup', 'pointercancel']) pad.addEventListener(ev, () => last = null);
    const name = el('input', { type: 'text', id: 'sig-name', maxLength: 60, placeholder: 'Your name', class: 'sig-type' });
    const file = el('input', { type: 'file', accept: 'image/*', id: 'sig-file', onchange: () => { upload = file.files[0]; } });
    const clean = el('input', { type: 'checkbox', checked: true });
    const panes = {
      draw: el('div', {}, pad, el('button', { type: 'button', class: 'link', onclick: () => { x.clearRect(0, 0, 900, 320); inked = false; } }, 'Clear')),
      type: el('div', { hidden: true }, el('label', { htmlFor: 'sig-name' }, 'Type your name'), name),
      upload: el('div', { hidden: true }, el('label', { htmlFor: 'sig-file' }, 'Photo or scan of your signature or stamp'), file, el('label', { class: 'check' }, clean, 'Remove the paper behind it')),
    };
    const tabs = el('div', { class: 'pick' }, [['draw', 'Draw'], ['type', 'Type'], ['upload', 'Upload']].map(([k, t]) => el('label', {}, el('input', { type: 'radio', name: 'way', checked: k === 'draw', onchange: () => { way = k; for (const q in panes) panes[q].hidden = q !== k; } }), el('span', {}, t))));
    const pens = el('div', { class: 'pick pens' }, [['#14213d', 'Dark ink'], ['#1a3fb0', 'Blue ink']].map(([c, t], i) => el('label', {}, el('input', { type: 'radio', name: 'pen', value: c, checked: !i }), el('span', {}, t))));
    const err = el('p', { class: 'error', role: 'alert' });
    const dlg = el('dialog', { class: 'sheet-dlg', 'aria-label': 'Your signature' }, el('h2', {}, 'Your signature'), tabs, panes.draw, panes.type, panes.upload, pens, err,
      el('div', { class: 'row' }, el('button', { type: 'button', class: 'plain', onclick: () => dlg.close() }, 'Cancel'), el('button', { type: 'button', class: 'main', onclick: async () => {
        try {
          let c;
          if (way === 'draw') { if (!inked) throw new Error('Draw your signature first.'); c = pad; }
          else if (way === 'type') {
            if (!name.value.trim()) throw new Error('Type your name first.');
            const font = 'italic 150px "Segoe Script","Snell Roundhand","Brush Script MT","Dancing Script",cursive'; c = el('canvas'); let q = c.getContext('2d'); q.font = font; c.width = q.measureText(name.value).width + 120; c.height = 320; q = c.getContext('2d'); q.font = font; q.fillStyle = pen(); q.fillText(name.value, 50, 200);
          } else {
            if (!upload) throw new Error('Choose a picture first.');
            const im = await decodeImage(upload), k = Math.min(1, 1400 / Math.max(im.width, im.height)); c = el('canvas', { width: Math.round(im.width * k), height: Math.round(im.height * k) }); const q = c.getContext('2d'); q.drawImage(im, 0, 0, c.width, c.height);
            if (clean.checked) { // paper -> see-through: measure each dot against the typical paper brightness
              const d = q.getImageData(0, 0, c.width, c.height), p = d.data, hist = new Uint32Array(256), low = i => Math.min(p[i], p[i + 1], p[i + 2]);
              for (let i = 0; i < p.length; i += 4) hist[low(i)]++;
              let n = 0, paper = 255; while (paper > 60 && (n += hist[paper]) < p.length / 4 * .35) paper--;
              for (let i = 0; i < p.length; i += 4) p[i + 3] *= Math.min(1, Math.max(0, (paper * .88 - low(i)) / (paper * .3)));
              q.putImageData(d, 0, 0);
            }
          }
          const t = trim(c); if (!t) throw new Error('Nothing is left of that picture. Try without removing the paper.');
          signature = { blob: pngNow(t), w: t.width, h: t.height }; dlg.close(); setTool('sign');
        } catch (e) { err.textContent = e.message; }
      } }, 'Use this signature')));
    dlg.addEventListener('close', () => dlg.remove()); document.body.append(dlg); dlg.showModal();
  }
  // toBlob can take a second on a busy page; this is immediate.
  const pngNow = c => new Blob([Uint8Array.from(atob(c.toDataURL('image/png').split(',')[1]), ch => ch.charCodeAt(0))], { type: 'image/png' });
  function trim(c) {
    const { width: w, height: h } = c, d = c.getContext('2d').getImageData(0, 0, w, h).data; let a = w, b = h, r = -1, s = -1;
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (d[(y * w + x) * 4 + 3] > 12) { if (x < a) a = x; if (x > r) r = x; if (y < b) b = y; if (y > s) s = y; }
    if (r < 0) return null;
    const o = el('canvas', { width: r - a + 9, height: s - b + 9 }); o.getContext('2d').drawImage(c, 4 - a, 4 - b); return o;
  }

  select(null); setTool(tool);
  if (mode === 'sign') signDialog();

  return {
    close() { seen.disconnect(); fit.disconnect(); closePdf(pdf); },
    async save(say) {
      select(null);
      if (!items.length) throw new Error({ sign: 'Put your signature on a page first.', redact: 'Drag over something to black out first.' }[mode] || 'Add something to the page first.');
      const L = await need.pdf(), src = await loadPdf(f.bytes);
      if (mode === 'redact') {
        // Marked pages become pictures in a brand new file, so the hidden words are really gone.
        const doc = await L.PDFDocument.create();
        for (let n = 0; n < pages.length; n++) {
          const mine = items.filter(i => i.page === n);
          if (!mine.length) { doc.addPage((await doc.copyPages(src, [n]))[0]); continue; }
          say(`Blacking out page ${n + 1}`, n / pages.length);
          const c = await renderPage(await pdf.getPage(n + 1), 200 / 72), x = c.getContext('2d'), k = c.width / pages[n].w;
          x.fillStyle = '#000'; for (const i of mine) x.fillRect(Math.floor(i.x * k), Math.floor(i.y * k), Math.ceil(i.w * k) + 1, Math.ceil(i.h * k) + 1);
          doc.addPage([pages[n].w, pages[n].h]).drawImage(await doc.embedJpg(await canvasBytes(c, 'image/jpeg', .9)), { x: 0, y: 0, width: pages[n].w, height: pages[n].h });
        }
        return pdfBlob(await doc.save());
      }
      const fonts = await fontSet(src), cache = new Map();
      for (const [n, page] of src.getPages().entries()) {
        const mine = items.filter(i => i.page === n); if (!mine.length) continue;
        say(`Saving page ${n + 1}`, n / pages.length);
        await upright(page, async (W, H) => {
          for (const i of mine) {
            if (i.type === 'box') page.drawRectangle({ x: i.x, y: H - i.y - i.h, width: i.w, height: i.h, color: hex(i.fill), blendMode: i.multiply ? L.BlendMode.Multiply : undefined });
            else if (i.type === 'image') { if (!cache.has(i.blob)) cache.set(i.blob, await embedImage(src, i.blob)); page.drawImage(cache.get(i.blob), { x: i.x, y: H - i.y - i.h, width: i.w, height: i.h }); }
            else for (const [k, t] of i.text.split('\n').entries()) if (t.trim()) await putText(src, page, fonts, t.replace(/\u00a0/g, ' '), { x: i.x, y: H - i.y - i.size * (BASE + k * LINE), size: i.size, color: i.color });
          }
        });
      }
      return pdfBlob(await src.save());
    },
  };
}
