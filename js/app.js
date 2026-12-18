import { el, viewPdf, closePdf, loadPdf, renderPage, getPdfjs, stem, size, plural, parseRanges, tick } from './lib.js';
import { TOOLS, GROUPS, kindOf, buildPages, zip } from './tools.js';
import { openEditor } from './editor.js';

/* ---------- icons ---------- */
const I = {
  merge: 'M4 3h7v7H4zM13 14h7v7h-7zM14 6h3v5M10 18H7v-5', 'split': 'M8.500 6a2.500 2.500 0 1 1-5 0 2.500 2.500 0 0 1 5 0zM8.500 18a2.500 2.500 0 1 1-5 0 2.500 2.500 0 0 1 5 0zM8 7.500L20 18M8 16.500L20 6', organise: 'M4 4h6v7H4zM14 4h6v7h-6zM4 15h6v5H4zM14 15h6v5h-6z', rotate: 'M19 12a7 7 0 1 1-2-5l2 2M19 4v5h-5',
  'jpg-to-pdf': 'M13 8V3H3v18h10v-5M14 12h7M18 9l3 3-3 3M5.500 16L8 12.500l2.500 3.500M8 8h.01', 'word-to-pdf': 'M13 8V3H3v18h10v-5M14 12h7M18 9l3 3-3 3M5 9l1.500 6L8 11l1.500 4L11 9', 'excel-to-pdf': 'M13 8V3H3v18h10v-5M14 12h7M18 9l3 3-3 3M6 9l4 6M10 9l-4 6', 'pdf-to-word': 'M11 8V3h10v18H11v-5M3 12h7M7 9l3 3-3 3M13 9l1.500 6L16 11l1.500 4L19 9',
  'pdf-to-excel': 'M11 8V3h10v18H11v-5M3 12h7M7 9l3 3-3 3M14 9l4 6M18 9l-4 6', 'pdf-to-powerpoint': 'M11 8V3h10v18H11v-5M3 12h7M7 9l3 3-3 3M14.500 15V9h1.700a1.800 1.800 0 0 1 0 3.600h-1.700', 'pdf-to-jpg': 'M11 8V3h10v18H11v-5M3 12h7M7 9l3 3-3 3M13.500 16l2.500-3.500 2.500 3.500M16 8h.01', 'pdf-to-text': 'M11 8V3h10v18H11v-5M3 12h7M7 9l3 3-3 3M14 9h4M16 9v6', 'scan-to-text': 'M4 8V4h4M16 4h4v4M20 16v4h-4M8 20H4v-4M8 10h8M8 14h5',
  edit: 'M4 20l1-4L16 5l3 3L8 19zM14 7l3 3', sign: 'M3 17c3 0 4-11 7-11s-2 11 1 11 2-5 4-5 0 4 2 4h4M3 21h18', 'page-numbers': 'M6 3h12v18H6zM11 16l1.500-1v4', watermark: 'M12 3c4 5 6 7.500 6 11a6 6 0 0 1-12 0c0-3.500 2-6 6-11z', redact: 'M4 5h16M4 19h10M4 9h16v6H4z',
  protect: 'M5 11h14v10H5zM8 11V8a4 4 0 0 1 8 0v3M12 15v2', unlock: 'M5 11h14v10H5zM8 11V8a4 4 0 0 1 7.500-2M12 15v2', compress: 'M12 3v6M9 6l3 3 3-3M12 21v-6M9 18l3-3 3 3M4 12h16', repair: 'M14 6a4 4 0 0 1 5-3l-3 3 2 2 3-3a4 4 0 0 1-5 5L8 18a2 2 0 0 1-3-3z',
  text: 'M5 6V4h14v2M12 4v16M9 20h6', date: 'M4 6h16v14H4zM4 10h16M8 3v5M16 3v5', tick: 'M5 13l4 4L19 7', close: 'M6 6l12 12M18 6L6 18', highlight: 'M5 20h14M8 15l-1-3 8-8 4 4-8 8z', cover: 'M4 6h16v12H4z', undo: 'M8 5L4 9l4 4M4 9h10a5 5 0 0 1 0 10h-4', bin: 'M5 7h14M10 4h4M7 7l1 13h8l1-13',
  search: 'M17 11a6 6 0 1 1-12 0 6 6 0 0 1 12 0zM15.500 15.500L20 20', shield: 'M12 3l7 3v5c0 5-3 8-7 10-4-2-7-5-7-10V6zM9 12l2 2 4-4', offline: 'M4 4l16 16M4 11a12 12 0 0 1 5-2.800M13 8a12 12 0 0 1 7 3M8 15a6 6 0 0 1 5-1.500M12 19h.01', person: 'M16 8a4 4 0 1 1-8 0 4 4 0 0 1 8 0zM5 20a7 7 0 0 1 14 0',
  upload: 'M12 16V4M7 9l5-5 5 5M4 15v5h16v-5', file: 'M6 3h8l5 5v13H6zM14 3v5h5', back: 'M11 6l-6 6 6 6M5 12h14',
  picture: 'M4 5h16v14H4zM4 16l5-5 4 4 2-2 5 5M15 9h.01', up: 'M12 19V5M6 11l6-6 6 6', down: 'M12 5v14M6 13l6 6 6-6', plus: 'M12 5v14M5 12h14', save: 'M12 4v11M7 11l5 5 5-5M5 20h14', lock: 'M6 11h12v9H6zM9 11V8a3 3 0 0 1 6 0v3',
};
function icon(name) {
  const s = document.createElementNS('http://www.w3.org/2000/svg', 'svg'), p = document.createElementNS(s.namespaceURI, 'path');
  s.setAttribute('viewBox', '0 0 24 24'); s.setAttribute('aria-hidden', 'true'); s.setAttribute('class', 'ic'); p.setAttribute('d', I[name] || I.edit); s.append(p); return s;
}

const tile = name => el('span', { class: 'tile' }, icon(name));
const main = document.getElementById('main');
let carried = [], cleanup = [], visit = 0;
const onLeave = fn => cleanup.push(fn);
const byId = id => TOOLS.find(t => t.id === id);
const friendly = e => {
  console.error(e);
  const m = e?.message || '';
  if (/Invalid PDF|No PDF header|InvalidPDF/i.test(m + e?.name)) return 'This file is damaged or is not really a PDF. Try Repair PDF.';
  if (/allocation|out of memory|Array buffer|Invalid array length/i.test(m)) return 'This file is too large for your browser’s memory. Try a smaller file, or use a computer.';
  return /^[A-Z“].*[.]$/s.test(m) && !/undefined|not a function|Expected|Cannot read/.test(m) ? m : 'Something went wrong with this file. If it opens badly in other apps too, try Repair PDF.';
};

/* ---------- taking in files ---------- */
function askPassword(name, wrong) {
  return new Promise(done => {
    let answer = null;
    const input = el('input', { type: 'password', id: 'ask-pass', autocomplete: 'off', required: true });
    const d = el('dialog', { class: 'sheet-dlg', 'aria-label': 'Password needed' }, el('form', { onsubmit: e => { e.preventDefault(); answer = input.value; d.close(); } },
      el('h2', {}, 'This PDF is locked'), el('p', {}, `Type the password for “${name}”. It is only used on this device.`),
      wrong && el('p', { class: 'error', role: 'alert' }, 'That password did not work. Try again.'), el('label', { htmlFor: 'ask-pass' }, 'Password'), input,
      el('div', { class: 'row' }, el('button', { type: 'button', class: 'plain', onclick: () => d.close() }, 'Cancel'), el('button', { class: 'main' }, 'Open PDF'))));
    d.addEventListener('close', () => { d.remove(); done(answer); });
    document.body.append(d); d.showModal(); input.focus();
  });
}
async function takeIn(file, tool) {
  const f = { file, name: file.name };
  if (kindOf(file) !== 'pdf') return f;
  f.bytes = new Uint8Array(await file.arrayBuffer());
  if (tool.raw) return f;
  const { PasswordException } = await getPdfjs(); let password, wrong = false, view;
  for (; ;) {
    try { view = await viewPdf(f.bytes, password === undefined ? {} : { password }); break; }
    catch (e) {
      if (!(e instanceof PasswordException) && e?.name !== 'PasswordException') throw e;
      password = await askPassword(file.name, wrong); wrong = true;
      if (password === null) return null;
    }
  }
  f.pages = view.numPages; closePdf(view);
  // Locked files are opened up here once, so every tool can work with them.
  const doc = await loadPdf(f.bytes, { ignoreEncryption: true });
  if (doc.isEncrypted || password !== undefined) { f.bytes = await (await loadPdf(f.bytes, { password: password ?? '' })).save(); f.wasLocked = true; }
  return f;
}
function dropArea(box, input, take) {
  let depth = 0; const off = new AbortController(), o = { signal: off.signal };
  addEventListener('dragenter', e => { if (e.dataTransfer?.types.includes('Files')) { depth++; box.classList.add('over'); } }, o);
  addEventListener('dragleave', () => { if (--depth <= 0) { depth = 0; box.classList.remove('over'); } }, o);
  addEventListener('dragover', e => { if (e.dataTransfer?.types.includes('Files')) e.preventDefault(); }, o);
  addEventListener('drop', e => { if (!e.dataTransfer?.files.length) return; e.preventDefault(); depth = 0; box.classList.remove('over'); take([...e.dataTransfer.files]); }, o);
  input.addEventListener('change', () => { const fs = [...input.files]; input.value = ''; if (fs.length) take(fs); }, o);
  onLeave(() => off.abort());
}

/* ---------- home ---------- */
function home() {
  document.title = 'LipatPDF: free PDF tools that run on your device';
  const input = el('input', { type: 'file', id: 'any', multiple: true, class: 'sr', accept: '.pdf,.docx,.xlsx,.xls,.xlsm,.csv,.ods,image/*' });
  const offer = el('div', { class: 'offer', 'aria-live': 'polite' });
  const sheet = el('div', { class: 'drop' }, tile('upload'), el('label', { class: 'main big', htmlFor: 'any' }, 'Choose files'), input, el('p', {}, 'or drop them here. PDF, Word, Excel or pictures.'), offer);
  const take = files => {
    const kinds = new Set(files.map(kindOf)), fits = TOOLS.filter(t => files.every(f => fitsTool(f, t)) && (t.multi || files.length === 1) && (!t.min || files.length >= t.min));
    carried = files; offer.replaceChildren();
    if (!fits.length) { offer.append(el('p', { class: 'error' }, kinds.has('other') ? 'That file type is not supported. Use PDF, Word (.docx), Excel or pictures.' : 'No tool takes that mix of files. Choose one type, or use Merge.')); return; }
    offer.append(el('p', { class: 'got' }, files.length === 1 ? files[0].name : plural(files.length, 'file'), '. What next?'), el('div', { class: 'chips' }, fits.map(t => el('a', { href: '#' + t.id, onclick: () => { keep = true; } }, icon(t.id), t.name))));
  };
  const find = el('input', { type: 'search', id: 'find', placeholder: 'Find a tool, like “sign”', oninput: () => { cat = ''; filter(); } });
  let cat = '';
  const none = el('p', { class: 'none', hidden: true }, 'No tool matches that. Try another word.');
  const groups = GROUPS.map(([id, name]) => el('section', { class: 'group', id: 'g-' + id }, el('h2', {}, name), el('ul', {}, TOOLS.filter(t => t.group === id).map(t => {
    const li = el('li', {}, el('a', { href: '#' + t.id }, tile(t.id), el('span', {}, el('b', {}, t.name), el('small', {}, t.desc)))); li.dataset.q = `${t.name} ${t.desc} ${t.words}`.toLowerCase(); return li;
  }))));
  const tabs = el('div', { class: 'tabs', role: 'group', 'aria-label': 'Show' }, [['', 'All tools'], ...GROUPS].map(([id, name]) => { const b = el('button', { type: 'button', onclick: () => { cat = id; find.value = ''; filter(); } }, name); b.dataset.cat = id; b.setAttribute('aria-pressed', !id); return b; }));
  const facts = [['shield', 'Files stay on your device'], ['offline', 'Works without internet'], ['person', 'Free, no account needed']];
  const filter = () => {
    for (const b of tabs.children) b.setAttribute('aria-pressed', b.dataset.cat === cat);
    const q = find.value.trim().toLowerCase().split(/\s+/); let any = false;
    for (const g of groups) { let n = 0; for (const li of g.querySelectorAll('li')) { li.hidden = !q.every(w => li.dataset.q.includes(w)); n += !li.hidden; } g.hidden = !n || !!cat && g.id !== 'g-' + cat; any ||= !g.hidden; }
    none.hidden = any;
  };
  main.replaceChildren(
    el('section', { class: 'hero' }, el('div', { class: 'wrap' }, el('div', { class: 'say' }, el('h1', {}, 'PDF tools that never upload your files'), el('p', {}, 'Merge, convert, sign and shrink PDFs right in your browser.')), sheet)),
    el('ul', { class: 'facts' }, facts.map(([i, t]) => el('li', {}, icon(i), t))),
    el('section', { class: 'wrap tools', id: 'tools' }, el('div', { class: 'find' }, el('label', { class: 'sr', htmlFor: 'find' }, 'Find a tool'), icon('search'), find), tabs, ...groups, none));
  dropArea(sheet, input, take);
}
let keep = false;
const fitsTool = (f, t) => { const k = kindOf(f); return k !== 'other' && ({ pdf: /\.pdf/, word: /\.docx/, sheet: /\.xlsx/, image: /image\// }[k]).test(t.accept); };

/* ---------- options ---------- */
function optionFields(tool, values, changed) {
  return (tool.options || []).map(o => {
    values[o.id] ??= o.value ?? '';
    const id = 'o-' + o.id, set = v => { values[o.id] = v; changed(); };
    if (o.type === 'pick') return el('fieldset', {}, el('legend', {}, o.label), el('div', { class: 'pick' }, o.of.map(([v, t]) => el('label', {}, el('input', { type: 'radio', name: id, value: v, checked: v === values[o.id], onchange: () => set(v) }), el('span', {}, t)))));
    if (o.type === 'check') return el('label', { class: 'check' }, el('input', { type: 'checkbox', id, checked: values[o.id], onchange: e => set(e.target.checked) }), o.label);
    const out = o.unit && el('output', {}, values[o.id] + o.unit);
    return el('div', { class: 'field' }, el('label', { htmlFor: id }, o.label, ' ', out), el('input', { type: o.type, id, value: values[o.id], min: o.min, max: o.type === 'text' ? null : o.max, maxLength: o.type === 'text' ? o.max : null, autocomplete: o.type === 'password' ? 'new-password' : 'off', oninput: e => { if (out) out.textContent = e.target.value + o.unit; set(e.target.value); } }));
  });
}

/* ---------- a tool page ---------- */
function toolPage(tool) {
  document.title = `${tool.name} | LipatPDF`;
  const here = visit, gone = () => here !== visit;
  let files = [], values = {}, busy = false, view = null;
  const input = el('input', { type: 'file', id: 'files', class: 'sr', accept: tool.accept, multiple: !!tool.multi });
  const error = el('p', { class: 'error', role: 'alert' }), stageBox = el('div', { class: 'stage' });
  const kinds = [/\.pdf/.test(tool.accept) && 'PDF', /\.docx/.test(tool.accept) && 'Word', /\.xlsx/.test(tool.accept) && 'Excel', /image\//.test(tool.accept) && 'picture'].filter(Boolean);
  const noun = kinds.length > 1 ? 'files' : tool.multi ? `${kinds[0] === 'picture' ? 'pictures' : kinds[0] + ' files'}` : `a ${kinds[0]}`;
  const sheet = el('div', { class: 'drop' }, tile('upload'), el('label', { class: 'main big', htmlFor: 'files' }, `Choose ${noun}`), input, el('p', {}, `or drop ${tool.multi ? 'them' : 'it'} here`));
  main.replaceChildren(el('section', { class: 'wrap tool' }, el('a', { class: 'back', href: '#tools' }, icon('back'), 'All tools'), el('div', { class: 'tool-head' }, tile(tool.id), el('div', {}, el('h1', {}, tool.name), el('p', {}, tool.desc + '.'))), sheet, error, stageBox));
  const fail = e => { if (!gone()) error.textContent = friendly(e); };
  onLeave(() => view?.close?.());

  async function take(list) {
    if (busy) return;
    error.textContent = ''; busy = true; stageBox.setAttribute('aria-busy', 'true');
    const bad = [];
    if (!tool.multi) { list = list.slice(0, 1); }
    const fresh = [];
    for (const file of list) {
      if (!fitsTool(file, tool)) { bad.push(/\.doc$/i.test(file.name) ? `“${file.name}” is an old .doc file. Save it as .docx first.` : `“${file.name}” can’t be used with this tool.`); continue; }
      if (!file.size) { bad.push(`“${file.name}” is empty.`); continue; }
      try { const f = await takeIn(file, tool); if (f) fresh.push(f); } catch (e) { bad.push(`${file.name}: ${friendly(e)}`); }
      if (gone()) return;
    }
    busy = false; stageBox.removeAttribute('aria-busy');
    if (bad.length) error.textContent = bad.join(' ');
    if (!fresh.length) return;
    files = tool.multi ? files.concat(fresh) : fresh;
    sheet.hidden = true;
    if (tool.view === 'organise' && view?.add) return view.add(fresh);
    await show();
  }
  dropArea(sheet, input, take);
  const restart = () => { view?.close?.(); view = null; files = []; error.textContent = ''; stageBox.replaceChildren(); sheet.hidden = false; scrollTo({ top: 0 }); };
  const more = () => tool.multi && el('label', { class: 'plain', htmlFor: 'files' }, icon('plus'), 'Add more');

  async function show() {
    view?.close?.(); view = null; stageBox.replaceChildren();
    const go = el('button', { type: 'button', class: 'main big', id: 'go', onclick: () => work() }, tool.action);
    const side = el('aside', { class: 'side' });
    if (tool.view === 'editor') {
      const area = el('div', { class: 'editor' }); stageBox.append(area, el('div', { class: 'sticky' }, el('button', { type: 'button', class: 'plain', onclick: restart }, 'Start again'), go));
      const v = await openEditor(area, files[0], tool.mode, { icon, fail }).catch(e => { fail(e); restart(); }); if (gone()) v?.close(); else view = v; return;
    }
    if (tool.view) { const area = el('div', { class: 'area' }); stageBox.append(el('div', { class: 'cols' }, area, side)); view = await (tool.view === 'split' ? splitView : organiseView)(area, side, tool, files, fail); side.append(go, el('div', { class: 'row' }, more(), el('button', { type: 'button', class: 'plain', onclick: restart }, 'Start again'))); return; }

    const list = el('ol', { class: 'files' });
    const draw = focus => {
      if (!files.length) return restart();
      list.replaceChildren(...files.map((f, i) => {
        const shift = d => { files.splice(i + d, 0, files.splice(i, 1)[0]); draw([i + d, d]); };
        const row = el('li', { draggable: !!tool.sort && files.length > 1 }, icon('file'), el('span', { class: 'fname' }, el('b', {}, f.name), el('small', {}, [f.pages && plural(f.pages, 'page'), size(f.file.size)].filter(Boolean).join(', '))),
          tool.sort && files.length > 1 && [el('button', { type: 'button', class: 'mini', disabled: !i, 'aria-label': `Move ${f.name} up`, onclick: () => shift(-1) }, icon('up')), el('button', { type: 'button', class: 'mini', disabled: i === files.length - 1, 'aria-label': `Move ${f.name} down`, onclick: () => shift(1) }, icon('down'))],
          el('button', { type: 'button', class: 'mini', 'aria-label': `Remove ${f.name}`, onclick: () => { files.splice(i, 1); draw(); changed(); } }, icon('close')));
        row.addEventListener('dragstart', e => { e.dataTransfer.setData('text/plain', i); e.dataTransfer.effectAllowed = 'move'; });
        row.addEventListener('dragover', e => { if (!e.dataTransfer.types.includes('Files')) e.preventDefault(); });
        row.addEventListener('drop', e => { if (e.dataTransfer.files.length) return; e.preventDefault(); const from = +e.dataTransfer.getData('text/plain'); if (files[from]) { files.splice(i, 0, files.splice(from, 1)[0]); draw(); } });
        return row;
      }));
      go.disabled = files.length < (tool.min || 1); need.hidden = !go.disabled;
      if (focus) { const b = list.children[focus[0]].querySelectorAll('.mini'); (focus[1] < 0 ? [b[0], b[1]] : [b[1], b[0]]).find(x => !x.disabled)?.focus(); }
    };
    const need = el('p', { class: 'note' }, `Add at least ${tool.min} files.`);
    const shot = tool.preview && el('div', { class: 'shot', 'aria-label': 'Preview of the first page' });
    let timer, turn = 0;
    const changed = () => {
      if (!shot || !files.length) return; clearTimeout(timer);
      timer = setTimeout(async () => {
        const my = ++turn;
        try { // try it on a copy of the first two pages
          small ??= await (async () => { const d = await loadPdf(files[0].bytes), n = d.getPageCount(); return { ...files[0], bytes: new Uint8Array(await (await buildPages([0, 1].filter(i => i < n).map(index => ({ f: files[0], index })))).arrayBuffer()) }; })();
          const [out] = await tool.run([small], values, () => { }), pdf = await viewPdf(new Uint8Array(await out.blob.arrayBuffer()));
          const c = await renderPage(await pdf.getPage(values.skip && pdf.numPages > 1 ? 2 : 1), 1.2); closePdf(pdf);
          if (my === turn) shot.replaceChildren(c);
        } catch (e) { if (my === turn) shot.replaceChildren(el('p', { class: 'note' }, friendly(e))); }
      }, 250);
    };
    let small = null;
    side.append(...optionFields(tool, values, changed), tool.note ? el('p', { class: 'note' }, tool.note) : '', need, go, el('div', { class: 'row' }, more(), el('button', { type: 'button', class: 'plain', onclick: restart }, 'Start again')));
    stageBox.append(el('div', { class: 'cols' }, el('div', { class: 'area' }, list, shot), side));
    draw(); changed();
  }

  async function work() {
    if (busy) return;
    busy = true; error.textContent = '';
    const label = el('p', { role: 'status' }, 'Starting'), bar = el('progress', { max: 1, 'aria-label': 'Progress' }), panel = el('div', { class: 'working' }, label, bar);
    const kids = [...stageBox.children]; kids.forEach(k => k.hidden = true); stageBox.append(panel);
    const say = (t, p) => { if (t) label.textContent = t; if (p != null) bar.value = p; };
    try {
      await tick();
      const r = view?.save ? await view.save(say) : await tool.run(files, values, say);
      if (gone()) return;
      const outs = Array.isArray(r) ? r : [{ name: `${stem(files[0].name)}-${{ edit: 'edited', sign: 'signed', redact: 'redacted', organise: 'organised', rotate: 'rotated' }[tool.id]}.pdf`, blob: r }];
      panel.remove(); done(outs, kids);
    } catch (e) { panel.remove(); kids.forEach(k => k.hidden = false); fail(e); error.scrollIntoView({ block: 'center' }); }
    finally { busy = false; }
  }

  function done(outs, kids) {
    const urls = [], link = o => { const u = URL.createObjectURL(o.blob); urls.push(u); return u; };
    onLeave(() => urls.forEach(u => URL.revokeObjectURL(u)));
    const title = el('h2', { tabIndex: -1 }, outs.length > 1 ? `Your ${plural(outs.length, 'file')} are ready` : 'Your file is ready');
    const notes = [...new Set(outs.map(o => o.note).filter(Boolean))];
    const all = outs.length > 1 && el('button', { type: 'button', class: 'main big', onclick: async () => { all.disabled = true; all.textContent = 'Packing'; const a = el('a', { href: link({ blob: await zip(outs) }), download: `${stem(files[0].name)}-lipatpdf.zip` }); a.click(); all.disabled = false; all.textContent = 'Download all (.zip)'; } }, 'Download all (.zip)');
    const same = outs.map(o => new File([o.blob], o.name, { type: o.blob.type }));
    const nexts = TOOLS.filter(t => t.id !== tool.id && !['unlock', 'repair'].includes(t.id) && (t.multi || same.length === 1) && (!t.min || same.length >= t.min) && same.every(f => fitsTool(f, t)));
    const box = el('div', { class: 'done' }, title, ...notes.map(n => el('p', {}, n)),
      outs.length === 1 ? el('a', { class: 'main big', href: link(outs[0]), download: outs[0].name }, icon('save'), `Download ${outs[0].name} (${size(outs[0].blob.size)})`) : all,
      outs.length > 1 && el('ul', { class: 'files' }, outs.map(o => el('li', {}, icon('file'), el('span', { class: 'fname' }, el('b', {}, o.name), el('small', {}, size(o.blob.size))), el('a', { class: 'mini', href: link(o), download: o.name, 'aria-label': `Download ${o.name}` }, icon('save'))))),
      el('div', { class: 'row' }, el('button', { type: 'button', class: 'plain', onclick: () => { box.remove(); kids.forEach(k => k.hidden = false); } }, 'Change something'), el('button', { type: 'button', class: 'plain', onclick: restart }, 'Start again')),
      nexts.length > 0 && el('div', { class: 'next' }, el('h3', {}, 'Use the result in another tool'), el('div', { class: 'chips' }, nexts.map(t => el('a', { href: '#' + t.id, onclick: () => { carried = same; keep = true; } }, icon(t.id), t.name)))));
    stageBox.append(box); title.focus({ preventScroll: true }); box.scrollIntoView({ block: 'nearest' });
  }
  if (carried.length) { const c = carried; carried = []; take(c); }
}

/* ---------- page thumbnails ---------- */
function thumbs(fail) {
  const docs = new Map();
  const io = new IntersectionObserver(es => es.forEach(async e => {
    if (!e.isIntersecting) return; io.unobserve(e.target);
    const { f, index } = e.target.page;
    try { docs.has(f) || docs.set(f, viewPdf(f.bytes)); const p = await (await docs.get(f)).getPage(index + 1), vp = p.getViewport({ scale: 1 }); e.target.append(await renderPage(p, 300 / Math.max(vp.width, vp.height))); } catch (x) { fail(x); }
  }), { rootMargin: '400px' });
  return { watch(node, page) { node.page = page; io.observe(node); }, close() { io.disconnect(); docs.forEach(d => d.then(closePdf, () => { })); } };
}
async function organiseView(area, side, tool, files, fail) {
  const t = thumbs(fail), grid = el('ol', { class: 'pages' }); let list = [], before = [];
  const status = el('p', { class: 'note', role: 'status' });
  const undo = el('button', { type: 'button', class: 'plain', disabled: true, onclick: () => { list = before.pop().map(([p, turn]) => { p.turn = turn; return p; }); undo.disabled = !before.length; draw(); } }, icon('undo'), 'Undo');
  const change = fn => { before.push(list.map(p => [p, p.turn])); undo.disabled = false; fn(); draw(); };
  const move = (p, to) => change(() => { const i = list.indexOf(p); list.splice(i, 1); list.splice(to, 0, p); });
  let dragged = null;
  const draw = () => {
    const multi = new Set(list.map(p => p.f)).size > 1;
    grid.replaceChildren(...list.map((p, i) => {
      if (!p.node) {
        const pic = el('div', { class: 'pic' }); t.watch(pic, p);
        p.cap = el('span', {}); p.pic = pic;
        p.node = el('li', { tabIndex: 0, draggable: !tool.rotate }, pic, p.cap, el('div', { class: 'acts' },
          el('button', { type: 'button', class: 'mini', 'aria-label': 'Turn right', title: 'Turn right', onclick: () => change(() => p.turn = (p.turn + 90) % 360) }, icon('rotate')),
          !tool.rotate && el('button', { type: 'button', class: 'mini', 'aria-label': 'Delete page', title: 'Delete page', onclick: () => change(() => list = list.filter(q => q !== p)) }, icon('bin'))));
        if (!tool.rotate) {
          p.node.addEventListener('dragstart', e => { dragged = p; e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', ''); p.node.classList.add('lift'); });
          p.node.addEventListener('dragend', () => { p.node.classList.remove('lift'); dragged = null; });
          p.node.addEventListener('dragover', e => { if (dragged) e.preventDefault(); });
          p.node.addEventListener('drop', e => { if (dragged && dragged !== p) { e.preventDefault(); move(dragged, list.indexOf(p)); } });
          p.node.addEventListener('keydown', e => { if (e.target !== p.node) return; const d = { ArrowLeft: -1, ArrowRight: 1 }[e.key], i = list.indexOf(p); if (d && list[i + d]) { e.preventDefault(); move(p, i + d); p.node.focus(); } if (e.key === 'Delete') change(() => list = list.filter(q => q !== p)); });
          p.cap.after(el('div', { class: 'acts' }, el('button', { type: 'button', class: 'mini', 'aria-label': 'Move earlier', title: 'Move earlier', onclick: () => { const i = list.indexOf(p); if (i) move(p, i - 1); } }, icon('undo')), el('button', { type: 'button', class: 'mini flip', 'aria-label': 'Move later', title: 'Move later', onclick: () => { const i = list.indexOf(p); if (i < list.length - 1) move(p, i + 1); } }, icon('undo'))));
        }
      }
      p.pic.style.setProperty('--turn', p.turn + 'deg'); p.cap.textContent = `${i + 1}`; p.cap.title = multi ? `${p.f.name}, page ${p.index + 1}` : `Was page ${p.index + 1}`;
      return p.node;
    }));
    status.textContent = list.length ? `${plural(list.length, 'page')} will be saved.` : 'Every page has been removed. Use Undo to bring them back.';
    const go = document.getElementById('go'); if (go) go.disabled = !list.length;
  };
  const add = fs => { for (const f of fs) for (let index = 0; index < f.pages; index++) list.push({ f, index, turn: 0 }); draw(); };
  add(files); area.append(grid);
  side.append(el('p', { class: 'note' }, tool.rotate ? 'Turn one page with its button, or turn them all here.' : 'Drag pages to move them, or use the buttons under each page.'),
    el('div', { class: 'row' }, el('button', { type: 'button', class: 'plain', onclick: () => change(() => list.forEach(p => p.turn = (p.turn + 270) % 360)) }, 'All left'), el('button', { type: 'button', class: 'plain', onclick: () => change(() => list.forEach(p => p.turn = (p.turn + 90) % 360)) }, 'All right')), el('div', { class: 'row' }, undo), status);
  return { add, close: t.close, save: () => buildPages(list) };
}
async function splitView(area, side, tool, files, fail) {
  const f = files[0], t = thumbs(fail), n = f.pages; let how = 'pick';
  const picked = new Set(), grid = el('ol', { class: 'pages' });
  const boxes = Array.from({ length: n }, (_, index) => {
    const pic = el('div', { class: 'pic' }), box = el('input', { type: 'checkbox', class: 'sr', 'aria-label': `Page ${index + 1}`, onchange: () => { box.checked ? picked.add(index) : picked.delete(index); text.value = ranges(); } });
    t.watch(pic, { f, index }); grid.append(el('li', {}, el('label', {}, box, pic, el('span', {}, `${index + 1}`)))); return box;
  });
  const ranges = () => { const a = [...picked].sort((x, y) => x - y), out = []; for (let i = 0; i < a.length; i++) { let j = i; while (a[j + 1] === a[j] + 1) j++; out.push(i === j ? a[i] + 1 : `${a[i] + 1}-${a[j] + 1}`); i = j; } return out.join(', '); };
  const text = el('input', { type: 'text', id: 'ranges', placeholder: 'For example 1-3, 5', autocomplete: 'off', oninput: () => { picked.clear(); try { parseRanges(text.value, n).flat().forEach(i => picked.add(i)); } catch { /* still typing */ } boxes.forEach((b, i) => b.checked = picked.has(i)); } });
  const every = el('input', { type: 'number', id: 'every', min: 1, max: n, value: 1 }), apart = el('input', { type: 'checkbox', id: 'apart' });
  const a = el('div', { class: 'field' }, el('label', { htmlFor: 'ranges' }, 'Pages to take out'), text, el('label', { class: 'check' }, apart, 'Make a separate PDF for each part'), el('p', { class: 'note' }, 'Type page numbers or click the pages.'));
  const b = el('div', { class: 'field', hidden: true }, el('label', { htmlFor: 'every' }, 'Pages in each new PDF'), every);
  area.append(grid);
  side.append(el('fieldset', {}, el('legend', {}, 'How to split'), el('div', { class: 'pick' }, [['pick', 'Take out pages'], ['cut', 'Cut into equal parts']].map(([v, l]) => el('label', {}, el('input', { type: 'radio', name: 'how', checked: v === how, onchange: () => { how = v; a.hidden = v !== 'pick'; b.hidden = v === 'pick'; } }), el('span', {}, l))))), a, b);
  return {
    close: t.close, async save(say) {
      let parts;
      if (how === 'pick') { const r = parseRanges(text.value, n); parts = apart.checked ? r : [r.flat()]; }
      else { const k = Math.floor(+every.value); if (!(k >= 1)) throw new Error('Type how many pages go in each PDF.'); parts = []; for (let i = 0; i < n; i += k) parts.push(Array.from({ length: Math.min(k, n - i) }, (_, j) => i + j)); }
      const out = [];
      for (const [i, p] of parts.entries()) { say(`Making PDF ${i + 1} of ${parts.length}`, i / parts.length); const tag = p.length === 1 ? `page-${p[0] + 1}` : how === 'pick' && !apart.checked && parts[0].length > 1 && p.some((v, j) => j && v !== p[j - 1] + 1) ? 'pages' : `pages-${p[0] + 1}-${p.at(-1) + 1}`; out.push({ name: `${stem(f.name)}-${tag}.pdf`, blob: await buildPages(p.map(index => ({ f, index }))) }); await tick(); }
      return out;
    },
  };
}

/* ---------- routing ---------- */
function route() {
  const id = location.hash.slice(1), tool = byId(id);
  if (id === 'main') return;
  if (!keep) carried = []; keep = false;
  if (id === 'tools' && document.getElementById('tools')) return;
  visit++; cleanup.splice(0).forEach(fn => { try { fn(); } catch { /* page is going away */ } });
  if (tool) { toolPage(tool); scrollTo(0, 0); } else { home(); id === 'tools' ? document.getElementById('tools').scrollIntoView() : scrollTo(0, 0); }
}
addEventListener('hashchange', route);
addEventListener('dragover', e => e.preventDefault()); addEventListener('drop', e => e.preventDefault()); // a missed drop must not open the file
route();
if ('serviceWorker' in navigator && !/[?&]nosw/.test(location.search)) navigator.serviceWorker.register('sw.js').catch(() => { });
