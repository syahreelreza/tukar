// Keeps a copy of the site on the device so it works without internet. Only the site's own files are stored, never yours.
const V = 'lipatpdf-1';
const CORE = ['./', 'style.css', 'icon.svg', 'manifest.webmanifest', 'js/app.js', 'js/lib.js', 'js/tools.js', 'js/office.js', 'js/extract.js', 'js/editor.js', 'vendor/fonts/figtree.woff2', 'vendor/pdf-lib.min.js', 'vendor/fontkit.min.js', 'vendor/pdfjs/pdf.min.js', 'vendor/pdfjs/pdf.worker.min.js'];
const EXTRA = ['vendor/jszip.min.js', 'vendor/docx.iife.js', 'vendor/docx-preview.min.js', 'vendor/xlsx.full.min.js', 'vendor/pptxgen.min.js', ...['arimo', 'tinos', 'carlito', 'cousine'].flatMap(f => ['r', 'b', 'i', 'bi'].map(s => `vendor/fonts/${f}-${s}.ttf`)),
  'vendor/pdfjs/wasm/openjpeg.wasm', 'vendor/pdfjs/wasm/jbig2.wasm', 'vendor/pdfjs/wasm/qcms_bg.wasm', ...['FoxitDingbats', 'FoxitFixed', 'FoxitFixedBold', 'FoxitFixedBoldItalic', 'FoxitFixedItalic', 'FoxitSerif', 'FoxitSerifBold', 'FoxitSerifBoldItalic', 'FoxitSerifItalic', 'FoxitSymbol'].map(f => `vendor/pdfjs/standard_fonts/${f}.pfb`), ...['Regular', 'Bold', 'BoldItalic', 'Italic'].map(f => `vendor/pdfjs/standard_fonts/LiberationSans-${f}.ttf`)];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(c => c.addAll(CORE)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil((async () => {
  for (const k of await caches.keys()) if (k.startsWith('lipatpdf-') && k !== V) await caches.delete(k);
  await self.clients.claim();
  const c = await caches.open(V); // the rest arrives in the background, one at a time
  (async () => { for (const u of EXTRA) if (!(await c.match(u))) await c.add(u).catch(() => { }); })();
})()));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  const big = u.pathname.includes('/vendor/'); // libraries never change within a version
  e.respondWith((async () => {
    const c = await caches.open(V), opt = { ignoreSearch: true };
    if (big) { const hit = await c.match(e.request, opt); if (hit) return hit; }
    try { const r = await fetch(e.request); if (r.ok && r.status === 200) c.put(e.request, r.clone()); return r; }
    catch (x) { const hit = await c.match(e.request, opt) || (e.request.mode === 'navigate' && await c.match('./')); if (hit) return hit; throw x; }
  })());
});
