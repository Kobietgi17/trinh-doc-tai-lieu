const V = 'tdtl-7f616e3052', CORE = ["./", "manifest.webmanifest", "icon-192.png", "icon-512.png", "pwa.js", "app.js", "sheet.js", "calc.js", "word.js", "slides.js", "ai.js", "formulas.wasm", "lib/jszip@3.10.1/dist/jszip.min.js", "lib/@e965/xlsx@0.20.3/dist/xlsx.full.min.js", "lib/docx-preview@0.4.1/dist/docx-preview.min.js", "lib/marked@12.0.2/marked.min.js", "lib/dompurify@3.5.0/dist/purify.min.js", "lib/pdfjs-dist@3.11.174/build/pdf.min.js", "lib/pdfjs-dist@3.11.174/build/pdf.worker.min.js", "lib/@libraz/formulon@0.19.0/dist/formulon.js", "lib/@libraz/formulon@0.19.0/dist/common.js", "lib/@libraz/formulon@0.19.0/dist/formulon_core.js"];
// Bộ đọc slide (khoảng 9 MB): tải sẵn để mở PowerPoint khi mất mạng. File nào tải hỏng thì bỏ qua, không chặn việc cài; lần mở slide sau sẽ tải bù.
const SLIDES = ["slides.wasm", "lib/@extend-ai/react-pptx@0.7.0/dist/arimo-data-4NQ7UA57.js", "lib/@extend-ai/react-pptx@0.7.0/dist/carlito-data-LDQ4YMUR.js", "lib/@extend-ai/react-pptx@0.7.0/dist/chunk-3WK4PUNS.js", "lib/@extend-ai/react-pptx@0.7.0/dist/cousine-data-IPO23HJ5.js", "lib/@extend-ai/react-pptx@0.7.0/dist/dist-Q5NX7HUT.js", "lib/@extend-ai/react-pptx@0.7.0/dist/index.css", "lib/@extend-ai/react-pptx@0.7.0/dist/internal.js", "lib/@extend-ai/react-pptx@0.7.0/dist/intos-data-55TEPAXO.js", "lib/@extend-ai/react-pptx@0.7.0/dist/intos-narrow-data-FHJNOFRV.js", "lib/@extend-ai/react-pptx@0.7.0/dist/tinos-data-IPPHZ4Y6.js", "lib/@extend-ai/react-pptx@0.7.0/dist/vanilla.js"];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(async c => { await c.addAll(CORE); self.skipWaiting(); await Promise.all(SLIDES.map(u => c.add(u).catch(() => { }))); })));
self.addEventListener('activate', e => e.waitUntil((async () => { for (const k of await caches.keys()) if (k !== V && k !== 'shared') await caches.delete(k); await clients.claim(); })()));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url); if (u.origin !== location.origin) return;
  if (e.request.method === 'POST' && u.pathname.endsWith('/share')) return e.respondWith((async () => {
    const c = await caches.open('shared'), d = await e.request.formData(); let i = 0;
    for (const f of d.getAll('files')) if (f.name) await c.put('shared-' + Date.now() + '-' + i++, new Response(f, { headers: { 'X-Name': encodeURIComponent(f.name) } }));
    return Response.redirect('./?shared', 303);
  })());
  if (e.request.method !== 'GET') return;
  e.respondWith((async () => {
    const c = await caches.open(V), hit = await c.match(e.request.mode === 'navigate' ? './' : e.request, { ignoreSearch: true }); if (hit) return hit;
    const r = await fetch(e.request); if (r.ok && r.status === 200) c.put(e.request, r.clone()); return r;
  })());
});
