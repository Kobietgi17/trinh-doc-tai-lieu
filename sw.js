const V = 'tdtl-334fea7589', CORE = ["./", "manifest.webmanifest", "icon-192.png", "icon-512.png", "pwa.js", "app.js", "sheet.js", "calc.js", "word.js", "slides.js", "ai.js", "formulas.wasm", "lib/jszip@3.10.1/dist/jszip.min.js", "lib/@e965/xlsx@0.20.3/dist/xlsx.full.min.js", "lib/docx-preview@0.4.1/dist/docx-preview.min.js", "lib/marked@12.0.2/marked.min.js", "lib/dompurify@3.5.0/dist/purify.min.js", "lib/pdfjs-dist@3.11.174/build/pdf.min.js", "lib/pdfjs-dist@3.11.174/build/pdf.worker.min.js", "lib/@libraz/formulon@0.19.0/dist/formulon.js", "lib/@libraz/formulon@0.19.0/dist/common.js", "lib/@libraz/formulon@0.19.0/dist/formulon_core.js"];
self.addEventListener('install', e => e.waitUntil(caches.open(V).then(c => c.addAll(CORE)).then(() => self.skipWaiting())));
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
