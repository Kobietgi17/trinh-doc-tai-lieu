// Đọc slide .pptx/.ppt/.odp bằng @extend-ai/react-pptx (MIT). Phần phân tích file là WebAssembly: slides.wasm.
class SlideDoc {
  static async lib(progress) {
    if (!SlideDoc.L) SlideDoc.L = (async () => {
      window.process ||= { env: { NODE_ENV: 'production' } }; // thư viện này cần biến process của Node khi chạy không qua bundler
      const base = (window.LIB_BASE || 'https://cdn.jsdelivr.net/npm/') + '@extend-ai/react-pptx@0.7.0/dist/';
      const css = document.createElement('link'); css.rel = 'stylesheet'; css.href = base + 'index.css'; document.head.prepend(css);
      const [L, bytes] = await Promise.all([import(base + 'vanilla.js'), (async () => {
        const r = await fetch('slides.wasm'); if (!r.ok) throw Error('wasm ' + r.status);
        const rd = r.body.getReader(), parts = []; let n = 0;
        for (;;) { const { done, value } = await rd.read(); if (done) break; parts.push(value); n += value.length; progress(n / 1048576); }
        return new Blob(parts, { type: 'application/wasm' });
      })()]);
      // Response buộc thư viện chạy ngay trong trang; worker khác nguồn bị trình duyệt chặn
      L.setWasmSource(new Response(bytes, { headers: { 'Content-Type': 'application/wasm' } })); await L.initWasm(); return L;
    })().catch(e => { SlideDoc.L = null; console.error(e); throw Error('Không tải được bộ đọc slide. Hãy kiểm tra kết nối mạng rồi mở lại file.'); });
    return SlideDoc.L;
  }
  static async open(bytes, ext, progress) {
    const D = new SlideDoc(); D.ext = ext; D.notes = []; D.mode = 'continuous'; D.showNotes = false; D.at = 0;
    const L = await SlideDoc.lib(progress); D.lib = L;
    try { D.deck = await L.parsePresentation(bytes); } catch (e) {
      if (e.code === 'encrypted-document') throw Error('File đang được đặt mật khẩu nên không mở được. Hãy gỡ mật khẩu trước.');
      if (e.code === 'resource-limit') throw Error('File trình chiếu này quá lớn để mở trong trình duyệt.'); throw e;
    }
    D.n = D.deck.document.slides.length;
    D.hasNotes = D.deck.document.slides.some((_, i) => D.noteOf(i));
    if (/^(ppt|pps|pot|odp|otp)$/.test(ext)) D.notes.push(`File .${ext} được hiển thị ở mức cơ bản: biểu đồ, hiệu ứng và một số hình có thể khác bản gốc.`);
    return D;
  }
  mount(host, scroller, zoom, onSlide) {
    return new Promise((ok, no) => {
      const t = setTimeout(ok, 8000);
      this.v = this.lib.createPptxViewer(host, {
        source: this.deck, mode: this.mode, defaultZoom: zoom, height: '100%', showToolbar: false, showThumbnails: false, showNotes: false, showSlideLabels: false,
        virtualization: { enabled: true, overscanViewport: 1, scrollElement: scroller }, emptyState: 'File không có slide nào.', loadingState: 'Đang vẽ slide…',
        onReady: () => { clearTimeout(t); ok(); }, onError: e => { clearTimeout(t); console.error(e.cause || e); no(e); }, onSlideChange: i => { this.at = i; onSlide(i); },
      });
    });
  }
  noteOf(i) {
    const out = [], walk = o => { if (Array.isArray(o)) o.forEach(walk); else if (o && typeof o === 'object') { if (typeof o.text === 'string') out.push(o.text); else Object.values(o).forEach(walk); } };
    walk(this.deck.document.slides[i]?.notes); return out.join('\n').trim();
  }
  get c() { return this.v?.getController(); }
  set(o) { Object.assign(this, o); this.v.setOptions(o); }
  destroy() { this.v?.destroy(); this.v = null; }
}
