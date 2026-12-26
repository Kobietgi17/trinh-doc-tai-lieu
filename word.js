// Mô hình văn bản .docx: hiển thị bằng docx-preview, mọi chỉnh sửa ghi thẳng vào word/document.xml.
const RPR = 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath'.split(' ');
class WordDoc {
  static async open(bytes) {
    const D = new WordDoc(); D.notes = []; D.undoS = []; D.redoS = [];
    D.zip = await JSZip.loadAsync(bytes);
    const rel = X.parse(await D.zip.file('_rels/.rels').async('string'));
    D.path = X.all(rel, 'Relationship').find(r => r.getAttribute('Type').endsWith('/officeDocument'))?.getAttribute('Target').replace(/^\//, '') || 'word/document.xml';
    D.load(await D.zip.file(D.path).async('string'));
    const set = D.zip.file('word/settings.xml'), pr = set && X.all(X.parse(await set.async('string')), 'documentProtection')[0];
    D.editable = !(pr && /^(1|true|on)$/.test(pr.getAttribute('w:enforcement') || ''));
    if (!D.editable) D.notes.push('Người tạo file đã khóa chỉnh sửa (Restrict Editing) nên chỉ xem được.');
    return D;
  }
  load(s) { this.d = X.parse(s); if (this.d.getElementsByTagName('parsererror').length) throw Error('XML hỏng'); this.ps = X.all(this.d, 'p').filter(p => p.namespaceURI === this.w()); }
  w() { return this.d.documentElement.namespaceURI; }
  src() { return X.xml(this.d); }
  attr(e, n) { return e.getAttributeNS(this.w(), n); }
  mk(n) { return X.make(this.d.documentElement, n); }

  // các mảnh chữ của một đoạn, theo đúng thứ tự hiển thị
  toks(p) {
    const out = []; let at = 0;
    const walk = e => {
      for (const c of e.children) {
        const n = c.localName; let v = null;
        if (n === 'p' || n === 'del' || n === 'pPr' || n === 'rPr' || n === 'txbxContent' || n === 'moveFrom') continue;
        if (n === 't') v = c.textContent; else if (n === 'tab') v = '\u2003'; else if (n === 'br' && (this.attr(c, 'type') || 'textWrapping') === 'textWrapping') v = '\n';
        if (v !== null) { out.push({ e: c, v, at, n }); at += v.length; } else walk(c);
      }
    };
    walk(p); return out;
  }
  text(p) { return this.toks(p).map(t => t.v).join(''); }
  setT(t, v) { t.textContent = v; t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); }
  nodes(s) { return s.split(/([\n\t\u2003])/).filter(Boolean).map(x => { if (x === '\n') return this.mk('br'); if (x === '\t' || x === '\u2003') return this.mk('tab'); const t = this.mk('t'); this.setT(t, x); return t; }); }

  // thay đoạn [a,b) của p bằng s, giữ định dạng của chữ liền trước
  replace(p, a, b, s) {
    let done = s === '';
    const tk = this.toks(p);
    for (const t of tk) {
      const end = t.at + t.v.length; if (t.at >= b && !(t.at === b && a === b)) break;
      const lo = Math.max(a, t.at) - t.at, hi = Math.min(b, end) - t.at;
      if (t.n !== 't') { if (hi > lo) t.gone = true; continue; }
      if (hi < lo || (hi === lo && (a !== b || done))) continue;
      const plain = !/[\n\t\u2003]/.test(s);
      if (!done && plain) { this.setT(t.e, t.v.slice(0, lo) + s + t.v.slice(hi)); done = true; }
      else if (hi > lo) this.setT(t.e, t.v.slice(0, lo) + t.v.slice(hi));
    }
    if (!done) {
      // chèn node mới tại vị trí a
      const r = this.splitAt(p, a), ns = this.nodes(s), run = this.mk('r');
      const like = r.before || r.after, rp = like && X.kid(like, 'rPr'), pp = X.kid(X.kid(p, 'pPr'), 'rPr');
      if (rp) run.append(rp.cloneNode(true)); else if (pp && !like) { const q = this.mk('rPr'); for (const k of pp.children) if (RPR.includes(k.localName)) q.append(k.cloneNode(true)); run.append(q); }
      run.append(...ns); if (r.before) r.before.after(run); else if (r.after) r.after.before(run); else p.append(run);
    }
    for (const t of tk) if (t.gone) t.e.remove();
  }
  // tách run tại vị trí; trả về run trước/sau điểm tách
  splitAt(p, at) {
    let before = null, after = null;
    for (const t of this.toks(p)) {
      const run = t.e.parentNode, end = t.at + t.v.length;
      if (end <= at && !(end === t.at && t.at === at)) { before = run; continue; }
      if (t.at >= at) {
        if (run !== before) { after = run; break; }
        const nr = this.half(run); let n = t.e; while (n) { const x = n.nextSibling; nr.append(n); n = x; } after = nr; break;
      }
      const nr = this.half(run), k = at - t.at, nt = this.mk('t'); this.setT(nt, t.v.slice(k)); let n = t.e.nextSibling; this.setT(t.e, t.v.slice(0, k)); nr.append(nt);
      while (n) { const x = n.nextSibling; nr.append(n); n = x; } before = run; after = nr; break;
    }
    return { before, after };
  }
  half(run) { const n = run.cloneNode(false), rp = X.kid(run, 'rPr'); if (rp) n.append(rp.cloneNode(true)); run.after(n); return n; }

  split(p, at) {
    const { before, after } = this.splitAt(p, at), q = p.cloneNode(false), pp = X.kid(p, 'pPr');
    for (const a of [...q.attributes]) if (/paraId|textId/.test(a.localName)) q.removeAttributeNode(a);
    if (pp) { q.append(pp.cloneNode(true)); X.kid(pp, 'sectPr')?.remove(); }
    const top = e => { while (e && e.parentNode !== p) e = e.parentNode; return e; };
    let n = after ? top(after) : before ? top(before).nextSibling : null;
    if (after && before && top(before) === top(after)) n = top(after).nextSibling; // giữa một liên kết: không xẻ liên kết
    while (n) { const x = n.nextSibling; if (n.localName !== 'pPr') q.append(n); n = x; }
    p.after(q); this.ps = X.all(this.d, 'p').filter(e => e.namespaceURI === this.w()); return q;
  }
  // nối q vào cuối p (hai đoạn liền nhau)
  join(p, q) {
    if (!q || q.parentNode !== p.parentNode || X.kid(X.kid(p, 'pPr'), 'sectPr') || p.nextElementSibling !== q) return -1;
    const at = this.text(p).length; for (const n of [...q.childNodes]) if (n.localName !== 'pPr') p.append(n);
    const sp = X.kid(X.kid(q, 'pPr'), 'sectPr'); if (sp) { let pp = X.kid(p, 'pPr'); if (!pp) { pp = this.mk('pPr'); p.prepend(pp); } pp.append(sp); }
    q.remove(); this.ps = this.ps.filter(e => e !== q); return at;
  }
  // xóa từ (p,a) tới (q,b); trả về false nếu vắt qua bảng
  cut(p, a, q, b) {
    if (p === q) { this.replace(p, a, b, ''); return true; }
    if (p.parentNode !== q.parentNode) return false;
    const mid = []; for (let n = p.nextElementSibling; n && n !== q; n = n.nextElementSibling) mid.push(n);
    if (mid.some(n => n.localName !== 'p' || X.kid(X.kid(n, 'pPr'), 'sectPr')) || X.kid(X.kid(p, 'pPr'), 'sectPr')) return false;
    mid.forEach(n => n.remove()); this.replace(p, a, this.text(p).length, ''); this.replace(q, 0, b, ''); this.join(p, q);
    this.ps = X.all(this.d, 'p').filter(e => e.namespaceURI === this.w()); return true;
  }
  runs(p, a, b) { this.splitAt(p, a); this.splitAt(p, b); return [...new Set(this.toks(p).filter(t => t.v && t.at >= a && t.at + t.v.length <= b).map(t => t.e.parentNode))]; }
  isOn(r, n) { const e = X.kid(X.kid(r, 'rPr'), n), v = e && this.attr(e, 'val'); return !!e && !/^(0|false|none|off)$/.test(v || ''); }
  // force: bật/tắt cố định thay vì đảo; val: giá trị cho color, sz
  format(list, n, force, val) {
    const rs = list.flatMap(({ p, a, b }) => a < b ? this.runs(p, a, b) : []); if (!rs.length) return false;
    const on = force ?? !rs.every(r => this.isOn(r, n));
    for (const r of rs) {
      let rp = X.kid(r, 'rPr'); if (!rp) { rp = this.mk('rPr'); r.prepend(rp); }
      X.kids(rp, n).forEach(e => e.remove());
      const e = this.mk(n), set = v => e.setAttributeNS(this.w(), (this.d.documentElement.prefix || 'w') + ':val', v);
      if (val) set(val); else if (n === 'u') set(on ? 'single' : 'none'); else if (!on) set('0');
      rp.insertBefore(e, [...rp.children].find(k => RPR.indexOf(k.localName) > RPR.indexOf(n)) || null);
    }
    return true;
  }
  mark() { const s = this.src(); if (this.undoS.at(-1) !== s) this.undoS.push(s); if (this.undoS.length > 60) this.undoS.shift(); this.redoS = []; }
  undo() { return this.swap(this.undoS, this.redoS); }
  redo() { return this.swap(this.redoS, this.undoS); }
  swap(a, b) { const s = a.pop(); if (!s) return false; b.push(this.src()); this.load(s); return true; }

  async render(host, styleHost) {
    // bản sao chỉ để hiển thị: gắn dấu trang vào từng đoạn để biết <p> nào ứng với đoạn nào
    const c = this.d.cloneNode(true), W = this.w();
    X.all(c, 'p').filter(p => p.namespaceURI === W).forEach((p, i) => {
      const b = X.make(c.documentElement, 'bookmarkStart'), px = c.documentElement.prefix || 'w'; b.setAttributeNS(W, px + ':id', 900000 + i); b.setAttributeNS(W, px + ':name', '__p' + i);
      const pp = X.kid(p, 'pPr'); pp ? pp.after(b) : p.prepend(b);
    });
    const z = this.zip.clone(); z.file(this.path, X.xml(c));
    const box = document.createElement('div'), st = document.createElement('div');
    await docx.renderAsync(await z.generateAsync({ type: 'arraybuffer' }), box, st, { renderAltChunks: false, useBase64URL: true, ignoreLastRenderedPageBreak: true });
    for (const a of box.querySelectorAll('a[href]')) { if (!/^(https?:|mailto:|#)/i.test(a.getAttribute('href'))) a.removeAttribute('href'); else a.rel = 'noopener'; }
    let no = 0;
    for (const m of box.querySelectorAll('span[id^="__p"]')) {
      const el = m.closest('p'), i = +m.id.slice(3), p = this.ps[i]; if (!el || !p) continue;
      if (domText(el) === this.text(p) && !el.querySelector('p')) el.dataset.p = i; else { el.contentEditable = 'false'; if (domText(el).trim()) no++; }
      m.remove();
    }
    for (const e of box.querySelectorAll('header,footer,ol,ul')) e.contentEditable = 'false';
    // dấu đầu dòng của Word dùng phông Symbol/Wingdings, nhiều máy không có
    const BUL = { '\uf0b7': '•', '\uf0a7': '▪', '\uf0fc': '✓', '\uf0d8': '➢', '\uf076': '❖', '\uf0a8': '◻' };
    for (const e of st.querySelectorAll('style')) e.textContent = e.textContent.replace(/[\uf000-\uf0ff]/g, c => BUL[c] || '•');
    this.locked = no; styleHost.replaceChildren(...st.childNodes); host.replaceChildren(...box.childNodes);
  }
  async save() { this.zip.file(this.path, this.src()); return this.zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }); }
}

// chữ hiển thị của một đoạn (br = xuống dòng); dấu cách cứng do trình duyệt tự chèn được trả về dấu cách thường khi so sánh
function domText(el) { let s = ''; const w = document.createTreeWalker(el, 5); while (w.nextNode()) { const n = w.currentNode; if (n.nodeType === 3) s += n.data; else if (n.nodeName === 'BR') s += '\n'; } return s; }
function domOffset(el, node, off) { const r = document.createRange(); r.setStart(el, 0); try { r.setEnd(node, off); } catch { return 0; } return domText(r.cloneContents()).length; }
function domPoint(el, at) {
  const w = document.createTreeWalker(el, 5); let last = [el, 0];
  while (w.nextNode()) { const n = w.currentNode, len = n.nodeType === 3 ? n.data.length : n.nodeName === 'BR' ? 1 : 0; if (n.nodeType === 3) { if (at <= len) return [n, at]; last = [n, len]; } else if (len && at === 0) return [n.parentNode, [...n.parentNode.childNodes].indexOf(n)]; at -= len; }
  return last;
}
