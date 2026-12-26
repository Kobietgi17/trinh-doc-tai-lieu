{
const $ = i => document.getElementById(i), view = $('view'), CDN = window.LIB_BASE || 'https://cdn.jsdelivr.net/npm/', PWA = !!window.PWA;   // PWA: bản cài riêng (pwa.js), có quyền ghi thẳng vào file gốc
const LIB = { docx: 'docx-preview@0.4.1/dist/docx-preview.min.js', pdf: 'pdfjs-dist@3.11.174/build/pdf.min.js', md: 'marked@12.0.2/marked.min.js', pur: 'dompurify@3.5.0/dist/purify.min.js' };
const got = {}, lib = n => got[n] ||= new Promise((ok, no) => { const s = document.createElement('script'); s.src = CDN + LIB[n]; s.onload = ok; s.onerror = () => { delete got[n]; no(Error('Không tải được thư viện. Hãy kiểm tra kết nối mạng.')); }; document.head.append(s); });
const KIND = { xlsx: 'sheet', xlsm: 'sheet', xls: 'sheet', xlsb: 'sheet', ods: 'sheet', csv: 'sheet', tsv: 'sheet', docx: 'word', pdf: 'pdf', md: 'text', txt: 'text', json: 'text', log: 'text', xml: 'text' };
for (const x of 'pptx pptm ppsx ppsm potx potm ppt pps pot odp otp'.split(' ')) KIND[x] = 'slide';
const SAVE = /\.(xlsx|docx|pptx|pdf|csv|tsv|txt|md|json|log|xml)$/i;
const extOf = n => n.split('.').pop().toLowerCase();
let recs = [], cur = null, D = null, kind = '', gen = 0;   // cur: bản ghi đang mở, D: mô hình
let si = 0, sel = { r: 0, c: 0, r2: 0, c2: 0 }, rows = [], shown = 0, filter = false, hits = [], hitAt = -1, editing = false, busy = Promise.resolve();

// ---------- toàn màn hình: chạm để hiện thanh công cụ, 7 giây không dùng thì tự ẩn ----------
const IDLE = 7000, body = document.body, tools = [...document.querySelectorAll('.top,.tabs,.bar,.fx,.foot')];
let full = false, gate = false, idleT = 0, ptr = 'mouse', tap = { a: '', t: 0 };
// gate: chế độ đọc của Word/text trên máy cảm ứng. Chạm chỉ ẩn/hiện thanh công cụ; bấm "Sửa" mới gõ được.
const finger = () => matchMedia('(pointer:coarse)').matches;
const setGate = g => { gate = g; const d = $('doc'), t = $('ta'); if (d && D) d.contentEditable = D.editable && !g; if (t) t.readOnly = g; };
const arm = () => { clearTimeout(idleT); idleT = setTimeout(() => hide(), IDLE); };
// đổi khung mà nội dung vẫn đứng yên trên màn hình
function frame(on) { const y = view.getBoundingClientRect().top, s = view.scrollTop; full = on; body.classList.toggle('full', on); if (on || s > 0) view.scrollTop = s + view.getBoundingClientRect().top - y; }
function show(y) {
  $('note').classList.remove('quiet'); if (full) { frame(false); const t = view.getBoundingClientRect().top; if (y < t + 56) view.scrollTop -= t + 56 - y; }
  arm();
}
function hide(opened) {
  clearTimeout(idleT); if (!D) return; if (editing) return arm();   // đang gõ dở trong ô thì chờ
  const f = document.activeElement; $('menu').hidden = true;
  if (tools.some(t => t.contains(f))) { f.blur(); if (kind === 'sheet') view.focus({ preventScroll: true }); }
  if (!full) opened ? (full = true, body.classList.add('full')) : frame(true);
}
function hint() { let n = 0; try { n = +localStorage.getItem('hint') || 0; localStorage.setItem('hint', n + 1); } catch { } if (n > 2) return; $('hint').hidden = false; setTimeout(() => $('hint').hidden = true, 3000); }
view.addEventListener('pointerdown', e => { ptr = e.pointerType; }, true);
// 1 chạm hiện, 1 chạm nữa ẩn. Bảng tính: chạm ô khác thì chuyển ô, chạm lại đúng ô đang chọn thì ẩn, chạm nhanh 2 lần thì sửa ô.
view.addEventListener('click', e => {
  $('hint').hidden = true; if (!D) return;
  if (e.target.closest('.hd') || Date.now() - pressed < 500) { e.stopPropagation(); return; }
  const cell = kind === 'sheet' && ptr !== 'mouse' && e.target.closest('td'), now = Date.now();
  if (cell) { const twice = tap.a === cell.dataset.a && now - tap.t < 350; tap = { a: cell.dataset.a, t: twice ? 0 : now }; if (twice && D.editable) { e.stopPropagation(); if (full) show(e.clientY); $('fx').focus(); return; } }
  if (full) return show(e.clientY);
  if (e.target.closest('a[href]') || !getSelection().isCollapsed) return;
  const same = cell && cell.dataset.a === curA() && sel.r === sel.r2 && sel.c === sel.c2;
  if (kind === 'sheet' ? ptr !== 'mouse' && !editing && (same || !e.target.closest('td,th')) : kind === 'word' || $('ta') ? gate : true) { e.stopPropagation(); hide(); }
}, true);
for (const t of tools) for (const n of ['pointerdown', 'pointermove', 'input', 'keydown', 'scroll', 'wheel']) t.addEventListener(n, () => { if (!full && D) arm(); }, { passive: true, capture: true });
addEventListener('keydown', e => {
  if ($('ai').contains(e.target)) return;
  if (!D || !full && e.key !== 'Escape') return; const c = e.ctrlKey || e.metaKey;
  if (e.key === 'Escape') { if (!editing && !tools.some(t => t.contains(e.target))) full ? show() : hide(); }
  else if (c && e.key.toLowerCase() === 'f' || kind === 'sheet' && D.editable && !c && !e.altKey && (e.key.length === 1 || e.key === 'F2' || e.key === 'Process')) show();
}, true);
let selT = 0; document.addEventListener('selectionchange', () => { clearTimeout(selT); selT = setTimeout(() => { const s = getSelection(); if (D?.editable && kind === 'word' && !s.isCollapsed && $('doc')?.contains(s.anchorNode)) full ? show() : arm(); }, 300); });

// ---------- lưu trong trình duyệt ----------
const mem = new Map();
const idb = new Promise(ok => { try { const r = indexedDB.open('doc-reader', 1); r.onupgradeneeded = () => r.result.createObjectStore('files', { keyPath: 'id' }); r.onsuccess = () => ok(r.result); r.onerror = () => ok(null); } catch { ok(null); } });
const tx = async (m, f) => { const db = await idb; if (!db) return null; return new Promise((ok, no) => { const t = db.transaction('files', m), q = f(t.objectStore('files')); t.oncomplete = () => ok(q.result); t.onerror = t.onabort = () => no(t.error); }); };
async function store(r) { mem.set(r.id, r); try { await tx('readwrite', s => s.put(r)); } catch { note('Trình duyệt hết chỗ lưu. Hãy tải file về để không mất thay đổi.'); } }

function note(s, quiet) { $('note').hidden = !s; $('note').classList.toggle('quiet', !!quiet); $('note').firstElementChild.textContent = s || ''; }
$('note').lastElementChild.onclick = () => note('');

// ---------- danh sách file ----------
function drawTabs() {
  $('tabs').replaceChildren(...recs.map(r => {
    const d = document.createElement('div'), b = document.createElement('button'), x = document.createElement('button');
    b.textContent = r.name + (r.dirty ? ' •' : ''); b.title = r.name + (r.dirty ? ' (có thay đổi chưa tải về)' : ''); b.onclick = () => openRec(r); x.textContent = '×'; x.className = 'x'; x.setAttribute('aria-label', 'Bỏ ' + r.name);
    x.onclick = () => {
      if (r.dirty && x.textContent === '×') { x.textContent = 'Bỏ luôn?'; x.style.padding = '0 8px'; note(`"${r.name}" có thay đổi chưa tải về. Bấm "Bỏ luôn?" để xóa khỏi trang này.`); return; }
      note(''); recs = recs.filter(k => k !== r); mem.delete(r.id); tx('readwrite', s => s.delete(r.id)).catch(() => { }); if (cur === r) { clearTimeout(saveT); cur = null; recs[0] ? openRec(recs[0]) : empty(); } drawTabs();
    };
    if (r === cur) d.className = 'on'; d.append(b, x); return d;
  })); $('tabs').querySelector('.on')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}
function empty() { D?.destroy?.(); show(); cur = D = null; kind = ''; ui(); view.innerHTML = '<p class="msg">Kéo file vào đây, hoặc bấm Mở file.<br>Word, Excel, PowerPoint, PDF, CSV, Markdown và text.</p>'; }
async function add(files, edit) {
  let last; for (let f of files) {
    const handle = f.kind === 'file' ? f : null; if (handle) try { f = await handle.getFile(); } catch { note('Không mở được file. Có thể file đã bị xóa hoặc di chuyển.'); continue; }
    if (handle) { let old; for (const k of recs) if (k.handle) try { if (await k.handle.isSameEntry(handle)) { old = k; break; } } catch { } if (old) { if (!old.dirty) { old.data = old.orig = await f.arrayBuffer(); old.mtime = f.lastModified; await store(old); if (cur === old) changed = false; } old.keep = old.dirty; last = old; continue; } }
    const ext = extOf(f.name);
    if (!KIND[ext]) { note(ext === 'doc' ? 'File .doc đời cũ chưa đọc được. Hãy mở bằng LibreOffice hoặc Google Docs rồi lưu lại thành .docx.' : `Chưa hỗ trợ file .${ext}.`); continue; }
    const r = { id: Date.now() + '-' + Math.random().toString(36).slice(2, 7), name: f.name, data: await f.arrayBuffer(), at: Date.now() }; if (handle) { r.handle = handle; r.mtime = f.lastModified; } r.orig = r.data; recs.unshift(r); await store(r); last = r;
  }
  if (last) { const k = last.keep; delete last.keep; await openRec(last, edit); if (k) note('File này đang có thay đổi chưa lưu trong ứng dụng, nên ứng dụng giữ bản đang sửa. Muốn bỏ, bấm Về bản gốc.'); }
}

async function openRec(r, edit) {
  await flushSave(); D?.destroy?.(); const g = ++gen; cur = r; D = null; kind = KIND[extOf(r.name)]; editing = false; gate = finger() && !edit; tap.t = 0; hits = []; hitAt = -1; filter = false; $('q').value = ''; $('hits').textContent = ''; $('flt').setAttribute('aria-pressed', false); note('');
  try { localStorage.setItem('last', r.id); } catch { }
  drawTabs(); ui(); body.classList.remove('one'); if (document.fullscreenElement) document.exitFullscreen().catch(() => { }); view.innerHTML = '<p class="msg">Đang mở tài liệu…</p>'; view.scrollTo(0, 0);
  try {
    const u = new Uint8Array(r.data.slice(0)), ext = extOf(r.name);
    if (u[0] === 0xd0 && u[1] === 0xcf && /^(docx|xlsx|xlsm)$/.test(ext)) throw Error('File đang được đặt mật khẩu nên không mở được. Hãy gỡ mật khẩu trước.');
    let m;
    if (kind === 'sheet') { m = await SheetDoc.open(u.buffer, ext); }
    else if (kind === 'word') { await lib('docx'); m = await WordDoc.open(u.buffer); }
    else if (kind === 'slide') m = await SlideDoc.open(u, ext, mb => { if (g === gen && view.firstChild) view.firstChild.textContent = `Đang tải bộ đọc slide (chỉ lần đầu): ${mb.toFixed(1)}/9,8 MB`; });
    else if (kind === 'pdf') { await lib('pdf'); m = await openPdf(u); }
    else { m = { text: new TextDecoder().decode(u).replace(/^\ufeff/, ''), md: ext === 'md', editable: true, preview: ext === 'md', notes: [] }; if (m.md) await Promise.all([lib('md'), lib('pur')]); }
    if (g !== gen) { m.destroy?.(); return; } D = m;
    if (kind === 'sheet') { si = Math.max(0, D.sheets.findIndex(s => !s.hidden)); sel = { r: 0, c: 0, r2: 0, c2: 0 }; showF = false; drawSheet(); if (!D.csv && D.xs && D.hasFormulas()) warm(D); }
    else if (kind === 'word') await drawWord(); else if (kind === 'slide') await drawSlides(); else if (kind === 'pdf') drawPdf(); else drawText();
    if (D.locked) D.notes.push(`${D.locked} đoạn chứa ký hiệu đặc biệt (chú thích, hộp chữ, ngắt trang…) chỉ xem được, các đoạn khác sửa bình thường.`);
    if (D.notes.length) note(D.notes.join(' '), true);
    ui(); hide(true); hint(); window.__app?.onOpen?.(); return;
  } catch (e) { console.error(e); if (g !== gen) return; D = null; const p = document.createElement('p'); p.className = 'msg'; p.textContent = /password|encrypt/i.test(e.message + e.name) ? 'File đang được đặt mật khẩu nên không mở được. Hãy gỡ mật khẩu trước.' : /^(File|Không)/.test(e.message) ? e.message : 'Không đọc được file này. File có thể bị hỏng hoặc sai phần mở rộng.'; view.replaceChildren(p); }
  ui(); show();
}

function ui() {
  const S = kind === 'sheet' && !!D, W = kind === 'word' && !!D, T = kind === 'text' && !!D, ed = !!D?.editable;
  $('bar').hidden = !D; $('fxr').hidden = !S; $('sheets').hidden = !S; $('sg').hidden = !(S && ed); if (!S) $('sum').textContent = ''; if (!S) $('stat').textContent = '';
  for (const i of ['undo', 'redo']) $(i).hidden = !(ed && (S || W)); for (const i of ['fb', 'fi']) $(i).hidden = !(ed && (W && !gate || S && !D.csv)); $('fu').hidden = !(ed && W && !gate);
  $('ed').hidden = !(ed && finger() && (W || T && !D.md)); $('ed').textContent = gate ? 'Sửa' : 'Xong';
  $('undo').disabled = !D?.undoS?.length; $('redo').disabled = !D?.redoS?.length;
  $('flt').hidden = !S; $('ff').hidden = !(S && !D.csv); $('ff').setAttribute('aria-pressed', showF); $('mdv').hidden = !(T && D.md); $('mdv').textContent = D?.preview ? 'Sửa' : 'Xem'; $('zoom').hidden = !(W || kind === 'pdf' || kind === 'slide' && D?.mode !== 'slide'); $('fx').readOnly = $('okb').hidden = !ed;
  $('orig').hidden = !(cur && cur.data !== cur.orig); const H = !!cur?.handle; $('save').hidden = !D || (H ? !ed : !SAVE.test(cur.name)); $('save').textContent = H ? 'Lưu' : 'Tải về'; $('copy').hidden = !(D && H && ed);
  const P = kind === 'slide' && !!D; $('sm').hidden = !P; $('nt').hidden = !(P && D.hasNotes); $('rt').hidden = $('sp').hidden = $('sn').hidden = !(P && D.mode === 'slide');
  if (P) { $('sm').textContent = D.mode === 'slide' ? 'Cuộn dọc' : 'Trình chiếu'; $('nt').setAttribute('aria-pressed', D.showNotes); $('sp').disabled = D.at === 0; $('sn').disabled = D.at >= D.n - 1; $('stat').textContent = `Slide ${D.at + 1}/${D.n}`; }
  $('talk').hidden = !(P && D.showNotes); if (P && D.showNotes) $('talk').textContent = D.noteOf(D.at) || 'Slide này không có ghi chú.'; $('save').className = cur?.dirty ? 'go' : '';
}

// ---------- tự lưu + tải về ----------
let saveT = 0, changed = false;
function touch() { changed = true; if (!cur.dirty) { cur.dirty = true; drawTabs(); } ui(); clearTimeout(saveT); saveT = setTimeout(flushSave, 1200); }
const bytes = async () => kind === 'text' ? new Blob([D.text]) : D.save ? D.save() : new Blob([cur.data]);
async function flushSave() { clearTimeout(saveT); await wq; if (!changed || !D || !cur) return; changed = false; const r = cur; r.data = await (await bytes()).arrayBuffer(); await store(r); ui(); }
addEventListener('visibilitychange', () => { if (document.hidden) flushSave(); });
// bản cài riêng: ghi thẳng vào file trên máy
let clash = null;
async function saveIn() {
  if (editing) commit(); await wq; const r = cur;
  try {
    if (await r.handle.requestPermission({ mode: 'readwrite' }) !== 'granted') return note('Bạn chưa cho phép ghi vào file gốc. Hãy dùng "Lưu bản sao".');
    let f = null; try { f = await r.handle.getFile(); } catch { }
    if (f && r.mtime && f.lastModified !== r.mtime && clash !== r) { clash = r; return note('File trên máy đã bị sửa bởi chương trình khác kể từ lúc mở. Bấm Lưu lần nữa để ghi đè, hoặc dùng "Lưu bản sao".'); } clash = null;
    const blob = await bytes(), w = await r.handle.createWritable(); await w.write(blob); await w.close(); r.mtime = (await r.handle.getFile()).lastModified; await flushSave(); r.data = r.orig = await blob.arrayBuffer(); r.dirty = false; await store(r); drawTabs(); ui(); note('Đã lưu vào ' + r.name + '.'); setTimeout(() => { if (/^Đã lưu/.test($('note').textContent.trim())) note(''); }, 2500);
  } catch (e) { console.error(e); note('Không ghi được vào file gốc. File có thể đang mở ở chương trình khác. Hãy dùng "Lưu bản sao".'); }
}
$('copy').onclick = () => saveOut();
$('save').onclick = () => cur.handle ? saveIn() : saveOut();
async function saveOut() {
  if (editing) commit(); await wq; const r = cur, name = PWA ? r.name : r.name.replace(/\.(tsv|log|xml)$/i, '.txt');
  try {
    const blob = r.dirty && D.editable ? await bytes() : new Blob([r.data]);
    const dl = window.claude?.use ? await claude.use('downloads') : null;
    if (dl) await dl.save({ filename: name, data: blob });
    else if (window.claude?.use) return note('Ở chế độ xem này không tải file về được. Hãy mở trang trong claude.ai.');
    else { const sh = window.SHARE_SAVE ? await SHARE_SAVE(name, blob) : null; if (sh === false) return; if (sh === null) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000); } }
    await flushSave(); r.dirty = false; await store(r); drawTabs(); ui();
  } catch (e) { if (e.code !== 'declined') note(e.code === 'host_unavailable' ? 'Ứng dụng này không lưu file được. Hãy mở trang bằng trình duyệt để tải về.' : e.code === 'rejected_extension' ? 'Trang này không tải về được định dạng đó.' : 'Chưa tải về được. Hãy thử lại.'); }
};
let origT = 0;
$('orig').onclick = async () => { if (Date.now() - origT > 4000) { origT = Date.now(); note('Mọi thay đổi trong file này sẽ mất. Bấm "Về bản gốc" lần nữa để xác nhận.'); return; } origT = 0; clearTimeout(saveT); changed = false; cur.data = cur.orig; cur.dirty = false; await store(cur); openRec(cur); };

// ---------- bảng tính ----------
let showF = false; const marks = new Set();   // marks: các ô Claude vừa sửa
async function warm(d) {
  await d.engine(); if (D !== d) return; if (!editing) drawSheet(true);
  if (d.tooBig) note('File quá lớn nên trang chỉ hiện kết quả Excel đã lưu, không tự tính lại.', full); else if (d.bad) note(`${d.bad}/${d.total} công thức cho kết quả khác số Excel đã lưu, hoặc dùng dữ liệu bên ngoài. Trang giữ nguyên số Excel đã lưu cho các ô đó.`, full);
}
$('ff').onclick = () => { if (editing) commit(); showF = !showF; ui(); drawSheet(true); };
const CH = 200, MAXC = 200;
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const S = () => D.sheets[si], cellW = c => c ? c.w ?? (c.v === undefined ? '' : String(c.v)) : '';
let cols = [], mm = new Map();
function drawSheet(keep) {
  const s = S(), ws = s.ws, top = view.scrollTop, left = view.scrollLeft, had = shown;
  $('sheets').replaceChildren(...D.sheets.map((k, i) => { const b = document.createElement('button'); b.textContent = k.name + (k.hidden ? ' (ẩn)' : ''); if (i === si) b.className = 'on'; b.onclick = () => { if (editing) commit(); si = i; sel = { r: 0, c: 0, r2: 0, c2: 0 }; view.scrollTo(0, 0); find(); drawSheet(); }; return b; }));
  const pad = D.editable ? 1 : 0, C = Math.min(MAXC - 1, Math.max(s.C + 2 * pad, 7)), R = Math.max(s.R + 20 * pad, 19);
  if (s.C >= MAXC) note(`Sheet có ${s.C + 1} cột, đang hiện ${MAXC} cột đầu.`);
  cols = []; for (let c = 0; c <= C; c++) if (!ws['!cols']?.[c]?.hidden) cols.push(c);
  const q = $('q').value.trim().toLowerCase(), hitRows = filter && q ? new Set(hits.filter(h => h.si === si).map(h => h.r)) : null;
  rows = []; for (let r = 0; r <= R; r++) if (hitRows ? hitRows.has(r) || r === 0 : !ws['!rows']?.[r]?.hidden) rows.push(r);
  mm = new Map(); if (!hitRows) for (const m of ws['!merges'] || []) {
    const rs = rows.filter(r => r >= m.s.r && r <= m.e.r), cs = cols.filter(c => c >= m.s.c && c <= m.e.c); if (!rs.length || !cs.length) continue;
    if (rs.length * cs.length > 20000) continue;
    for (const r of rs) for (const c of cs) mm.set(r + ',' + c, 0); mm.set(rs[0] + ',' + cs[0], { rs: rs.length, cs: cs.length, a: X.enc(m.s.r, m.s.c) });
  }
  const wd = c => Math.max(24, Math.min(600, Math.round(showF ? Math.max(ws['!cols']?.[c]?.wpx || 72, auto(ws, c)) : ws['!cols']?.[c]?.wpx || auto(ws, c))));
  const t = document.createElement('table'); t.className = 'g paper'; t.id = 'grid';
  t.innerHTML = `<colgroup><col style="width:48px">${cols.map(c => `<col style="width:${wd(c)}px">`).join('')}</colgroup><thead><tr><th data-all></th>${cols.map(c => `<th data-c="${c}">${XLSX.utils.encode_col(c)}</th>`).join('')}</tr></thead><tbody></tbody>`;
  t.style.width = 48 + cols.reduce((a, c) => a + wd(c), 0) + 'px';
  view.replaceChildren(t, ...hds); shown = 0; do more(); while (keep && shown < had && shown < rows.length);
  if (keep) view.scrollTo(left, top); paint();
}
function auto(ws, c) { let m = 7; if (showF) { for (let r = 0; r < 200; r++) { const k = ws[X.enc(r, c)]; if (k?.f) m = Math.max(m, k.f.length + 1); } if (m > 7) return Math.min(m * 7.5 + 14, 420); } for (let r = 0; r < 60; r++) if (!mm.has(r + ',' + c)) m = Math.max(m, cellW(ws[X.enc(r, c)]).length); return Math.min(m * 8 + 14, 320); }
function tdHtml(r, c) {
  const m = mm.get(r + ',' + c); if (m === 0) return '';
  const a = m ? m.a : X.enc(r, c), k = S().ws[a], st = D.cssOf(D.styleIdx(si, a)), hit = hitSet.has(a);
  const cls = [k && k.t === 'n' && 'n', k && (k.t === 'b' || k.t === 'e') && 'c', hit && 'hit', marks.has(si + '!' + a) && 'ai', D.stale.has(si + '!' + a) && 'old'].filter(Boolean).join(' ');
  return `<td data-a="${a}"${cls ? ` class="${cls}"` : ''}${m ? ` rowspan="${m.rs}" colspan="${m.cs}"` : ''}${st ? ` style="${st}"` : ''}>${esc(showF && k?.f ? '=' + k.f : cellW(k))}</td>`;
}
function more() {
  const b = $('grid').tBodies[0], end = Math.min(rows.length, shown + CH), ws = S().ws; let h = '';
  for (; shown < end; shown++) { const r = rows[shown], hp = ws['!rows']?.[r]?.hpx; h += `<tr${hp > 28 ? ` style="height:${Math.min(hp, 400)}px"` : ''}><th data-r="${r}">${r + 1}</th>${cols.map(c => tdHtml(r, c)).join('')}</tr>`; }
  b.insertAdjacentHTML('beforeend', h);
}
const td = a => view.querySelector(`td[data-a="${a}"]`);
view.addEventListener('scroll', () => { if (kind === 'sheet' && D && shown < rows.length && view.scrollTop + view.clientHeight > view.scrollHeight - 900) { more(); paint(); } });
const box = () => ({ r1: Math.min(sel.r, sel.r2), r2: Math.max(sel.r, sel.r2), c1: Math.min(sel.c, sel.c2), c2: Math.max(sel.c, sel.c2) });
const curA = () => X.enc(sel.r, sel.c);
function paint() {
  const b = box(), on = (r, c) => r >= b.r1 && r <= b.r2 && c >= b.c1 && c <= b.c2, one = b.r1 === b.r2 && b.c1 === b.c2;
  view.querySelectorAll('.sel,.cur').forEach(e => e.classList.remove('sel', 'cur'));
  if (!one) for (const e of view.querySelectorAll('td')) { const p = X.dec(e.dataset.a); if (on(p.r, p.c)) e.classList.add('sel'); }
  td(curA())?.classList.add('cur'); view.querySelector(`th[data-c="${sel.c}"]`)?.classList.add('sel'); view.querySelector(`th[data-r="${sel.r}"]`)?.classList.add('sel');
  $('addr').value = one ? curA() : curA() + ':' + X.enc(sel.r2, sel.c2);
  if (!editing) $('fx').value = rawOf(curA());
  grips(b);
  // tổng vùng chọn: chỉ cộng ô chắc chắn là số
  let n = 0, k = 0, tx = 0, sum = 0, mn = Infinity, mx = -Infinity; const s = S();
  const eat = c => { if (!c || c.v === undefined || c.v === '') return; k++; const v = c.t === 'n' ? c.v : D.csv ? toNum(String(c.v).trim()) : null; if (v === null && c.t === 's' && toNum(String(c.v).trim()) !== null) tx++; if (v !== null) { n++; sum += v; mn = Math.min(mn, v); mx = Math.max(mx, v); } };
  if (!one) { const vis = new Set(rows); for (const a in s.ws) if (a[0] !== '!') { const p = X.dec(a); if (on(p.r, p.c) && vis.has(p.r)) eat(s.ws[a]); } }
  const f = v => v.toLocaleString('vi-VN', { maximumFractionDigits: 4 });
  $('stat').textContent = one ? (D.stale.has(si + '!' + curA()) ? 'Ô này sẽ được tính lại khi mở bằng Excel' : D.untrusted.has(si + '!' + curA()) ? 'Số do Excel lưu, trang không tự tính lại ô này' : D.kids?.get(si + '!' + curA()) ? `Kết quả của công thức ở ${D.kids.get(si + '!' + curA())}` : `${s.R + 1} dòng, ${s.C + 1} cột`) : n ? `Tổng ${f(sum)}   Trung bình ${f(sum / n)}   Nhỏ nhất ${f(mn)}   Lớn nhất ${f(mx)}   Số ${n}/${k} ô${tx ? `   (${tx} ô là số dạng chữ, chưa cộng)` : ''}` : `${k} ô có dữ liệu${tx ? `, ${tx} ô là số dạng chữ nên không cộng được` : ''}`;
  $('sum').textContent = one ? '' : n ? `Tổng ${f(sum)}   TB ${f(sum / n)}   ${n} ô${tx ? `   (${tx} ô dạng chữ, chưa cộng)` : ''}` : tx ? `${tx} ô là số dạng chữ, không cộng được` : `${k} ô có dữ liệu`;
}
function rawOf(a) {
  const c = S().ws[a]; if (!c) return ''; if (c.f) return '=' + c.f; if (c.v === undefined) return '';
  if (c.t === 'n') { if (XLSX.SSF.is_date(c.z || '')) { const d = XLSX.SSF.parse_date_code(c.v); if (d && c.v >= 61 && !d.H && !d.M && !d.S) return [d.d, d.m].map(x => String(x).padStart(2, 0)).join('/') + '/' + d.y; } if (/%/.test(c.z || '')) return +(c.v * 100).toPrecision(14) + '%'; return String(c.v); }
  if (c.t === 's' && !D.csv && (readInput(c.v).t !== 's')) return "'" + c.v; return cellW(c) || String(c.v);
}
const anchor = (r, c) => { for (const m of S().ws['!merges'] || []) if (r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c) return m.s; return { r, c }; };
function go(r, c, ext) {
  const R = rows[rows.length - 1], C = cols[cols.length - 1]; r = Math.max(0, Math.min(R, r)); c = Math.max(0, Math.min(C, c));
  if (ext) { sel.r2 = r; sel.c2 = c; } else { const p = anchor(r, c); sel = { r: p.r, c: p.c, r2: p.r, c2: p.c }; r = p.r; c = p.c; }
  while (shown < rows.length && rows[shown - 1] < r) more(); paint();
  const e = td(X.enc(r, c)); if (e) { const a = e.getBoundingClientRect(), v = view.getBoundingClientRect(); if (a.top < v.top + 28) view.scrollTop -= v.top + 28 - a.top; else if (a.bottom > v.bottom) view.scrollTop += a.bottom - v.bottom + 4; if (a.left < v.left) view.scrollLeft -= v.left - a.left; else if (a.right > v.right) view.scrollLeft += Math.min(a.right - v.right + 4, a.left - v.left); }
}
function step(dr, dc, ext) {
  let r = ext ? sel.r2 : sel.r, c = ext ? sel.c2 : sel.c; const m = !ext && (S().ws['!merges'] || []).find(m => m.s.r === r && m.s.c === c); if (m) { if (dr > 0) r = m.e.r; if (dc > 0) c = m.e.c; }
  if (dr) { let i = rows.indexOf(r); if (i < 0) i = 0; r = rows[Math.max(0, Math.min(rows.length - 1, i + dr))]; } if (dc) { let i = cols.indexOf(c); if (i < 0) i = 0; c = cols[Math.max(0, Math.min(cols.length - 1, i + dc))]; } go(r, c, ext);
}
// ---------- chọn vùng bằng tay: kéo chấm tròn ở góc vùng chọn, hoặc nhấn giữ một ô rồi kéo ----------
let pressed = 0;
const hds = ['a', 'b'].map(k => { const h = document.createElement('div'); h.className = 'hd'; h.hidden = true; h.dataset.k = k; return h; });
function grips(b) {
  const spot = (r, c) => { const g = (S().ws['!merges'] || []).find(m => r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c); return td(g ? X.enc(g.s.r, g.s.c) : X.enc(r, c)); };
  const lastR = rows.filter(r => r <= b.r2 && r >= b.r1).pop() ?? b.r2, lastC = cols.filter(c => c <= b.c2 && c >= b.c1).pop() ?? b.c2;
  [[hds[0], spot(b.r1, b.c1), 0], [hds[1], spot(lastR, lastC), 1]].forEach(([h, e, end]) => { h.hidden = !e || ptr === 'mouse'; if (e) { h.style.left = e.offsetLeft + (end ? e.offsetWidth : 0) + 'px'; h.style.top = e.offsetTop + (end ? e.offsetHeight : 0) + 'px'; } });
}
let pull = null;   // đang kéo: vị trí ngón tay và vòng tự cuộn khi tới mép
function reach() {
  if (!pull) return; const v = view.getBoundingClientRect(), m = 44, { x, y } = pull;
  const dx = x > v.right - m ? 1 : x < v.left + m ? -1 : 0, dy = y > v.bottom - m ? 1 : y < v.top + m + 26 ? -1 : 0; if (dx || dy) view.scrollBy(dx * 9, dy * 9);
  const t = document.elementsFromPoint(Math.max(v.left + 2, Math.min(v.right - 2, x)), Math.max(v.top + 30, Math.min(v.bottom - 2, y))).find(e => e.matches?.('td[data-a]'));
  if (t) { const p = X.dec(t.dataset.a); if (p.r !== sel.r2 || p.c !== sel.c2) { sel.r2 = p.r; sel.c2 = p.c; paint(); } }
  if (!full) arm(); pull.raf = requestAnimationFrame(reach);
}
const pullOn = (x, y) => { if (editing) commit(); pull = { x, y }; reach(); }, pullOff = () => { if (pull) { cancelAnimationFrame(pull.raf); pull = null; pressed = Date.now(); } };
for (const h of hds) {
  h.addEventListener('pointerdown', e => { e.preventDefault(); e.stopPropagation(); const b = box(); sel = h.dataset.k === 'b' ? { r: b.r1, c: b.c1, r2: b.r2, c2: b.c2 } : { r: b.r2, c: b.c2, r2: b.r1, c2: b.c1 }; h.setPointerCapture(e.pointerId); pullOn(e.clientX, e.clientY); });
  h.addEventListener('pointermove', e => { if (pull) { pull.x = e.clientX; pull.y = e.clientY; } }); for (const n of ['pointerup', 'pointercancel']) h.addEventListener(n, pullOff);
}
let lp = 0, lx = 0, ly = 0, held = false;
view.addEventListener('touchstart', e => {
  clearTimeout(lp); held = false; if (kind !== 'sheet' || !D || e.touches.length > 1 || e.target.closest('.hd')) return; const t = e.target.closest('td[data-a]'), o = e.touches[0]; if (!t) return; lx = o.clientX; ly = o.clientY;
  lp = setTimeout(() => { held = true; const p = anchor(X.dec(t.dataset.a).r, X.dec(t.dataset.a).c); if (editing) commit(); sel = { r: p.r, c: p.c, r2: p.r, c2: p.c }; paint(); pullOn(lx, ly); }, 380);
}, { passive: true });
view.addEventListener('touchmove', e => { const o = e.touches[0]; if (held) { e.preventDefault(); if (pull) { pull.x = o.clientX; pull.y = o.clientY; } } else if (Math.hypot(o.clientX - lx, o.clientY - ly) > 9) clearTimeout(lp); }, { passive: false });
for (const n of ['touchend', 'touchcancel']) view.addEventListener(n, e => { clearTimeout(lp); if (held) { held = false; pullOff(); if (e.cancelable) e.preventDefault(); } }, { passive: false });
view.addEventListener('contextmenu', e => { if (kind === 'sheet' && ptr !== 'mouse') e.preventDefault(); });

// ---------- nút Tính tổng ----------
$('sg').onclick = () => {
  if (editing) commit(); const s = S(), b = box(), has = a => { const c = s.ws[a]; return !!c && c.v !== undefined && c.v !== '' || !!c?.f; }, num = a => { const c = s.ws[a]; return !!c && (c.t === 'n' || D.csv && toNum(String(c.v ?? '').trim()) !== null); }, tot = a => /^(SUM|SUBTOTAL)\(/i.test(s.ws[a]?.f || '');
  const out = [], put = (r, c, r1, c1, r2, c2) => { const g = X.enc(r1, c1) + ':' + X.enc(r2, c2); let v = '=SUM(' + g + ')'; if (D.csv) { v = 0; for (let i = r1; i <= r2; i++) for (let j = c1; j <= c2; j++) v += toNum(String(s.ws[X.enc(i, j)]?.v ?? '').trim()) || 0; v = +v.toPrecision(15); } out.push({ a: X.enc(r, c), input: v }); };
  if (b.r1 === b.r2 && b.c1 === b.c2) {
    const { r1: r, c1: c } = b; if (has(X.enc(r, c))) return note('Hãy kéo chọn vùng số cần cộng, hoặc chọn ô trống ngay dưới cột số, rồi bấm Tính tổng.');
    let i = r; while (i > 0 && num(X.enc(i - 1, c)) && !tot(X.enc(i - 1, c))) i--; if (i < r) put(r, c, i, c, r - 1, c); else { let j = c; while (j > 0 && num(X.enc(r, j - 1)) && !tot(X.enc(r, j - 1))) j--; if (j < c) put(r, c, r, j, r, c - 1); }
    if (!out.length) return note('Không thấy số nào ngay phía trên hoặc bên trái ô này.');
  } else {
    const R = Math.min(b.r2, s.R), C = Math.min(b.c2, s.C); if (b.r1 > R || b.c1 > C) return note('Vùng chọn không có dữ liệu.');
    if (b.r1 === b.r2) put(b.r1, C + 1, b.r1, b.c1, b.r1, C);
    else for (let c = b.c1; c <= C; c++) { let e = R; while (e > b.r1 && !has(X.enc(e, c))) e--; let any = false; for (let r = b.r1; r <= e; r++) if (num(X.enc(r, c))) any = true; if (!any) continue; if (tot(X.enc(e, c))) return note(`Ô ${X.enc(e, c)} trong vùng chọn đã là công thức tổng. Hãy chọn lại, bỏ ô đó ra để không cộng trùng.`); put(R + 1 > e + 1 && b.r2 >= R && e < R ? R + 1 : e + 1, c, b.r1, c, e, c); }
    if (!out.length) return note('Vùng chọn không có ô số nào. Nếu số đang ở dạng chữ, hãy nhập lại dưới dạng số.');
    const row = Math.max(...out.map(o => X.dec(o.a).r)); if (b.r1 !== b.r2) out.forEach(o => { o.a = X.enc(row, X.dec(o.a).c); });
  }
  const busy = out.find(o => has(o.a)); if (busy) return note(`Ô ${busy.a} đã có dữ liệu nên chưa ghi tổng. Hãy chọn vùng khác, hoặc chọn một ô trống dưới cột số.`);
  write(out).then(() => { const p = X.dec(out[0].a); go(p.r, p.c); });
};
let drag = false;
view.addEventListener('pointerdown', e => {
  if (kind !== 'sheet' || !D) return; const t = e.target.closest('td,th'); if (!t || !$('grid')?.contains(t)) return; if (editing) commit();
  const s = S();
  if (t.dataset.a) { const p = X.dec(t.dataset.a); if (e.pointerType === 'mouse') { drag = true; go(p.r, p.c, e.shiftKey); } }
  else if (t.dataset.c && e.pointerType === 'mouse') pickHead(t); else if (t.dataset.r && e.pointerType === 'mouse') pickHead(t); else if ('all' in t.dataset) { sel = { r: 0, c: 0, r2: s.R, c2: s.C }; paint(); }
  if (e.pointerType === 'mouse') { e.preventDefault(); view.focus({ preventScroll: true }); }
});
function pickHead(t) { const s = S(); sel = t.dataset.c ? { r: 0, c: +t.dataset.c, r2: s.R, c2: +t.dataset.c } : { r: +t.dataset.r, c: 0, r2: +t.dataset.r, c2: s.C }; paint(); }
view.addEventListener('click', e => { if (kind !== 'sheet' || !D || ptr === 'mouse') return; const t = $('grid')?.contains(e.target) && e.target.closest('td,th'); if (!t) return; if (t.dataset.a) { const p = X.dec(t.dataset.a); go(p.r, p.c); } else if (t.dataset.c || t.dataset.r) pickHead(t); });
view.addEventListener('pointerover', e => { if (!drag) return; const t = e.target.closest('td'); if (t) { const p = X.dec(t.dataset.a); sel.r2 = p.r; sel.c2 = p.c; paint(); } });
addEventListener('pointerup', () => drag = false);
view.addEventListener('dblclick', () => { if (kind === 'sheet' && D) { if (full) show(); $('fx').focus(); } });

function commit(dr = 0, dc = 0) {
  if (!editing) return; editing = false; const v = $('fx').value; if (v !== rawOf(curA())) write([{ a: curA(), input: v }]); else { const e = td(curA()); if (e) e.textContent = cellW(S().ws[curA()]); }
  if (dr || dc) step(dr, dc); else paint();
}
let wq = Promise.resolve();
// bộ tính nạp ngầm sau khi mở file; các lần ghi xếp hàng chờ nó
function write(list, i = si) { const d = D; let bad = []; wq = wq.then(async () => { if (!d.csv && (d.hasFormulas() || list.some(o => String(o.input).trim()[0] === '='))) { if (!d.wbx && !d.noCalc) $('stat').textContent = 'Đang nạp bộ tính công thức…'; await d.engine(); } if (D === d) bad = write1(list, i); }).catch(e => { console.error(e); bad = list.map(o => ({ a: o.a, why: 'Có lỗi khi ghi ô này.' })); }); return wq.then(() => bad); }
function write1(list, i) { const bad = D.edit(i, list); if (bad.length) note(bad[0].why); if (bad.length < list.length) touch(); if (!D.csv && D.stale.size && !warned.has(D)) { warned.add(D); note(D.noCalc ? 'Chưa nạp được bộ tính nên các công thức chưa được tính lại (gạch chân chấm). Excel sẽ tự tính khi mở file.' : 'Một số công thức không tính lại được ở đây (gạch chân chấm). Excel sẽ tự tính lại khi mở file.'); } drawSheet(true); return bad; }
const warned = new WeakSet();
$('fx').onfocus = () => { if (D?.editable) { const why = D.blocked(si, curA()); if (why) { note(why); $('fx').blur(); } } };
$('fx').oninput = () => { editing = true; const e = td(curA()); if (e) e.textContent = $('fx').value; };
$('fx').onkeydown = e => { if (e.isComposing) return; if (e.key === 'Enter' || e.key === 'Tab') { e.preventDefault(); editing = true; view.focus({ preventScroll: true }); e.key === 'Enter' ? commit(e.shiftKey ? -1 : 1) : commit(0, e.shiftKey ? -1 : 1); } else if (e.key === 'Escape') { editing = false; view.focus({ preventScroll: true }); drawSheet(true); } };
$('fx').onblur = () => commit(); $('okb').onpointerdown = e => { e.preventDefault(); }; $('okb').onclick = () => { editing = true; commit(1); };
const selList = () => { const b = box(), l = []; for (let r = b.r1; r <= Math.min(b.r2, Math.max(S().R, b.r1)); r++) for (let c = b.c1; c <= Math.min(b.c2, Math.max(S().C, b.c1)); c++) if (rows.includes(r)) l.push(X.enc(r, c)); return l; };
view.addEventListener('keydown', e => {
  if (kind !== 'sheet' || !D || e.isComposing) return; const mv = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], PageDown: [20, 0], PageUp: [-20, 0], Enter: [1, 0], Tab: [0, e.shiftKey ? -1 : 1] }[e.key], ctl = e.ctrlKey || e.metaKey;
  if (mv && !ctl) { e.preventDefault(); step(...mv, e.shiftKey && /Arrow|Page/.test(e.key)); }
  else if (e.key === 'Home' || e.key === 'End') { e.preventDefault(); go(ctl ? (e.key === 'Home' ? 0 : S().R) : sel.r, e.key === 'Home' ? 0 : S().C); }
  else if (ctl && e.key === 'a') { e.preventDefault(); sel = { r: 0, c: 0, r2: S().R, c2: S().C }; paint(); }
  else if (!D.editable) return;
  else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); const l = selList().filter(a => S().ws[a]); if (l.length) write(l.map(a => ({ a, input: '' }))); }
  else if (e.key === 'F2') { e.preventDefault(); $('fx').focus(); }
  else if (e.key.length === 1 && !ctl && !e.altKey || e.key === 'Process') { if (D.blocked(si, curA())) return note(D.blocked(si, curA())); $('fx').focus(); $('fx').value = ''; }
});
document.addEventListener('copy', e => { if (kind !== 'sheet' || !D || document.activeElement !== view) return; const b = box(), out = []; for (const r of rows) if (r >= b.r1 && r <= Math.min(b.r2, S().R)) out.push(cols.filter(c => c >= b.c1 && c <= Math.min(b.c2, S().C)).map(c => { const t = cellW(S().ws[X.enc(r, c)]); return /[\t\n"]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t; }).join('\t')); e.clipboardData.setData('text/plain', out.join('\n')); e.preventDefault(); });
document.addEventListener('paste', e => {
  if (kind !== 'sheet' || !D?.editable || document.activeElement !== view) return; e.preventDefault(); const t = e.clipboardData.getData('text/plain').replace(/\r\n?/g, '\n'); if (!t) return;
  const g = tsv(t), l = []; g.forEach((r, i) => r.forEach((v, j) => l.push({ a: X.enc(sel.r + i, sel.c + j), input: v }))); if (l.length > 50000) return note('Vùng dán quá lớn (trên 50.000 ô).'); write(l).then(paint); sel.r2 = sel.r + g.length - 1; sel.c2 = sel.c + Math.max(...g.map(r => r.length)) - 1; paint();
});
function tsv(t) { const o = []; let r = [], f = '', q = false; for (let i = 0; i < t.length; i++) { const c = t[i]; if (q) { if (c === '"') { if (t[i + 1] === '"') { f += c; i++; } else q = false; } else f += c; } else if (c === '"' && !f) q = true; else if (c === '\t') { r.push(f); f = ''; } else if (c === '\n') { r.push(f); o.push(r); r = []; f = ''; } else f += c; } if (f || r.length) { r.push(f); o.push(r); } return o; }

// ---------- Word ----------
async function drawWord(caret) {
  let h = $('doc'), st = $('docst'); const top = view.scrollTop;
  if (!h) { h = document.createElement('div'); h.id = 'doc'; h.className = 'paper'; st = document.createElement('div'); st.id = 'docst'; view.replaceChildren(st, h); h.spellcheck = false; bindWord(h); }
  await D.render(h, st); h.contentEditable = D.editable && !gate; zoom();
  if (caret) { const el = h.querySelector(`p[data-p="${caret.i}"]`); if (el) { h.focus({ preventScroll: true }); const a = domPoint(el, caret.a), b = caret.b === undefined ? a : domPoint(el, caret.b); getSelection().setBaseAndExtent(...a, ...b); view.scrollTop = top; const q = el.getBoundingClientRect(), v = view.getBoundingClientRect(); if (q.bottom > v.bottom || q.top < v.top) el.scrollIntoView({ block: 'center' }); } } else view.scrollTop = top;
  if ($('q').value) find(true);
}
const pOf = n => (n?.nodeType === 1 ? n : n?.parentElement)?.closest('p[data-p]');
function where() {
  const s = getSelection(); if (!s.rangeCount) return null; const r = s.getRangeAt(0), a = pOf(r.startContainer), b = pOf(r.endContainer); if (!a || !b || !$('doc').contains(a)) return null;
  return { i: +a.dataset.p, j: +b.dataset.p, a: domOffset(a, r.startContainer, r.startOffset), b: domOffset(b, r.endContainer, r.endOffset), el: a, one: a === b, col: r.collapsed };
}
let lastP = -1, lastT = 0;
const nb = s => s.replace(/\u00a0/g, ' ');
function sync(el) {
  const p = D.ps[+el.dataset.p], A = D.text(p); let B = domText(el); if (B.endsWith('\n') && !A.endsWith('\n')) B = B.slice(0, -1);
  if (nb(A) === nb(B)) return false; let i = 0; while (i < A.length && i < B.length && nb(A[i]) === nb(B[i])) i++; let j = 0; while (j < A.length - i && j < B.length - i && nb(A[A.length - 1 - j]) === nb(B[B.length - 1 - j])) j++;
  if (+el.dataset.p !== lastP || Date.now() - lastT > 1500) D.mark(); lastP = +el.dataset.p; lastT = Date.now();
  D.replace(p, i, A.length - j, nb(B.slice(i, B.length - j))); touch(); return true;
}
// các thao tác đổi cấu trúc: sửa XML rồi vẽ lại, chạy lần lượt
function op(f) { return busy = busy.then(async () => { const c = f(); if (c) { lastP = -1; touch(); await drawWord(c); } }).catch(e => { console.error(e); return drawWord(); }); }
function cutSel(w) { const ok = D.cut(D.ps[w.i], w.a, D.ps[w.j], w.b); if (!ok) note('Không xóa được vùng chọn vắt qua bảng hoặc ngắt trang. Hãy chọn từng phần.'); return ok; }
function insert(w, text) {
  D.mark(); if (!w.col && !cutSel(w)) return null; const parts = text.replace(/\r\n?/g, '\n').split('\n'); let p = D.ps[w.i], a = w.a;
  parts.forEach((s, k) => { if (k) { p = D.split(p, a); a = 0; } if (s) { D.replace(p, a, a, s); a += s.length; } }); return { i: D.ps.indexOf(p), a };
}
function bindWord(h) {
  h.addEventListener('beforeinput', e => {
    if (e.isComposing && e.inputType !== 'insertParagraph') return; const t = e.inputType, w = where(); if (!w) { e.preventDefault(); return; }
    const stop = f => { e.preventDefault(); op(f); }, p = D.ps[w.i];
    if (t === 'insertParagraph') return stop(() => { D.mark(); if (!w.col && !cutSel(w)) return null; const q = D.split(D.ps[w.i], w.a); return { i: D.ps.indexOf(q), a: 0 }; });
    if (t === 'insertLineBreak') return stop(() => { D.mark(); if (!w.col && !cutSel(w)) return null; D.replace(D.ps[w.i], w.a, w.a, '\n'); return { i: w.i, a: w.a + 1 }; });
    if (/^insertFrom|^insertReplacement/.test(t)) { const s = e.dataTransfer?.getData('text/plain') ?? e.data ?? ''; if (t === 'insertReplacementText' && e.getTargetRanges?.()[0]) { const g = e.getTargetRanges()[0], el = pOf(g.startContainer); if (el) return stop(() => { D.mark(); const a = domOffset(el, g.startContainer, g.startOffset), b = domOffset(el, g.endContainer, g.endOffset); D.replace(D.ps[+el.dataset.p], a, b, s); return { i: +el.dataset.p, a: a + s.length }; }); } return s ? stop(() => insert(w, s)) : e.preventDefault(); }
    if (/^format/.test(t)) { e.preventDefault(); const n = { formatBold: 'b', formatItalic: 'i', formatUnderline: 'u' }[t]; if (n) fmt(n); return; }
    if (/^history/.test(t)) { e.preventDefault(); t === 'historyUndo' ? undo() : redo(); return; }
    if (!w.one) { if (/^delete/.test(t)) return stop(() => { D.mark(); return cutSel(w) ? { i: w.i, a: w.a } : null; }); if (t === 'insertText') return stop(() => insert(w, e.data || '')); return e.preventDefault(); }
    if (w.col && /^delete.*Backward$/.test(t) && w.a === 0) return stop(() => { const q = p.previousElementSibling; if (q?.localName !== 'p') return null; D.mark(); const at = D.join(q, p); return at < 0 ? null : { i: D.ps.indexOf(q), a: at }; });
    if (w.col && /^delete.*Forward$/.test(t) && w.a === D.text(p).length) return stop(() => { const q = p.nextElementSibling; if (q?.localName !== 'p') return null; D.mark(); return D.join(p, q) < 0 ? null : { i: w.i, a: w.a }; });
    if (!/^(insertText|insertCompositionText|delete(?!ByDrag))/.test(t)) e.preventDefault();
  });
  h.addEventListener('input', () => { const el = pOf(getSelection().anchorNode); if (el && el.isConnected && h.querySelectorAll('p[data-p]').length === new Set([...h.querySelectorAll('p[data-p]')].map(x => x.dataset.p)).size) sync(el); else op(() => null) || drawWord(); });
  h.addEventListener('keydown', e => { if (e.key === 'Tab' && !e.isComposing) { e.preventDefault(); const w = where(); if (w) op(() => insert(w, '\t')); } });
  h.addEventListener('drop', e => { if (!e.dataTransfer.files.length) e.preventDefault(); });
  h.addEventListener('click', e => { if (e.target.closest('a') && !e.ctrlKey && !e.metaKey && D.editable) e.preventDefault(); });
}
function fmt(n) {
  if (kind === 'sheet') { if (n !== 'u' && D.flag(si, selList().slice(0, 5000), n)) { touch(); drawSheet(true); } else if (D.blocked(si, curA())) note(D.blocked(si, curA())); return; }
  const w = where(); if (!w || w.col) return note('Hãy bôi đen phần chữ cần định dạng trước.'); note('');
  op(() => { D.mark(); const l = []; for (let k = w.i; k <= w.j; k++) l.push({ p: D.ps[k], a: k === w.i ? w.a : 0, b: k === w.j ? w.b : D.text(D.ps[k]).length }); return D.format(l, n) ? { i: w.i, a: w.a, b: w.one ? w.b : D.text(D.ps[w.i]).length } : null; });
}
for (const [i, n] of [['fb', 'b'], ['fi', 'i'], ['fu', 'u']]) { $(i).onpointerdown = e => e.preventDefault(); $(i).onclick = () => fmt(n); }
function undo() { return hist('undo'); } function redo() { hist('redo'); }
async function hist(k) { if (k === 'undo' && kind === 'text' && D?.undoT?.length) { D.text = D.undoT.pop(); drawText(); touch(); return; } if (!D?.[k]) return; if (kind === 'sheet') { if (editing) commit(); await wq; if (kind !== 'sheet') return; const o = D[k](); if (o) { si = o.si; touch(); drawSheet(true); const p = X.dec(o.a); go(p.r, p.c); } } else return op(() => { const w = where(); return D[k]() ? { i: w?.i ?? 0, a: w?.a ?? 0 } : null; }); }
$('undo').onclick = undo; $('redo').onclick = redo;
addEventListener('keydown', e => {
  const c = e.ctrlKey || e.metaKey, k = e.key.toLowerCase(); if (!c || !D || $('ai').contains(e.target)) return;
  if (k === 'f') { e.preventDefault(); $('q').focus(); $('q').select(); } else if (k === 's') { e.preventDefault(); $('save').click(); }
  else if (e.target.matches('input,textarea') || !D.editable) return;
  else if (k === 'z' || k === 'y') { e.preventDefault(); k === 'y' || e.shiftKey ? redo() : undo(); }
  else if (/^[biu]$/.test(k) && (kind === 'word' || kind === 'sheet' && !D.csv)) { e.preventDefault(); fmt(k); }
});

// ---------- slide ----------
const slideZoom = () => $('zoom').value === 'fit' ? (innerWidth < 700 ? 'fit-width' : 'automatic') : +$('zoom').value;
async function drawSlides() { const h = document.createElement('div'); h.id = 'deck'; view.replaceChildren(h); await D.mount(h, view, slideZoom(), () => ui()); }
async function turn(d) { const i = D.at + d; if (i < 0 || i >= D.n) return; D.at = i; await D.c?.goToSlide(i); ui(); fit(); }
$('sp').onclick = () => turn(-1); $('sn').onclick = () => turn(1);
// Trình chiếu: slide vẽ ở cỡ gốc rồi tự phóng cho vừa khít khung; điện thoại cầm dọc thì xoay ngang slide để lấp đầy màn hình
let turned = false, spin = null;   // spin: người dùng tự chọn xoay hay không (null = tự động)
function fit() {
  const h = $('deck'), s = h?.querySelector('.rpv-normalized-slide'); if (!s || D?.mode !== 'slide') return;
  const w = s.offsetWidth, t = s.offsetHeight, W = view.clientWidth, H = view.clientHeight; if (!w || !t) return;
  turned = spin ?? (matchMedia('(pointer:coarse)').matches && (W < H) !== (w < t));
  const k = turned ? Math.min(W / t, H / w) : Math.min(W / w, H / t);
  h.style.cssText = `width:${w}px;height:${t}px;transform:translate(-50%,-50%) rotate(${turned ? 90 : 0}deg) scale(${k})`; view.scrollTo(0, 0);
}
async function present(on) {
  const i = D.at, m = D; if (!on && document.fullscreenElement) document.exitFullscreen().catch(() => { });
  body.classList.toggle('one', on); spin = null; $('deck').style.cssText = '';
  if (on) { try { await document.documentElement.requestFullscreen(); await screen.orientation.lock('landscape'); } catch { } if (D !== m) return; }
  D.set({ mode: on ? 'slide' : 'continuous' }); await D.c?.setZoom(on ? 100 : slideZoom()); await D.c?.goToSlide(i); if (D !== m) return; D.at = i; ui();
  if (on) { fit(); requestAnimationFrame(fit); setTimeout(fit, 300); hide(); view.focus({ preventScroll: true }); }
}
$('sm').onclick = () => present(D.mode !== 'slide'); $('rt').onclick = () => { spin = !turned; fit(); };
$('nt').onclick = () => { D.showNotes = !D.showNotes; ui(); };
view.addEventListener('keydown', e => { if (kind !== 'slide' || D?.mode !== 'slide' || e.ctrlKey || e.metaKey || e.altKey) return; const d = { ArrowRight: 1, ArrowDown: 1, PageDown: 1, ' ': e.shiftKey ? -1 : 1, Enter: 1, ArrowLeft: -1, ArrowUp: -1, PageUp: -1 }[e.key]; if (d) { e.preventDefault(); turn(d); } });
let sw = null; view.addEventListener('touchstart', e => { sw = kind === 'slide' && D?.mode === 'slide' && e.touches.length === 1 ? [e.touches[0].clientX, e.touches[0].clientY] : null; }, { passive: true });
view.addEventListener('touchend', e => { if (!sw) return; const t = e.changedTouches[0], x = t.clientX - sw[0], y = t.clientY - sw[1]; sw = null; const d = turned && Math.abs(y) > Math.abs(x) ? y : x; if (Math.abs(d) > 50 && Math.max(Math.abs(x), Math.abs(y)) > 2 * Math.min(Math.abs(x), Math.abs(y)) && (turned || d === x)) turn(d < 0 ? 1 : -1); }, { passive: true });

// ---------- PDF ----------
async function openPdf(u) {
  const src = CDN + 'pdfjs-dist@3.11.174/build/pdf.worker.min.js'; if (PWA) pdfjsLib.GlobalWorkerOptions.workerSrc = src; else try { pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([`importScripts(${JSON.stringify(src)})`], { type: 'text/javascript' })); } catch { pdfjsLib.GlobalWorkerOptions.workerSrc = src; }
  const pdf = await pdfjsLib.getDocument({ data: u, isEvalSupported: false, cMapUrl: CDN + 'pdfjs-dist@3.11.174/cmaps/', cMapPacked: true }).promise, sizes = [];
  for (let i = 1; i <= pdf.numPages; i++) { const v = (await pdf.getPage(i)).getViewport({ scale: 1 }); sizes.push([v.width, v.height]); } return { pdf, sizes, txt: [], notes: [] };
}
let io;
function drawPdf() {
  const m = D, z = scale(m.sizes[0][0] + 32, 96 / 72), at = view.scrollHeight ? view.scrollTop / view.scrollHeight : 0; io?.disconnect();
  view.replaceChildren(...m.sizes.map(([w, h], i) => { const d = document.createElement('div'); d.className = 'pg paper'; d.dataset.i = i + 1; d.style.cssText = `width:${w * z}px;height:${h * z}px;--scale-factor:${z}`; return d; })); view.scrollTop = at * view.scrollHeight;
  io = new IntersectionObserver(es => es.forEach(async e => { const d = e.target; if (!e.isIntersecting) { d.replaceChildren(); d.dataset.on = ''; return; } if (d.dataset.on) return; d.dataset.on = 1; const g = await m.pdf.getPage(+d.dataset.i), v = g.getViewport({ scale: z }), k = Math.min(devicePixelRatio || 1, 2), c = document.createElement('canvas'); c.width = v.width * k; c.height = v.height * k; await g.render({ canvasContext: c.getContext('2d'), viewport: v, transform: [k, 0, 0, k, 0, 0] }).promise; const t = document.createElement('div'); t.className = 'tl'; if (!d.dataset.on || d.childElementCount) return; d.replaceChildren(c, t); await pdfjsLib.renderTextLayer({ textContentSource: await g.getTextContent(), container: t, viewport: v }).promise; }), { root: view, rootMargin: '800px' });
  view.querySelectorAll('.pg').forEach(e => io.observe(e)); $('stat').textContent = m.sizes.length + ' trang';
}
const scale = (w, one) => $('zoom').value === 'fit' ? Math.min(one, view.clientWidth / w) : +$('zoom').value / 100 * one;
function zoom() { const h = $('doc'); if (!h) return; h.style.zoom = 1; const w = Math.max(...[...h.querySelectorAll('section')].map(s => s.offsetWidth), 300) + 32; h.style.zoom = scale(w, 1); }
$('zoom').onchange = () => kind === 'slide' ? D.c?.setZoom(slideZoom()) : kind === 'pdf' ? drawPdf() : zoom();
let vw = 0; const ro = new ResizeObserver(() => { if (kind === 'slide' && D?.mode === 'slide') return fit(); if (view.clientWidth === vw) return; vw = view.clientWidth; if (D && $('zoom').value === 'fit') kind === 'word' ? zoom() : kind === 'pdf' && view.querySelector('.pg') && drawPdf(); }); ro.observe(view);

// ---------- text ----------
function drawText() {
  if (D.preview) { const d = document.createElement('div'); d.id = 'md'; d.innerHTML = DOMPurify.sanitize(marked.parse(D.text), { FORBID_TAGS: ['style', 'form'], FORBID_ATTR: ['style'] }); view.replaceChildren(d); }
  else { const t = document.createElement('textarea'); t.id = 'ta'; t.value = D.text; t.setAttribute('aria-label', 'Nội dung file'); if (!D.md && !/\.txt$/i.test(cur.name)) t.className = 'mono'; const fit = () => { const y = view.scrollTop; t.style.height = 0; t.style.height = t.scrollHeight + 'px'; view.scrollTop = y; }; t.oninput = () => { D.text = t.value; fit(); touch(); }; t.readOnly = gate; view.replaceChildren(t); fit(); }
}
$('ed').onclick = () => { setGate(!gate); if (gate) document.activeElement?.blur(); ui(); };
$('mdv').onclick = () => { D.preview = !D.preview; gate = false; drawText(); ui(); };

// ---------- tìm ----------
let hitSet = new Set(), findT = 0;
async function find(stay) {
  if (!D) return; const q = $('q').value.trim().toLowerCase(); hits = []; hitSet = new Set(); const old = hitAt; hitAt = -1; if (window.Highlight) { CSS.highlights.delete('hit'); CSS.highlights.delete('now'); }
  if (!q && kind === 'slide') D.c?.clearSearchHighlights();
  if (q) {
    if (kind === 'sheet') { D.sheets.forEach((s, i) => { if (s.hidden && i !== si) return; for (const a in s.ws) if (a[0] !== '!' && cellW(s.ws[a]).toLowerCase().includes(q)) hits.push({ si: i, a, ...X.dec(a) }); }); hits.sort((x, y) => (x.si !== si) - (y.si !== si) || x.si - y.si || x.r - y.r || x.c - y.c); hits.forEach(h => h.si === si && hitSet.add(h.a)); }
    else if (kind === 'pdf') { const m = D; for (let i = 1; i <= m.sizes.length; i++) { m.txt[i] ||= (await (await m.pdf.getPage(i)).getTextContent()).items.map(t => t.str + (t.hasEOL ? ' ' : '')).join('').toLowerCase(); if (D !== m || $('q').value.trim().toLowerCase() !== q) return; for (let p = -1; (p = m.txt[i].indexOf(q, p + 1)) >= 0;) hits.push({ page: i }); } }
    else if (kind === 'slide') { D.c?.clearSearchHighlights(); hits = (D.c?.search(q) || []).map(res => ({ res })); }
    else if ($('ta')) { const t = D.text.toLowerCase(); for (let p = -1; (p = t.indexOf(q, p + 1)) >= 0;) hits.push({ at: p, n: q.length }); }
    else for (const el of (kind === 'word' ? $('doc').querySelectorAll('p') : [$('md')])) { const t = domText(el).toLowerCase(); for (let p = -1; (p = t.indexOf(q, p + 1)) >= 0 && hits.length < 5000;) { const r = document.createRange(); r.setStart(...domPoint(el, p)); r.setEnd(...domPoint(el, p + q.length)); hits.push({ range: r }); } }
    if (hits[0]?.range && window.Highlight) CSS.highlights.set('hit', new Highlight(...hits.map(h => h.range)));
  }
  $('hits').textContent = q ? hits.length + ' kết quả' : ''; if (stay) hitAt = Math.min(old, hits.length - 1);
}
function jump(d) {
  if (!hits.length) return; hitAt = (hitAt + d + hits.length) % hits.length; const h = hits[hitAt]; $('hits').textContent = `${hitAt + 1}/${hits.length}`;
  if (h.a) { if (h.si !== si) { si = h.si; hitSet = new Set(hits.filter(k => k.si === si).map(k => k.a)); drawSheet(); } go(h.r, h.c); }
  else if (h.res) D.c?.highlightSearchResult(h.res, { borderColor: '#D2051E', backgroundColor: 'transparent', boxShadow: 'none' });
  else if (h.page) view.querySelector(`.pg[data-i="${h.page}"]`).scrollIntoView(); else if (h.range) { if (window.Highlight) CSS.highlights.set('now', new Highlight(h.range)); h.range.startContainer.parentElement.scrollIntoView({ block: 'center' }); }
  else { const t = $('ta'); t.focus(); t.setSelectionRange(h.at, h.at + h.n); view.scrollTop = t.scrollHeight * h.at / Math.max(1, D.text.length) - view.clientHeight / 2; }
}
$('q').oninput = () => { clearTimeout(findT); findT = setTimeout(async () => { await find(); if (kind === 'sheet') drawSheet(); }, 200); };
$('q').onkeydown = async e => { if (e.key === 'Enter') { clearTimeout(findT); if (hitAt < 0) { await find(); if (kind === 'sheet') drawSheet(); } jump(e.shiftKey ? -1 : 1); } };
$('next').onclick = () => jump(1); $('prev').onclick = () => jump(-1);
$('flt').onclick = () => { filter = !filter; $('flt').setAttribute('aria-pressed', filter);  if (filter && !$('q').value) { note('Gõ từ cần lọc vào ô Tìm. Dòng 1 luôn được giữ làm tiêu đề.'); $('q').focus(); } drawSheet(); };

// ---------- mở / tạo ----------
$('open').onclick = async () => { if (!PWA || !window.showOpenFilePicker) return $('file').click(); try { add(await showOpenFilePicker({ multiple: true })); } catch { } }; $('file').onchange = e => { add([...e.target.files]); e.target.value = ''; };
$('new').onclick = e => { e.stopPropagation(); $('menu').hidden = !$('menu').hidden; }; addEventListener('click', () => $('menu').hidden = true);
$('menu').onclick = async e => { const x = e.target.dataset.n; if (!x) return; const n = { xlsx: 'Bảng tính', docx: 'Văn bản', txt: 'Ghi chú' }[x]; let k = 1; while (recs.some(r => r.name === `${n} ${k}.${x}`)) k++; add([new File([x === 'xlsx' ? await mkXlsx([]) : x === 'docx' ? await mkDocx([['', '']]) : ''], `${n} ${k}.${x}`)], true); };
addEventListener('dragover', e => { if (e.dataTransfer.types.includes('Files')) { e.preventDefault(); view.classList.add('drop'); } }); addEventListener('dragleave', e => { if (!e.relatedTarget) view.classList.remove('drop'); });
addEventListener('drop', async e => { view.classList.remove('drop'); if (!e.dataTransfer.files.length) return; e.preventDefault(); const l = [...e.dataTransfer.files]; if (PWA && DataTransferItem.prototype.getAsFileSystemHandle) { const h = await Promise.all([...e.dataTransfer.items].filter(i => i.kind === 'file').map(i => i.getAsFileSystemHandle())); if (h.every(x => x?.kind === 'file')) return add(h); } add(l); });

const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', CTY = 'application/vnd.openxmlformats-officedocument.';
const rels = l => H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + l.map(([t, p], i) => `<Relationship Id="rId${i + 1}" Type="${RT}/${t}" Target="${p}"/>`).join('') + '</Relationships>';
const types = l => H + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' + l.map(([p, t]) => `<Override PartName="/${p}" ContentType="${CTY}${t}+xml"/>`).join('') + '</Types>';
const pack = f => { const z = new JSZip(); for (const k in f) z.file(k, f[k]); return z.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }); };
// grid: hàng gồm [giá trị, kiểu]; giá trị bắt đầu bằng = là [công thức, kết quả]
function mkXlsx(grid, name = 'Sheet1', widths = []) {
  const M = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', cell = ([v, s, res], r, c) => { const a = `r="${X.enc(r, c)}" s="${s || 0}"`; return typeof v === 'number' ? `<c ${a}><v>${v}</v></c>` : v[0] === '=' ? `<c ${a}${typeof res === 'string' ? ' t="str"' : ''}><f>${esc(v.slice(1))}</f><v>${res}</v></c>` : `<c ${a} t="inlineStr"><is><t>${esc(v)}</t></is></c>`; };
  const f = (x = '') => `<font>${x}<sz val="11"/><color rgb="FF000000"/><name val="Arial"/></font>`;
  return pack({
    '[Content_Types].xml': types([['xl/workbook.xml', 'spreadsheetml.sheet.main'], ['xl/worksheets/sheet1.xml', 'spreadsheetml.worksheet'], ['xl/styles.xml', 'spreadsheetml.styles']]), '_rels/.rels': rels([['officeDocument', 'xl/workbook.xml']]), 'xl/_rels/workbook.xml.rels': rels([['worksheet', 'worksheets/sheet1.xml'], ['styles', 'styles.xml']]),
    'xl/workbook.xml': H + `<workbook ${M} xmlns:r="${RT}"><sheets><sheet name="${esc(name)}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/worksheets/sheet1.xml': H + `<worksheet ${M}>${widths.length ? '<cols>' + widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('') + '</cols>' : ''}<sheetData>${grid.map((r, i) => `<row r="${i + 1}">${r.map((c, j) => cell(c, i, j)).join('')}</row>`).join('')}</sheetData></worksheet>`,
    'xl/styles.xml': H + `<styleSheet ${M}><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts><fonts count="2">${f()}${f('<b/>')}</fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD7CEBD"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEFEBE5"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6">${[[0, 0, 0], [0, 1, 2], [3, 0, 0], [164, 0, 0], [3, 1, 3], [0, 1, 3]].map(([n, a, b]) => `<xf numFmtId="${n}" fontId="${a}" fillId="${b}" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>`).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`
  });
}
function mkDocx(ps) {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', st = (id, n, sz) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${n}"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr><w:rPr><w:b/><w:sz w:val="${sz}"/></w:rPr></w:style>`;
  return pack({
    '[Content_Types].xml': types([['word/document.xml', 'wordprocessingml.document.main'], ['word/styles.xml', 'wordprocessingml.styles']]), '_rels/.rels': rels([['officeDocument', 'word/document.xml']]), 'word/_rels/document.xml.rels': rels([['styles', 'styles.xml']]),
    'word/styles.xml': H + `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${st('Heading1', 'heading 1', 40)}${st('Heading2', 'heading 2', 28)}</w:styles>`,
    'word/document.xml': H + `<w:document ${W}><w:body>${ps.map(([t, s]) => `<w:p>${s ? `<w:pPr><w:pStyle w:val="${s}"/></w:pPr>` : ''}${t ? `<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r>` : ''}</w:p>`).join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`
  });
}
async function samples() {
  const d = [['VT-001', 'Mũi khoan 10 mm', 120, 80], ['VT-002', 'Bu lông nở M12', 45, 100], ['VT-003', 'Keo cấy thép 500 ml', 210, 150], ['VT-004', 'Đĩa cắt 125 mm', 60, 90], ['VT-005', 'Pin 22 V', 38, 25]], g = [['Mã hàng', 'Tên hàng', 'Tồn kho', 'Mức tối thiểu', 'Cần đặt thêm', 'Trạng thái'].map(v => [v, 1])];
  d.forEach(([a, b, c, m], i) => { const r = i + 2; g.push([[a], [b], [c, 2], [m, 2], [`=MAX(0,D${r}-C${r})`, 2, Math.max(0, m - c)], [`=IF(C${r}<D${r},"Đặt hàng","Đủ")`, 0, c < m ? 'Đặt hàng' : 'Đủ']]); });
  g.push([['Tổng', 5], ['', 5], ['=SUM(C2:C6)', 4, 473], ['=SUM(D2:D6)', 4, 445], ['=SUM(E2:E6)', 4, 85], ['', 5]]);
  await add([new File([await mkDocx([['Văn bản mẫu', 'Heading1'], ['Đây là file mẫu. Bấm vào bất kỳ dòng nào để sửa, rồi bấm Tải về để lấy file .docx.', ''], ['Sửa được gì', 'Heading2'], ['Gõ thêm, xóa, xuống dòng, dán chữ, in đậm, in nghiêng và gạch chân. Định dạng gốc của file được giữ nguyên.', ''], ['Lưu ở đâu', 'Heading2'], ['File chỉ nằm trong trình duyệt này, chỉ gửi phần cần thiết cho Claude khi bạn hỏi. Đổi máy hoặc xóa dữ liệu trình duyệt thì file sẽ mất, nên hãy tải về bản cần giữ.', '']])], 'Mẫu văn bản.docx'), new File([await mkXlsx(g, 'Tồn kho', [12, 26, 12, 16, 16, 14])], 'Mẫu tồn kho.xlsx')]);
}
const ready = (async () => {
  try { recs = (await tx('readonly', s => s.getAll()) || []).sort((a, b) => b.at - a.at); } catch { }
  let last; try { last = localStorage.getItem('last'); } catch { }
  let first = true; try { first = !localStorage.getItem('seen'); localStorage.setItem('seen', 1); } catch { }
  const r = recs.find(k => k.id === last) || recs[0]; if (r) await openRec(r); else if (first && !PWA) await samples(); else empty();
  const hot = window.claude?.hot; hot?.snapshot?.(() => ({ q: $('q').value })); hot?.ready?.(async d => { if (d?.q && !$('q').value) { $('q').value = d.q; await find(); if (kind === 'sheet') drawSheet(); } });
})();
window.__app = { add, note, ready, get D() { return D; }, get kind() { return kind; }, get cur() { return cur; }, get si() { return si; }, get sel() { return sel; }, get editing() { return editing; }, get busy() { return busy; }, marks, flushSave, bytes, lib, touch, commit, undo, drawWord, drawText, write: (i, l) => write(l, i), idle: async () => { await wq; await busy; }, redraw(i, a) { if (kind !== 'sheet') return; if (i !== si) { si = i; sel = { r: 0, c: 0, r2: 0, c2: 0 }; } drawSheet(true); if (a) { const p = X.dec(a); go(p.r, p.c); } } };
const ais = document.createElement('script'); ais.src = 'ai.js'; document.body.append(ais);
}
