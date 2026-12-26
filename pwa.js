// Phần riêng của bản cài lên máy: nhận file hệ điều hành mở, nhận file chia sẻ (Android), chạy không cần mạng, khóa API cho khung Claude.
window.PWA = true; window.LIB_BASE = new URL('lib/', location.href).href;
{
const el = (t, p = {}, ...k) => { const e = Object.assign(document.createElement(t), p); e.append(...k); return e; };
const ua = navigator.userAgent, OS = /android/i.test(ua) ? 'android' : /iphone|ipad/i.test(ua) || /mac/i.test(ua) && navigator.maxTouchPoints > 1 ? 'ios' : /mac/i.test(ua) ? 'mac' : /windows/i.test(ua) ? 'win' : 'other';
const installed = () => matchMedia('(display-mode: standalone)').matches;
let prompt = null; addEventListener('beforeinstallprompt', e => { e.preventDefault(); prompt = e; document.dispatchEvent(new Event('canins')); });
if ('serviceWorker' in navigator) {
  // có bản mới: tự tải lại nếu chưa mở file nào, còn đang mở file thì chờ lần sau
  if (navigator.serviceWorker.controller) navigator.serviceWorker.addEventListener('controllerchange', () => { if (!window.__app?.cur && !document.querySelector('#pastebox')) location.reload(); }, { once: true });
  navigator.serviceWorker.register('sw.js').catch(console.error);
}

// ---------- file do hệ điều hành đưa tới ----------
const app = () => new Promise(ok => { const t = () => window.__app ? window.__app.ready.then(() => ok(window.__app)) : setTimeout(t, 30); t(); });
if ('launchQueue' in window) launchQueue.setConsumer(async p => { const l = [...(p.files || [])].filter(f => f.kind === 'file'); if (l.length) (await app()).add(l); });
if (new URLSearchParams(location.search).has('shared')) (async () => {
  history.replaceState(null, '', location.pathname); const c = await caches.open('shared'), l = [];
  for (const k of await c.keys()) { const r = await c.match(k); l.push(new File([await r.blob()], decodeURIComponent(r.headers.get('X-Name')))); await c.delete(k); }
  if (l.length) (await app()).add(l);
})();

// ---------- hướng dẫn đặt mặc định ----------
const STEPS = {
  win: ['Bấm "Cài đặt" bên dưới, hoặc biểu tượng cài đặt trên thanh địa chỉ của Chrome/Edge.', 'Trong File Explorer, bấm chuột phải vào một file .xlsx, chọn Open with, rồi Choose another app.', 'Chọn "Trình đọc tài liệu", rồi bấm Always.', 'Làm lại với .docx, .pptx, .pdf và các loại khác bạn muốn.', 'Lần đầu mở file, trình duyệt hỏi có cho ứng dụng mở loại file này không: chọn cho phép và ghi nhớ.'],
  mac: ['Bấm "Cài đặt" bên dưới, hoặc biểu tượng cài đặt trên thanh địa chỉ của Chrome/Edge.', 'Trong Finder, chọn một file .xlsx rồi nhấn Command + I (Get Info).', 'Ở mục Open with, chọn "Trình đọc tài liệu", rồi bấm Change All.', 'Làm lại với .docx, .pptx, .pdf và các loại khác bạn muốn.', 'Lần đầu mở file, trình duyệt hỏi có cho ứng dụng mở loại file này không: chọn cho phép và ghi nhớ.'],
  android: ['Mở trang này bằng Chrome, bấm "Cài đặt" bên dưới, hoặc menu ⋮ rồi Thêm vào màn hình chính.', 'Trong ứng dụng Files, Gmail, Zalo…, chọn file rồi bấm Chia sẻ.', 'Chọn "Trình đọc tài liệu". Android chưa cho ứng dụng web làm mặc định khi chạm trực tiếp vào file.'],
  ios: ['Mở trang này bằng Safari, bấm Chia sẻ, chọn Thêm vào MH chính. Từ đó chạm biểu tượng là vào thẳng, rồi bấm Mở file.', 'Muốn mở từ chính file: tạo phím tắt theo hướng dẫn bên dưới, chỉ làm một lần.'],
  other: ['Mở trang này bằng Chrome hoặc Edge trên máy tính rồi cài đặt.', 'Bấm chuột phải vào file, chọn mở bằng ứng dụng khác, chọn "Trình đọc tài liệu" và đặt làm mặc định.'],
};
// ---------- iPad, iPhone: nhận file qua phím tắt (Shortcuts) và bộ nhớ tạm, không qua máy chủ ----------
function shortcut() {
  const url = location.origin + location.pathname + '?nhan', b = el('button', { textContent: 'Chép địa chỉ' }); b.onclick = async () => { try { await navigator.clipboard.writeText(url); b.textContent = 'Đã chép'; } catch { b.textContent = 'Chưa chép được'; } };
  const L = ['Mở ứng dụng Phím tắt (Shortcuts), bấm +, đổi tên thành "Mở bằng Trình đọc".', 'Bấm nút thông tin (i), bật Hiện trong trang chia sẻ (Show in Share Sheet).', 'Thêm khối Mã hóa Base64 (Base64 Encode), đầu vào là Đầu vào phím tắt (Shortcut Input).', 'Thêm khối Sao chép vào bảng nhớ tạm (Copy to Clipboard).', 'Thêm khối Mở URL (Open URLs), dán địa chỉ dưới đây.'];
  return el('div', {}, el('h3', { textContent: 'Tạo phím tắt' }), el('ol', {}, ...L.map(t => el('li', { textContent: t }))), el('p', { className: 'mono', textContent: url }), b, el('p', { textContent: 'Dùng: chạm giữ file, Chia sẻ, "Mở bằng Trình đọc", rồi bấm Nhận file và chọn Dán.' }));
}
// phím tắt chỉ gửi nội dung file: nhận ra loại file từ chính nội dung đó
async function guess(u) {
  const h = [...u.slice(0, 4)].map(b => b.toString(16).padStart(2, '0')).join('');
  if (h === '504b0304') { const z = await JSZip.loadAsync(u), has = p => !!z.file(p); if (has('xl/workbook.bin')) return 'xlsb'; if (has('xl/workbook.xml')) return has('xl/vbaProject.bin') ? 'xlsm' : 'xlsx'; if (has('word/document.xml')) return 'docx'; if (has('ppt/presentation.xml')) return has('ppt/vbaProject.bin') ? 'pptm' : 'pptx'; const m = has('mimetype') ? await z.file('mimetype').async('string') : ''; return /spreadsheet/.test(m) ? 'ods' : /presentation/.test(m) ? 'odp' : null; }
  if (h === '25504446') return 'pdf';
  if (h === 'd0cf11e0') { const p = XLSX.CFB.read(u, { type: 'array' }).FullPaths.join('\n'); return /EncryptedPackage/.test(p) ? 'xlsx' : /\/(Workbook|Book)$/m.test(p) ? 'xls' : /PowerPoint Document/.test(p) ? 'ppt' : /WordDocument/.test(p) ? 'doc' : null; }
  let t; try { t = new TextDecoder(h.startsWith('fffe') ? 'utf-16le' : 'utf-8', { fatal: true }).decode(u); } catch { return null; } if (/[\x00-\x08\x0e-\x1f]/.test(t)) return null;
  const l = t.replace(/"[^"]*"/g, '').split(/\r?\n/).filter(Boolean).slice(0, 5); return l.length > 1 && [',', ';', '\t'].some(d => { const n = l[0].split(d).length; return n > 1 && l.every(x => x.split(d).length === n); }) ? 'csv' : 'txt';
}
async function take(t) {
  const m = /^\s*TDTL1\|([^|]*)\|([^|]*)\|([A-Za-z0-9+/=\s]+)$/.exec(t || ''), none = 'Bộ nhớ tạm không có file từ phím tắt. Hãy chia sẻ lại file bằng "Mở bằng Trình đọc".', raw = !m && /^[A-Za-z0-9+/=\s]{8,}$/.test(t || ''); if (!m && !raw) throw Error(none);
  let bin; try { bin = atob((m ? m[3] : t).replace(/\s/g, '')); } catch { throw Error(raw && t.length < 200 ? none : 'File bị thiếu dữ liệu khi chuyển sang. File có thể quá lớn, hãy bấm Mở file để chọn trực tiếp.'); }
  const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
  if (raw) { const e = await guess(u).catch(() => null); if (!e) throw Error(t.length < 200 ? none : 'Không nhận ra loại file này. Hãy lưu vào Tệp rồi bấm Mở file.'); const n = new Date(), p = x => String(x).padStart(2, '0'); return new File([u], `Tài liệu ${p(n.getDate())}-${p(n.getMonth() + 1)} ${p(n.getHours())}${p(n.getMinutes())}.${e}`); }
  const ext = m[2].trim().replace(/^\./, ''), name = m[1].trim() || 'Tài liệu'; return new File([u], ext && !name.toLowerCase().endsWith('.' + ext.toLowerCase()) ? name + '.' + ext : name);
}
async function receive() {
  const a = await app(), d = el('dialog', { className: 'dlg' }), b = el('button', { className: 'go', textContent: 'Nhận file' }), p = el('p', { textContent: 'Bấm Nhận file, rồi chọn Dán khi máy hỏi.' }), t = el('textarea', { placeholder: 'Hoặc chạm giữ vào đây và chọn Dán', id: 'pastebox' });
  const got = async s => { try { const f = await take(s); d.close(); history.replaceState(null, '', location.pathname); navigator.clipboard?.writeText(' ').catch(() => { }); a.add([f]); } catch (e) { p.textContent = e.message; t.value = ''; } };
  b.onclick = async () => { let s; try { s = await navigator.clipboard.readText(); } catch { p.textContent = 'Máy chưa cho đọc bộ nhớ tạm. Hãy chạm giữ vào ô bên dưới và chọn Dán.'; return t.focus(); } got(s); };
  t.addEventListener('paste', e => { e.preventDefault(); got(e.clipboardData.getData('text/plain')); });
  d.append(el('h2', { textContent: 'Mở file được chia sẻ' }), p, t, el('div', { className: 'row' }, b, el('button', { textContent: 'Đóng', onclick: () => d.close() }))); d.onclose = () => d.remove(); document.body.append(d); d.showModal();
}
if (new URLSearchParams(location.search).has('nhan')) receive();
function help() {
  const d = el('dialog', { className: 'dlg' }), ol = el('ol', {}, ...STEPS[OS].map(t => el('li', { textContent: t }))), ins = el('button', { className: 'go', textContent: 'Cài đặt' }), x = el('button', { textContent: 'Đóng', onclick: () => d.close() });
  const upd = () => ins.hidden = !prompt; upd(); document.addEventListener('canins', upd); ins.onclick = async () => { const p = prompt; prompt = null; upd(); await p.prompt(); };
  d.append(el('h2', { textContent: OS === 'ios' ? 'Dùng trên iPad, iPhone' : 'Đặt làm ứng dụng mặc định' }), installed() ? el('p', { textContent: 'Ứng dụng đã được cài. Bỏ qua bước 1.' }) : '', ol, OS === 'ios' ? shortcut() : '', el('div', { className: 'row' }, ins, x)); d.onclose = () => d.remove(); document.body.append(d); d.showModal();
}
addEventListener('DOMContentLoaded', async () => {
  const b = el('button', { textContent: OS === 'ios' ? 'Mở file từ iPad, iPhone' : 'Đặt làm mặc định', onclick: help }); document.getElementById('menu').append(b);
  await app(); let seen = 1; try { seen = localStorage.getItem('help'); localStorage.setItem('help', 1); } catch { } if (!seen && !new URLSearchParams(location.search).has('nhan')) help();
});

// iPad, iPhone: lưu qua bảng Chia sẻ (Lưu vào Tệp), vì tải về trong ứng dụng trên màn hình chính không ổn định
if (OS === 'ios' && navigator.canShare) window.SHARE_SAVE = async (name, blob) => { const f = new File([blob], name, { type: blob.type || 'application/octet-stream' }); if (!navigator.canShare({ files: [f] })) return null; try { await navigator.share({ files: [f] }); return true; } catch (e) { if (e.name === 'AbortError') return false; return null; } };

// ---------- Claude bằng khóa API riêng của người dùng, chỉ lưu trên máy này ----------
const get = () => { try { return localStorage.getItem('claude_key'); } catch { return null; } };
async function call(body, signal) {
  let r; try { r = await fetch('https://api.anthropic.com/v1/messages', { method: 'POST', signal, headers: { 'content-type': 'application/json', 'x-api-key': get(), 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' }, body: JSON.stringify(body) }); } catch (e) { throw signal?.aborted ? { code: 'cancelled' } : { code: 'upstream_error' }; }
  const j = await r.json().catch(() => ({})); if (r.ok) return j;
  if (r.status === 401) { try { localStorage.removeItem('claude_key'); } catch { } throw { code: 'key', detail: 'Khóa API không đúng hoặc đã bị thu hồi. Hãy gửi lại câu hỏi để nhập khóa khác.' }; }
  if (r.status === 429) throw { code: 'rate_limited' }; throw { code: 'api', detail: 'Claude API báo lỗi: ' + (j.error?.message || r.status) };
}
async function sample(turns, o = {}) {
  const messages = turns.map((t, i) => ({ role: t.role, content: i ? t.content : [{ type: 'text', text: t.content, cache_control: { type: 'ephemeral' } }] })), tools = (o.tools || []).map(t => ({ name: t.name, description: t.description, input_schema: t.inputSchema || { type: 'object' } })); let text = '';
  for (let n = 0; n < 12; n++) {
    const last = n === 11, r = await call({ model: 'claude-sonnet-5-6', max_tokens: 8000, messages, tools, ...(last ? { tool_choice: { type: 'none' } } : {}) }, o.signal);
    const say = r.content.filter(c => c.type === 'text').map(c => c.text).join(''); if (say) { text += (text ? '\n\n' : '') + say; o.onText?.({ text, delta: say }); }
    const use = r.content.filter(c => c.type === 'tool_use'); if (r.stop_reason !== 'tool_use' || !use.length) { if (r.stop_reason === 'refusal') throw { code: 'refused' }; if (!text) throw { code: 'empty_completion' }; return { text, truncated: r.stop_reason === 'max_tokens' }; }
    messages.push({ role: 'assistant', content: r.content });
    messages.push({ role: 'user', content: await Promise.all(use.map(async u => { try { const v = await o.tools.find(t => t.name === u.name).execute(u.input, { signal: o.signal }); return { type: 'tool_result', tool_use_id: u.id, content: typeof v === 'string' ? v || '(trống)' : JSON.stringify(v ?? null) }; } catch (e) { return { type: 'tool_result', tool_use_id: u.id, is_error: true, content: 'Error: ' + (e?.message || e) }; } })) });
  }
  return { text, truncated: true };
}
window.CLAUDE_KEY = {
  get sample() { return get() ? sample : null; },
  ask() {
    const log = document.getElementById('ailog'); log.querySelector('.key')?.remove();
    const i = el('input', { type: 'password', placeholder: 'sk-ant-…', autocomplete: 'off', id: 'apikey' }), b = el('button', { textContent: 'Lưu khóa', className: 'go' }), m = el('p', { textContent: '' });
    b.onclick = () => { const v = i.value.trim(); if (!/^sk-ant-/.test(v)) { m.textContent = 'Khóa phải bắt đầu bằng sk-ant-.'; return; } try { localStorage.setItem('claude_key', v); } catch { m.textContent = 'Trình duyệt không cho lưu khóa.'; return; } d.replaceChildren(el('p', { textContent: 'Đã lưu khóa. Bạn gửi lại câu hỏi nhé.' })); };
    const d = el('div', { className: 'key' }, el('p', { textContent: 'Bản cài riêng cần khóa Claude API của bạn (tính phí theo lượng dùng, không nằm trong gói Claude). Khóa chỉ lưu trong trình duyệt này và chỉ gửi tới api.anthropic.com. Không nhập khóa trên máy dùng chung.' }), el('a', { href: 'https://platform.claude.com/settings/keys', target: '_blank', rel: 'noopener', textContent: 'Tạo khóa tại Claude Console' }), i, b, m); log.append(d); d.scrollIntoView();
  },
};
}
