// Kiểm thử sửa và lưu Excel/Word, và mở PowerPoint khi mất mạng. Chạy: node tools/test/chay.mjs
// Cần: Playwright + Chromium, LibreOffice, Python (openpyxl, python-docx, python-pptx, Pillow, lxml).
import { createRequire } from 'node:module'; import { createServer } from 'node:http'; import { spawnSync, execSync } from 'node:child_process';
import { readFileSync, mkdtempSync, writeFileSync, readdirSync } from 'node:fs'; import { join, extname } from 'node:path'; import { tmpdir } from 'node:os'; import { fileURLToPath } from 'node:url';
let pw; try { pw = createRequire(import.meta.url)('playwright'); } catch { pw = createRequire(join(execSync('npm root -g').toString().trim(), 'x.js'))('playwright'); }
const here = fileURLToPath(new URL('.', import.meta.url)), root = fileURLToPath(new URL('../..', import.meta.url)), dir = mkdtempSync(join(tmpdir(), 'tdtl-'));
let fail = 0; const ok = (c, t, x = '') => { console.log((c ? 'ĐẠT   ' : 'HỎNG  ') + t + (c ? '' : '  ' + x)); if (!c) fail++; };
const py = (f, ...a) => { const r = spawnSync('python3', [join(here, f), ...a], { stdio: 'inherit' }); if (r.status) fail++; return !r.status; };
if (!py('mau.py', dir)) process.exit(1);

const MIME = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm', '.webmanifest': 'application/manifest+json', '.png': 'image/png' };
const csp = JSON.parse(readFileSync(join(root, 'vercel.json'))).headers[0].headers;
const srv = createServer((q, r) => { let p = decodeURIComponent(new URL(q.url, 'http://x').pathname); if (p === '/') p = '/index.html'; try { const b = readFileSync(join(root, p)); r.setHeader('Content-Type', MIME[extname(p)] || 'application/octet-stream'); for (const h of csp) r.setHeader(h.key, h.value); r.end(b); } catch { r.statusCode = 404; r.end(); } });
await new Promise(k => srv.listen(0, k)); const url = `http://localhost:${srv.address().port}/`;
const b = await pw.chromium.launch(), errs = [];
const start = async () => { const c = await b.newContext({ viewport: { width: 1300, height: 900 }, acceptDownloads: true }), p = await c.newPage(); p.setDefaultTimeout(15000); p.on('pageerror', e => errs.push(e.message)); p.on('console', m => m.type() === 'error' && errs.push(m.text())); await p.goto(url); await p.evaluate(() => window.__app.ready); await p.waitForTimeout(500); if (await p.locator('dialog[open]').count()) await p.keyboard.press('Escape'); return [c, p]; };
const open = async (p, f, kind) => { await p.setInputFiles('#file', f); await p.waitForFunction(k => window.__app.kind === k && window.__app.D, kind); await p.waitForSelector(kind === 'sheet' ? '#grid td' : kind === 'word' ? '#doc p' : '#deck'); await p.waitForTimeout(300); };
const bar = async p => { if (!await p.locator('#save').isVisible()) await p.mouse.click(1200, 850); };
const save = async (p, to) => { await bar(p); const [d] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); await d.saveAs(to); };
const put = async (p, a, v) => { await p.locator(`td[data-a="${a}"]`).click(); await p.keyboard.type(v); await p.keyboard.press('Enter'); await p.evaluate(() => window.__app.idle()); };
const val = (p, a) => p.evaluate(a => { const c = window.__app.D.sheets[window.__app.si].ws[a]; return c ? { t: c.t, v: c.v, f: c.f, w: c.w } : null; }, a);

async function excel(name) {
  const [c, p] = await start(); await open(p, join(dir, name + '.xlsx'), 'sheet');
  await put(p, 'B3', '99'); await put(p, 'J8', '00123'); await put(p, 'J9', '25/12/2026'); await put(p, 'J10', 'Tiếng Việt & <thẻ> "nháy"');
  await put(p, 'J11', '=SUMPRODUCT(Ton[SL],Ton[Giá])/2'); await put(p, 'J12', '12,5%'); await put(p, 'D5', '777'); await put(p, 'B30', '-1234.5');
  await p.locator('td[data-a="J5"]').click(); await p.keyboard.press('Delete'); await p.evaluate(() => window.__app.idle());
  await put(p, 'B6', '5000'); await p.keyboard.press('Control+z'); await p.evaluate(() => window.__app.idle());
  ok((await val(p, 'B6'))?.v === 18, name + ': hoàn tác trả lại giá trị cũ', JSON.stringify(await val(p, 'B6')));
  await p.locator('td[data-a="H8"]').click(); await p.keyboard.press('Control+b');
  ok((await p.evaluate(() => window.__app.D.stale.size + window.__app.D.untrusted.size)) === 0, name + ': mọi công thức đều tính lại được');
  await put(p, 'A1', 'x'); ok((await val(p, 'A1')).v === 'Mã', name + ': chặn sửa tiêu đề Table');
  writeFileSync(join(dir, name + '.json'), JSON.stringify(await p.evaluate(() => window.__app.D.sheets.map(S => Object.fromEntries(Object.entries(S.ws).filter(([k, c]) => k[0] !== '!' && c.f).map(([k, c]) => [k, c.v]))))));
  await save(p, join(dir, name + '-sau.xlsx'));
  await open(p, join(dir, name + '-sau.xlsx'), 'sheet'); ok((await val(p, 'B3')).v === 99 && (await val(p, 'J8')).v === '00123', name + ': mở lại bản đã lưu'); await c.close();
}
async function word() {
  const [c, p] = await start(); await open(p, join(dir, 'vanban.docx'), 'word');
  const end = async t => { const e = p.locator('#doc p[data-p]', { hasText: t }).last(); await e.click(); await p.evaluate(i => { const e = document.querySelector(`#doc p[data-p="${i}"]`), r = document.createRange(); r.selectNodeContents(e); r.collapse(false); getSelection().removeAllRanges(); getSelection().addRange(r); }, await e.getAttribute('data-p')); };
  const settle = () => p.evaluate(() => window.__app.idle());
  await end('Mở đầu'); await p.keyboard.type(' thêm chữ Việt'); await end('Ô 4'); await p.keyboard.type(' sửa');
  await end('Đoạn sẽ bị'); for (let i = 0; i < 4; i++) await p.keyboard.press('ArrowLeft'); await p.keyboard.press('Enter'); await settle();
  await end('Mục hai'); await p.keyboard.press('Enter'); await settle(); await p.keyboard.type('Mục ba'); await settle();
  await p.evaluate(() => { const e = [...document.querySelectorAll('#doc p[data-p]')].find(e => e.textContent === 'Mục một'), r = document.createRange(); r.selectNodeContents(e); getSelection().removeAllRanges(); getSelection().addRange(r); }); await p.keyboard.press('Control+b'); await settle();
  await end('Biên bản họp'); await p.keyboard.type(' XÓA'); await settle(); await p.keyboard.press('Control+z'); await settle();
  await save(p, join(dir, 'vanban-sau.docx')); await open(p, join(dir, 'vanban-sau.docx'), 'word'); ok((await p.locator('#doc').innerText()).includes('thêm chữ Việt'), 'Word: mở lại bản đã lưu'); await c.close();
}
async function offline() {
  const base = 'lib/@extend-ai/react-pptx@0.7.0/dist/', need = ['slides.wasm', ...readdirSync(join(root, base)).filter(f => /\.(js|css)$/.test(f)).map(f => base + f)];
  const [c, p] = await start(); await p.evaluate(() => navigator.serviceWorker.ready); await p.waitForFunction(() => navigator.serviceWorker.controller);
  const miss = await p.evaluate(async l => { const o = []; for (const u of l) if (!await caches.match(u)) o.push(u); return o; }, need); ok(!miss.length, 'Mất mạng: bộ đọc slide đã tải sẵn', miss.join());
  await c.setOffline(true); await p.reload(); await p.evaluate(() => window.__app.ready);
  await open(p, join(dir, 'slide.pptx'), 'slide'); await p.waitForFunction(() => document.body.innerText.includes('Slide khi mất mạng')); ok(true, 'Mất mạng: mở được PowerPoint dù chưa từng mở slide');
  const bad = await p.evaluate(async l => { const o = []; for (const u of l) try { if (!(await fetch(u)).ok) o.push(u); } catch { o.push(u); } return o; }, need); ok(!bad.length, 'Mất mạng: đủ phông chữ của slide', bad.join());
  await open(p, join(dir, 'libre.xlsx'), 'sheet'); await put(p, 'B3', '7'); ok((await val(p, 'D3')).v === 7 * 1750, 'Mất mạng: Excel vẫn sửa và tính'); await c.close();
}
const jobs = { phuctap: () => excel('phuctap'), libre: () => excel('libre'), word, offline };
await Promise.all(Object.entries(jobs).map(([n, f]) => f().catch(e => ok(false, n, e.message.slice(0, 400)))));
await b.close(); srv.close(); ok(!errs.length, 'Không có lỗi trong trình duyệt', [...new Set(errs)].join(' | '));
py('doi-chieu.py', dir); console.log(fail ? `\nCÒN LỖI (${fail}). File ở ${dir}` : '\nTẤT CẢ ĐẠT'); process.exit(fail ? 1 : 0);
