// Đổi số phiên bản trong sw.js theo nội dung file, để máy đã cài nhận bản mới. Chạy: node tools/bump.mjs
import { createHash } from 'node:crypto'; import { readdirSync, readFileSync, writeFileSync, statSync } from 'node:fs'; import { join } from 'node:path';
const root = new URL('..', import.meta.url).pathname, h = createHash('sha1');
const walk = d => { for (const f of readdirSync(d).sort()) { if (f[0] === '.' || f === 'tools' || f === 'sw.js') continue; const p = join(d, f); statSync(p).isDirectory() ? walk(p) : h.update(readFileSync(p)); } };
walk(root); const v = h.digest('hex').slice(0, 10), p = join(root, 'sw.js'), s = readFileSync(p, 'utf8'), t = s.replace(/tdtl-[\w]+/, 'tdtl-' + v);
if (t !== s) writeFileSync(p, t); console.log('tdtl-' + v);
