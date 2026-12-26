// Bộ tính công thức tương thích Excel 365: @libraz/formulon (Apache-2.0), chạy bằng WebAssembly (formulas.wasm).
const CALC_CDN = (window.LIB_BASE || 'https://cdn.jsdelivr.net/npm/') + '@libraz/formulon@0.19.0/dist/formulon.js', CALC_LIMIT = 800000;
let calcLib = null;
const loadCalc = () => calcLib ||= (async () => {
  const [m, r] = await Promise.all([import(CALC_CDN), fetch('formulas.wasm')]); if (!r.ok) throw Error('wasm ' + r.status);
  return m.createFormulon({ wasm: await WebAssembly.compile(await r.arrayBuffer()), print() { }, printErr() { } });
})().catch(e => { calcLib = null; throw e; });

// bỏ tiền tố nội bộ của file để công thức đọc giống trong Excel
const cleanF = f => f.replace(/_xlfn\.|_xlws\.|_xlpm\.|_xludf\.|_xleta\./g, '').replace(/\bANCHORARRAY\(([^()]+)\)/g, '$1#').replace(/\bSINGLE\(([^()]+)\)/g, '@$1');
// máy dùng vùng Việt Nam gõ dấu ; giữa các tham số: đổi sang dấu , (trừ trong chuỗi và hằng mảng {})
function commas(f) { let q = '', d = 0, o = ''; for (const c of f) { if (q) { if (c === q) q = ''; } else if (c === '"' || c === "'") q = c; else if (c === '{') d++; else if (c === '}') d--; o += c === ';' && !q && !d ? ',' : c; } return o; }

// Bộ tính (bản 0.19-0.21) trả sai khi SUMPRODUCT nhận thẳng cột của Table, ví dụ SUMPRODUCT(Ton[SL];Ton[Giá]).
// Bọc cột đó trong INDEX(...,0,0) thì đúng; khi hiển thị và lưu thì gỡ ra lại.
const TREF = /(?<![\p{L}\d_.\]'])([\p{L}_\\][\p{L}\d_.]*\[(?:[^\[\]]|\[[^\]]*\])*\])(?!!)/gu, TWRAP = /\bINDEX\(([\p{L}_\\][\p{L}\d_.]*\[(?:[^\[\]]|\[[^\]]*\])*\]),0,0\)/gu;
const code = (f, g) => f.split(/("(?:[^"]|"")*")/).map((p, i) => i % 2 ? p : g(p)).join('');
const toEng = f => /SUMPRODUCT\(/i.test(f) && f.includes('[') ? code(code(f, p => p.replace(TWRAP, '$1')), p => p.replace(TREF, 'INDEX($1,0,0)')) : f;
const fromEng = f => /SUMPRODUCT\(/i.test(f) ? code(f, p => p.replace(TWRAP, '$1')) : f;

Object.assign(SheetDoc.prototype, {
  key: (si, a) => si + '!' + a,
  hasFormulas() { return this.sheets.some(S => { for (const k in S.ws) if (S.ws[k]?.f) return true; return false; }); },
  // sau khi mở file: làm sạch công thức, ghi nhớ các ô nằm trong kết quả mảng
  prepare() {
    this.kids = new Map(); this.spills = new Map(); this.fDirty = new Set(); this.now = new Set();
    this.sheets.forEach((S, si) => {
      for (const a in S.ws) {
        const c = S.ws[a]; if (a[0] === '!' || !c) continue; if (c.f) c.f = cleanF(c.f);
        if (c.F && c.f && c.F.includes(':')) { const g = XLSX.utils.decode_range(c.F), l = []; for (let r = g.s.r; r <= g.e.r; r++) for (let k = g.s.c; k <= g.e.c; k++) { const b = X.enc(r, k); if (b !== a) { l.push(b); this.kids.set(this.key(si, b), a); } } this.spills.set(this.key(si, a), l); }
      }
    });
  },
  // nạp bộ tính; so kết quả với số Excel đã lưu trong file để biết công thức nào tin được
  engine() { return this.eng ||= this.boot().catch(e => { console.warn(e); this.eng = null; this.noCalc = true; return null; }); },
  async boot() {
    let n = 0; for (const S of this.sheets) n += Object.keys(S.ws).length; if (n > CALC_LIMIT) { this.noCalc = this.tooBig = true; return null; }
    const F = await loadCalc(), wb = F.Workbook.load(this.touched ? new Uint8Array(await (await this.save()).arrayBuffer()) : new Uint8Array(this.src));
    wb.setCalcMode(F.CalcMode.Manual);
    this.sheets.forEach((S, si) => { if (S.x) for (const a in S.ws) { const f = S.ws[a]?.f; if (f && !S.ws[a].F && toEng(f) !== f) try { wb.sheet(si).setFormula(a, '=' + toEng(f)); } catch { } } });
    wb.recalcFull(); this.F = F;
    // file do phần mềm khác xuất ra hay thiếu tiền tố _xlfn. của hàm mới, Excel báo #NAME?: nhập lại công thức cho đúng
    let fixed = 0; this.sheets.forEach((S, si) => { if (S.x) for (const [a, e] of S.x.cells) { const c = S.ws[a]; if (!c?.f || c.F || X.kid(e, 'v')?.textContent && c.w !== '#NAME?') continue; if (String(wb.sheet(si).getValue(a)) !== '#NAME?') continue; try { wb.sheet(si).setFormula(a, '=' + toEng(c.f)); if (String(wb.sheet(si).getValue(a)) !== '#NAME?') fixed++; this.fDirty.add(this.key(si, a)); } catch { } } });
    if (fixed) wb.recalcFull(); this.wbx = wb; this.noCalc = false;
    this.errs = {}; for (const k in F.ErrorCode ?? {}) this.errs[F.ErrorDisplayName[F.ErrorCode[k]]] = F.ErrorCode[k];
    this.total = 0; this.bad = 0; const vol = [];
    this.sheets.forEach((S, si) => { for (const a in S.ws) if (S.ws[a]?.f && /\b(TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY)\(/i.test(S.ws[a].f)) vol.push([si, a]); });
    for (const [si, a] of vol.slice(0, 400)) { this.now.add(this.key(si, a)); for (const d of wb.sheet(si).getDependents(a, 32)) this.now.add(this.key(d.sheet, X.enc(d.row, d.col))); }
    this.each((S, si, a, c, v) => {
      this.total++; const k = this.key(si, a), empty = !S.x?.cells.get(a) || !X.kid(S.x.cells.get(a), 'v')?.textContent && c.t !== 's';
      if (this.agree(c, v)) return;
      if (empty || this.now.has(k)) { if (this.unknown(v)) { delete c.v; c.t = 'z'; c.w = '#?'; this.stale.add(k); this.bad++; } else { this.take(c, v); this.flush(si, a); } } else { this.untrusted.add(k); this.bad++; }
    });
    return wb;
  },
  each(f) { this.sheets.forEach((S, si) => { if (!S.x && !this.xs?.[si]) return; const ws = this.wbx.sheet(si); for (const a in S.ws) { const c = S.ws[a]; if (c?.f) f(S, si, a, c, ws.getValue(a), ws); } }); },
  unknown(v) { return v instanceof this.F.ExcelError && /^#(NAME\?|BUSY!|CONNECT!|BLOCKED!|UNKNOWN!|EXTERNAL!|PYTHON!)/.test(String(v)); },
  agree(c, v) {
    if (Array.isArray(v)) v = v[0]?.[0]; if (v instanceof this.F.ExcelError) return c.t === 'e' && String(v) === c.w;
    if (typeof v === 'number' && c.t === 'n') return Math.abs(v - c.v) <= 1e-9 * Math.max(1, Math.abs(v), Math.abs(c.v));
    if (v === null) return c.v === undefined || c.v === '' || c.v === 0; return v === c.v;
  },
  take(c, v) {
    if (Array.isArray(v)) v = v[0]?.[0] ?? null;
    if (v instanceof this.F.ExcelError) { c.t = 'e'; c.v = c.w = String(v); } else if (typeof v === 'object' && v) { c.t = 's'; c.v = c.w = '[hình]'; } else { c.t = typeof v === 'boolean' ? 'b' : typeof v === 'string' ? 's' : 'n'; c.v = v ?? 0; this.show(c); }
  },
  // đưa một ô từ bộ nhớ sang bộ tính
  push1(si, a) {
    const c = this.sheets[si].ws[a], ws = this.wbx.sheet(si);
    if (!c) ws.setBlank(a); else if (c.f) ws.setFormula(a, '=' + toEng(c.f)); else if (c.t === 'n') ws.setNumber(a, c.v); else if (c.t === 'b') ws.setBool(a, !!c.v); else if (c.t === 'e' && this.errs[c.w] !== undefined) ws.setError(a, this.errs[c.w]); else ws.setText(a, String(c.v ?? ''));
  },
  // kiểm tra và chuẩn hóa công thức vừa gõ; ném lỗi nếu sai cú pháp
  parseF(si, a, f) {
    const ws = this.wbx.sheet(si); try { ws.setFormula(a, '=' + toEng(f)); } catch (e) { const g = commas(f); if (g === f) throw e; ws.setFormula(a, '=' + toEng(g)); }
    return fromEng(ws.getFormula(a).replace(/^=/, ''));
  },
  calc(list) {
    if (!this.wbx) { this.sheets.forEach((S, i) => { for (const k in S.ws) if (S.ws[k]?.f) this.stale.add(this.key(i, k)); }); this.dirtyCalc = true; return; }
    for (const { si, a } of list) { const k = this.key(si, a); this.untrusted.delete(k); this.stale.delete(k); try { this.push1(si, a); } catch (e) { console.warn(e); } if (this.sheets[si].ws[a]?.f) this.fDirty.add(k); else this.fDirty.delete(k); }
    this.wbx.recalc(); this.dirtyCalc = true;
    const live = new Set(), put = [], first = new Set(list.map(o => this.key(o.si, o.a)));
    this.each((S, si, a, c, v, ws) => {
      const k = this.key(si, a), sp = this.spills.has(k) || this.fDirty.has(k) || S.x.cells.get(a)?.hasAttribute('cm') ? ws.getSpill(a) : null;
      if (sp && !sp.blocked && this.spillEnd(sp, a)) { live.add(k); put.push([si, a, sp.range, k]); }
      if (this.untrusted.has(k)) { if (this.last?.get(k) !== String(v)) { if (this.last?.has(k)) this.stale.add(k); (this.last ||= new Map()).set(k, String(v)); } return; }
      if (!first.has(k) && this.agree(c, v)) return;
      if (this.unknown(v)) { delete c.v; c.t = 'z'; c.w = '#?'; this.stale.add(k); } else { this.take(c, v); this.stale.delete(k); }
      this.flush(si, a);
    });
    for (const [k, l] of [...this.spills]) if (!live.has(k)) { const si = +k.split('!')[0], c = this.sheets[si].ws[k.split('!')[1]]; if (c?.f && c.F && !this.isDyn(si, k.split('!')[1])) continue; this.dropKids(si, l); this.spills.delete(k); }
    for (const [si, a, g, k] of put) {
      const S = this.sheets[si], ws = this.wbx.sheet(si), l = [], r0 = g.firstRow ?? g.row, c0 = g.firstCol ?? g.col, r1 = g.lastRow ?? r0 + g.rows - 1, c1 = g.lastCol ?? c0 + g.cols - 1, z = S.ws[a].z;
      for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) { const b = X.enc(r, c); if (b !== a) l.push(b); }
      const old = this.spills.get(k) || [], keep = new Set(l); if (old.length !== l.length || old.some(b => !keep.has(b))) this.fDirty.add(k);
      this.dropKids(si, old.filter(b => !keep.has(b))); this.spills.set(k, l);
      for (const b of l) { const c = { z: S.ws[b]?.z ?? this.numFmt(this.styleIdx(si, b)) }; if (c.z === 'General') c.z = z; this.take(c, ws.getValue(b)); this.kids.set(this.key(si, b), a); const o = S.ws[b]; if (o && o.t === c.t && o.v === c.v) continue; S.ws[b] = c; this.flush(si, b); this.grow(S, b); }
    }
  },
  spillEnd(sp, a) { const p = X.dec(a), g = sp.range; return sp.anchor.row === p.r && sp.anchor.col === p.c && ((g.lastRow ?? 0) > g.firstRow || (g.lastCol ?? 0) > g.firstCol); },
  dropKids(si, l) { for (const b of l) { this.kids.delete(this.key(si, b)); delete this.sheets[si].ws[b]; this.flush(si, b); } },
  isDyn(si, a) { const e = this.sheets[si].x?.cells.get(a), f = X.kid(e, 'f'); return this.fDirty.has(this.key(si, a)) || e?.hasAttribute('cm') || f?.getAttribute('t') !== 'array'; },

  // khi lưu: lấy đúng dạng công thức mà Excel cần (tiền tố hàm mới, vùng tràn) từ bộ tính
  async fileFormulas() {
    if (!this.wbx || !this.fDirty.size) return;
    const z = await JSZip.loadAsync(this.wbx.save()), get = async p => X.parse(await z.file(p).async('string')), wb = await get('xl/workbook.xml'), rel = {}, docs = {};
    for (const r of X.all(await get('xl/_rels/workbook.xml.rels'), 'Relationship')) rel[r.getAttribute('Id')] = r.getAttribute('Target');
    const paths = X.all(wb, 'sheet').map(s => { const t = rel[[...s.attributes].find(a => a.localName === 'id' && a.prefix).value]; return t[0] === '/' ? t.slice(1) : 'xl/' + t; });
    for (const k of this.fDirty) {
      const i = k.indexOf('!'), si = +k.slice(0, i), a = k.slice(i + 1), e = this.sheets[si].x?.cells.get(a), f = X.kid(e, 'f'); if (!f) continue;
      docs[si] ||= new Map(X.all(await get(paths[si]), 'c').map(c => [c.getAttribute('r'), c]));
      const c = docs[si].get(a), g = X.kid(c, 'f'); if (!g) continue;
      for (const n of ['t', 'ref', 'si', 'aca', 'ca']) f.removeAttribute(n); f.textContent = fromEng(g.textContent);
      if (g.getAttribute('t') === 'array') { f.setAttribute('t', 'array'); f.setAttribute('ref', g.getAttribute('ref')); if (c.hasAttribute('cm')) e.setAttribute('cm', await this.dynMeta()); } else e.removeAttribute('cm');
    }
  },
  // khai báo "mảng động" trong xl/metadata.xml; thiếu nó Excel sẽ thêm dấu @ và chỉ trả về một ô
  async dynMeta() {
    if (this.cm) return this.cm;
    const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', dir = this.wbPath.replace(/[^/]*$/, ''), old = Object.values(this.wbRels.m).find(r => r.type === 'sheetMetadata'), path = old?.path || dir + 'metadata.xml';
    const ext = '<bk xmlns="' + M + '"><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" fDynamic="1" fCollapsed="0"/></ext></extLst></bk>';
    const type = '<metadataType xmlns="' + M + '" name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>';
    const d = old && this.zip.file(path) ? X.parse(await this.zip.file(path).async('string')) : X.parse(`<metadata xmlns="${M}"/>`), root = d.documentElement, imp = s => d.importNode(X.parse(s).documentElement, true);
    const box = (n, before) => { let e = X.kid(root, n); if (!e) { e = X.make(root, n); root.insertBefore(e, before.map(b => X.kid(root, b)).find(Boolean) || null); } return e; }, cnt = e => e.setAttribute('count', e.children.length);
    const types = box('metadataTypes', [...root.children].map(e => e.localName)); let t = [...types.children].findIndex(e => e.getAttribute('name') === 'XLDAPR');
    if (t < 0) { types.append(imp(type)); t = types.children.length - 1; cnt(types); }
    let fm = X.kids(root, 'futureMetadata').find(e => e.getAttribute('name') === 'XLDAPR');
    if (!fm) { fm = X.make(root, 'futureMetadata'); fm.setAttribute('name', 'XLDAPR'); root.insertBefore(fm, ['cellMetadata', 'valueMetadata', 'extLst'].map(b => X.kid(root, b)).find(Boolean) || null); }
    let v = [...fm.children].findIndex(b => X.all(b, 'dynamicArrayProperties')[0]?.getAttribute('fDynamic') === '1'); if (v < 0) { fm.append(imp(ext)); v = fm.children.length - 1; cnt(fm); }
    const cm = box('cellMetadata', ['valueMetadata', 'extLst']); let i = [...cm.children].findIndex(b => { const r = b.firstElementChild; return b.children.length === 1 && +r?.getAttribute('t') === t + 1 && +r.getAttribute('v') === v; });
    if (i < 0) { cm.append(imp(`<bk xmlns="${M}"><rc t="${t + 1}" v="${v}"/></bk>`)); i = cm.children.length - 1; cnt(cm); }
    this.zip.file(path, X.xml(d));
    if (!old) {
      const rd = this.wbRels.d.documentElement, ids = new Set([...rd.children].map(e => e.getAttribute('Id'))); let k = 1; while (ids.has('rId' + k)) k++;
      const e = X.make(rd, 'Relationship'); e.setAttribute('Id', 'rId' + k); e.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata'); e.setAttribute('Target', '/' + path); rd.append(e);
      this.wbRels.m['rId' + k] = { type: 'sheetMetadata', path, el: e }; this.zip.file(this.wbRels.path, X.xml(this.wbRels.d));
      const ct = X.parse(await this.zip.file('[Content_Types].xml').async('string')), o = X.make(ct.documentElement, 'Override'); o.setAttribute('PartName', '/' + path); o.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml'); ct.documentElement.append(o); this.zip.file('[Content_Types].xml', X.xml(ct));
    }
    return this.cm = i + 1;
  },
  destroy() { try { this.wbx?.dispose(); } catch { } this.wbx = null; },
});
