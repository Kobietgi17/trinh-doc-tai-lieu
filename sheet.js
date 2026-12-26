// Mô hình bảng tính: đọc bằng SheetJS, sửa bằng cách vá thẳng XML trong file .xlsx
// để mọi thứ không đụng tới (biểu đồ, ảnh, định dạng, tên vùng...) được giữ nguyên.
const X = {
  enc: (r, c) => XLSX.utils.encode_cell({ r, c }),
  dec: a => XLSX.utils.decode_cell(a),
  parse: s => new DOMParser().parseFromString(s, 'application/xml'),
  xml: d => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(d.documentElement),
  kids: (el, n) => el ? [...el.children].filter(e => e.localName === n) : [],
  kid: (el, n) => X.kids(el, n)[0],
  all: (d, n) => [...d.getElementsByTagNameNS('*', n)],
  // tạo phần tử cùng namespace/tiền tố với phần tử mẫu
  make: (like, n) => like.ownerDocument.createElementNS(like.namespaceURI, like.prefix ? like.prefix + ':' + n : n),
};
const INDEXED = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ');
const XML_LIMIT = 40e6;

// Đọc điều người dùng gõ vào ô
function readInput(s) {
  const t = s.trim();
  if (t === '') return { t: null };
  if (t[0] === '=' && t.length > 1) return { t: 'f', v: t.slice(1) };
  if (t[0] === "'") return { t: 's', v: t.slice(1) };
  if (/^(true|false)$/i.test(t)) return { t: 'b', v: /^t/i.test(t) };
  const d = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(t);
  if (d) {
    const ms = Date.UTC(+d[3], d[2] - 1, +d[1]), k = new Date(ms);
    if (k.getUTCDate() === +d[1] && k.getUTCMonth() === d[2] - 1 && ms > Date.UTC(1900, 2, 1)) return { t: 'n', v: ms / 864e5 + 25569, fmt: 'dd/mm/yyyy' };
  }
  const pc = t.endsWith('%'), n = toNum(pc ? t.slice(0, -1).trim() : t);
  if (n !== null) return { t: 'n', v: pc ? n / 100 : n, fmt: pc ? (/[.,]/.test(t) ? '0.00%' : '0%') : null };
  return { t: 's', v: s };
}
// Chỉ nhận số khi không mơ hồ. "00123" và số quá 15 chữ số là mã, giữ nguyên dạng chữ.
function toNum(t) {
  const digits = t.replace(/\D/g, '');
  if (!digits || digits.length > 15 || /^-?0\d/.test(t)) return null;
  if (/^-?\d+(\.\d+)?$/.test(t)) return +t;
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) return +t.replace(/,/g, '');
  if (/^-?\d{1,3}(\.\d{3})+,\d+$/.test(t)) return +t.replace(/\./g, '').replace(',', '.');
  if (/^-?\d+,(\d{1,2}|\d{4,})$/.test(t)) return +t.replace(',', '.');
  return null;
}

function parseCSV(s) {
  const head = s.slice(0, 5000).split('\n')[0], count = d => head.split(d).length;
  const d = [',', ';', '\t', '|'].sort((a, b) => count(b) - count(a))[0];
  const rows = []; let row = [], f = '', q = false;
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (q) { if (c === '"') { if (s[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
    else if (c === '"' && f === '') q = true;
    else if (c === d) { row.push(f); f = ''; }
    else if (c === '\n') { row.push(f.replace(/\r$/, '')); rows.push(row); row = []; f = ''; }
    else f += c;
  }
  if (f !== '' || row.length) { row.push(f); rows.push(row); }
  return { rows, d };
}

class SheetDoc {
  static async open(bytes, ext) {
    const D = new SheetDoc();
    D.ext = ext; D.src = bytes; D.notes = []; D.undoS = []; D.redoS = []; D.stale = new Set(); D.untrusted = new Set();
    if (ext === 'csv' || ext === 'tsv') {
      let s; const u = new Uint8Array(bytes);
      if (u[0] === 0xff && u[1] === 0xfe) s = new TextDecoder('utf-16le').decode(u);
      else try { s = new TextDecoder('utf-8', { fatal: true }).decode(u); } catch { s = new TextDecoder('windows-1258').decode(u); D.notes.push('File không phải UTF-8 nên được đọc theo bảng mã Windows-1258. Nếu chữ bị lỗi, hãy lưu lại file dạng UTF-8.'); }
      const { rows, d } = parseCSV(s); D.delim = d;
      const ws = {}; let mc = 0;
      rows.forEach((r, i) => r.forEach((v, c) => { mc = Math.max(mc, c); if (v !== '') ws[X.enc(i, c)] = { t: 's', v, w: v }; }));
      D.wb = { SheetNames: ['Dữ liệu'], Sheets: { 'Dữ liệu': ws } }; D.editable = true; D.csv = true;
    } else {
      D.wb = XLSX.read(bytes, { type: 'array', cellNF: true, cellStyles: true, cellFormula: true });
      if (ext === 'xlsx' || ext === 'xlsm') await D.loadXml(bytes);
      if (ext === 'xlsm') { D.editable = false; D.notes.push('File có macro (.xlsm) chỉ xem được, vì trang này không lưu được định dạng đó.'); }
      if (ext !== 'xlsx' && ext !== 'xlsm') { D.editable = false; D.notes.push(`File .${ext} chỉ xem được. Muốn sửa, hãy lưu lại thành .xlsx.`); }
    }
    D.sheets = D.wb.SheetNames.map((name, i) => {
      const ws = D.wb.Sheets[name] || {};
      let R = 0, C = 0;
      for (const k in ws) if (k[0] !== '!') { const a = X.dec(k); if (a.r > R) R = a.r; if (a.c > C) C = a.c; }
      return { name, ws, R, C, hidden: !!D.wb.Workbook?.Sheets?.[i]?.Hidden, x: D.xs?.[i] };
    });
    D.prepare(); return D;
  }

  async loadXml(bytes) {
    const z = this.zip = await JSZip.loadAsync(bytes), names = Object.keys(z.files);
    const media = names.filter(n => /^xl\/(charts\/chart|media\/)/.test(n));
    if (media.length) this.notes.push('File có biểu đồ hoặc hình ảnh. Trang này không hiển thị chúng, nhưng vẫn giữ nguyên khi lưu.');
    const size = names.filter(n => n.startsWith('xl/worksheets/')).reduce((a, n) => a + (z.files[n]._data?.uncompressedSize || 0), 0);
    if (size > XML_LIMIT) { this.notes.push('File quá lớn nên chỉ xem được, không kèm định dạng.'); return; }
    const get = async p => z.file(p) ? X.parse(await z.file(p).async('string')) : null;
    const relsOf = async p => {
      const i = p.lastIndexOf('/'), dir = p.slice(0, i + 1), d = await get(dir + '_rels/' + p.slice(i + 1) + '.rels'), m = {};
      if (d) for (const r of X.all(d, 'Relationship')) {
        const t = r.getAttribute('Target');
        m[r.getAttribute('Id')] = { type: r.getAttribute('Type').split('/').pop(), path: new URL(t, 'http://x/' + dir).pathname.slice(1), el: r };
      }
      return { m, d, path: dir + '_rels/' + p.slice(i + 1) + '.rels' };
    };
    const root = await relsOf('');
    this.wbPath = Object.values(root.m).find(r => r.type === 'officeDocument')?.path || 'xl/workbook.xml';
    this.wbXml = await get(this.wbPath); this.wbRels = await relsOf(this.wbPath);
    const part = t => Object.values(this.wbRels.m).find(r => r.type === t)?.path;
    this.stylesPath = part('styles'); this.styles = this.stylesPath && await get(this.stylesPath);
    const th = part('theme') && await get(part('theme')), cs = th && X.all(th, 'clrScheme')[0];
    this.theme = cs ? [...cs.children].map(e => { const c = e.firstElementChild; return c.getAttribute('lastClr') || c.getAttribute('val'); }) : [];
    for (const i of [0, 2]) if (this.theme[i + 1]) [this.theme[i], this.theme[i + 1]] = [this.theme[i + 1], this.theme[i]];
    this.xs = [];
    for (const s of X.all(this.wbXml, 'sheet')) {
      const id = [...s.attributes].find(a => a.localName === 'id' && a.prefix)?.value, rel = this.wbRels.m[id];
      if (!rel || rel.type !== 'worksheet') { this.xs.push(null); continue; }
      const d = await get(rel.path), x = { path: rel.path, d, cells: new Map(), rows: new Map(), heads: [], data: X.all(d, 'sheetData')[0] };
      for (const r of x.data.children) { x.rows.set(+r.getAttribute('r'), r); for (const c of r.children) if (c.localName === 'c') x.cells.set(c.getAttribute('r'), c); }
      const pr = X.kid(d.documentElement, 'sheetProtection'); x.locked = pr && /^(1|true)$/.test(pr.getAttribute('sheet') || '');
      for (const r of Object.values((await relsOf(rel.path)).m)) if (r.type === 'table') {
        const t = (await get(r.path))?.documentElement; if (t && t.getAttribute('headerRowCount') !== '0') { const g = XLSX.utils.decode_range(t.getAttribute('ref')); x.heads.push({ r: g.s.r, a: g.s.c, b: g.e.c }); }
      }
      this.xs.push(x);
    }
    this.editable = !!this.styles;
    this.css = new Map();
  }

  color(e) {
    if (!e) return null;
    let h = e.getAttribute('rgb')?.slice(-6);
    if (!h && e.hasAttribute('theme')) h = this.theme[+e.getAttribute('theme')];
    if (!h && e.hasAttribute('indexed')) h = INDEXED[+e.getAttribute('indexed')];
    if (!h || !/^[0-9a-f]{6}$/i.test(h)) return null;
    const t = +e.getAttribute('tint') || 0;
    return '#' + [0, 2, 4].map(i => { let v = parseInt(h.substr(i, 2), 16); v = t < 0 ? v * (1 + t) : v + (255 - v) * t; return Math.round(v).toString(16).padStart(2, '0'); }).join('');
  }
  part(n) { return X.kid(this.styles.documentElement, n); }
  xf(i) { return this.part('cellXfs')?.children[i]; }
  cssOf(i) {
    if (!this.styles) return '';
    if (this.css.has(i)) return this.css.get(i);
    const xf = this.xf(i); let s = '';
    if (xf) {
      const f = this.part('fonts')?.children[+xf.getAttribute('fontId')], on = n => { const e = X.kid(f, n); return e && !/^(0|false|none)$/.test(e.getAttribute('val') || ''); };
      if (f) {
        if (on('b')) s += 'font-weight:700;'; if (on('i')) s += 'font-style:italic;';
        const u = [on('u') && 'underline', on('strike') && 'line-through'].filter(Boolean); if (u.length) s += `text-decoration:${u.join(' ')};`;
        const c = this.color(X.kid(f, 'color')); if (c) s += `color:${c};`;
        const z = +X.kid(f, 'sz')?.getAttribute('val'); if (z > 12) s += `font-size:${Math.min(z, 28) * 1.25}px;`;
      }
      const p = X.kid(this.part('fills')?.children[+xf.getAttribute('fillId')], 'patternFill');
      if (p?.getAttribute('patternType') === 'solid') { const c = this.color(X.kid(p, 'fgColor')); if (c) s += `background:${c};`; }
      const b = this.part('borders')?.children[+xf.getAttribute('borderId')];
      if (b) for (const n of ['left', 'right', 'top', 'bottom']) { const e = X.kid(b, n), st = e?.getAttribute('style'); if (st) s += `border-${n}:${/medium|thick|double/.test(st) ? 2 : 1}px ${/dash|dot/.test(st) ? 'dashed' : 'solid'} ${this.color(X.kid(e, 'color')) || '#333'};`; }
      const a = X.kid(xf, 'alignment'), h = a?.getAttribute('horizontal');
      if (/^(left|right|center)$/.test(h || '')) s += `text-align:${h};`; if (h === 'centerContinuous') s += 'text-align:center;';
      if (/^(1|true)$/.test(a?.getAttribute('wrapText') || '')) s += 'white-space:pre-wrap;overflow-wrap:anywhere;';
      const v = a?.getAttribute('vertical'); if (v === 'center') s += 'vertical-align:middle;'; if (v === 'top') s += 'vertical-align:top;';
    }
    this.css.set(i, s); return s;
  }
  styleIdx(si, a) { return +(this.sheets[si].x?.cells.get(a)?.getAttribute('s') || 0); }

  // trả về chỉ số kiểu mới = kiểu cũ + thay đổi
  restyle(i, { fmt, flag, on, fill, color, align }) {
    const xfs = this.part('cellXfs'), xf = (this.xf(i) || xfs.children[0]).cloneNode(true);
    if (fmt) {
      let nf = this.part('numFmts'); const root = this.styles.documentElement;
      if (!nf) { nf = X.make(root, 'numFmts'); root.insertBefore(nf, root.firstChild); }
      let e = [...nf.children].find(k => k.getAttribute('formatCode') === fmt);
      if (!e) { e = X.make(root, 'numFmt'); e.setAttribute('numFmtId', Math.max(163, ...[...nf.children].map(k => +k.getAttribute('numFmtId'))) + 1); e.setAttribute('formatCode', fmt); nf.append(e); nf.setAttribute('count', nf.children.length); }
      xf.setAttribute('numFmtId', e.getAttribute('numFmtId')); xf.setAttribute('applyNumberFormat', 1);
    }
    if (flag) {
      const fs = this.part('fonts'), f = fs.children[+xf.getAttribute('fontId')].cloneNode(true);
      X.kids(f, flag).forEach(e => e.remove());
      if (on) f.insertBefore(X.make(f, flag), flag === 'i' && X.kid(f, 'b') ? X.kid(f, 'b').nextSibling : f.firstChild);
      xf.setAttribute('fontId', this.same(fs, f)); xf.setAttribute('applyFont', 1);
    }
    if (color) { const fs = this.part('fonts'), f = fs.children[+xf.getAttribute('fontId')].cloneNode(true); let c = X.kid(f, 'color'); if (!c) { c = X.make(f, 'color'); const s = X.kid(f, 'sz'); s ? s.after(c) : f.prepend(c); } for (const n of c.getAttributeNames()) c.removeAttribute(n); c.setAttribute('rgb', 'FF' + color); xf.setAttribute('fontId', this.same(fs, f)); xf.setAttribute('applyFont', 1); }
    if (fill) { const ls = this.part('fills'), f = X.make(ls, 'fill'), p = X.make(ls, 'patternFill'), g = X.make(ls, 'fgColor'), b = X.make(ls, 'bgColor'); p.setAttribute('patternType', 'solid'); g.setAttribute('rgb', 'FF' + fill); b.setAttribute('indexed', 64); p.append(g, b); f.append(p); xf.setAttribute('fillId', this.same(ls, f)); xf.setAttribute('applyFill', 1); }
    if (align) { let a = X.kid(xf, 'alignment'); if (!a) { a = X.make(xf, 'alignment'); xf.prepend(a); } a.setAttribute('horizontal', align); xf.setAttribute('applyAlignment', 1); }
    return this.same(xfs, xf);
  }
  same(list, el) {
    const s = new XMLSerializer().serializeToString(el);
    let i = [...list.children].findIndex(k => new XMLSerializer().serializeToString(k) === s);
    if (i < 0) { list.append(el); i = list.children.length - 1; list.setAttribute('count', i + 1); }
    return i;
  }

  // vì sao ô này không sửa được (null = sửa được)
  blocked(si, a) {
    if (!this.editable) return 'File này chỉ xem được.';
    if (this.csv) return null;
    const S = this.sheets[si], x = S.x, p = X.dec(a);
    if (!x) return 'Sheet này chỉ xem được.';
    if (x.locked) { const pr = X.kid(this.xf(this.styleIdx(si, a)), 'protection'); if (!pr || !/^(0|false)$/.test(pr.getAttribute('locked') || '')) return 'Sheet này đang được khóa (Protect Sheet) bởi người tạo file.'; }
    const up = this.kids.get(this.key(si, a)); if (up) return `Ô này là kết quả của công thức ở ô ${up}. Hãy sửa ô ${up}.`;
    if (S.ws[a]?.F?.includes(':') && !this.isDyn(si, a) || X.kid(x.cells.get(a), 'f')?.getAttribute('t') === 'dataTable') return 'Ô này thuộc công thức mảng kiểu cũ (Ctrl+Shift+Enter), chưa sửa ở đây được.';
    if (x.heads.some(h => h.r === p.r && p.c >= h.a && p.c <= h.b)) return 'Đây là tiêu đề của một Table trong Excel. Sửa ở đây sẽ làm hỏng Table.';
    return null;
  }

  el(si, a) {
    const x = this.sheets[si].x; let c = x.cells.get(a); if (c) return c;
    const p = X.dec(a); let row = x.rows.get(p.r + 1);
    if (!row) {
      row = X.make(x.data, 'row'); row.setAttribute('r', p.r + 1);
      x.data.insertBefore(row, [...x.data.children].find(e => +e.getAttribute('r') > p.r + 1) || null); x.rows.set(p.r + 1, row);
    }
    row.removeAttribute('spans');
    c = X.make(x.data, 'c'); c.setAttribute('r', a);
    const col = X.all(x.d, 'col').find(e => +e.getAttribute('min') <= p.c + 1 && +e.getAttribute('max') >= p.c + 1), s = row.getAttribute('s') || col?.getAttribute('style');
    if (s) c.setAttribute('s', s);
    row.insertBefore(c, [...row.children].find(e => e.localName === 'c' && X.dec(e.getAttribute('r')).c > p.c) || null); x.cells.set(a, c);
    return c;
  }
  // ghi ô trong bộ nhớ (ws) xuống XML
  flush(si, a, full) {
    if (this.csv) return;
    const S = this.sheets[si], cell = S.ws[a], c = this.el(si, a);
    const keep = !full && cell?.f && X.kid(c, 'f');
    X.kids(c, 'v').concat(X.kids(c, 'is'), keep ? [] : X.kids(c, 'f')).forEach(e => e.remove()); c.removeAttribute('t'); if (!keep) c.removeAttribute('cm');
    if (!cell) return;
    if (cell.f && !keep) { const f = X.make(c, 'f'); f.textContent = cell.f; c.append(f); }
    if (cell.v === undefined) return;
    if (cell.t === 's' && !cell.f) {
      c.setAttribute('t', 'inlineStr'); const is = X.make(c, 'is'), t = X.make(c, 't'); t.textContent = cell.v; t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); is.append(t); c.append(is);
    } else {
      const t = { s: 'str', b: 'b', e: 'e' }[cell.t]; if (t) c.setAttribute('t', t);
      const v = X.make(c, 'v'); v.textContent = cell.t === 'b' ? +cell.v : cell.t === 'e' ? cell.w : cell.v; c.append(v);
    }
  }
  // tách nhóm công thức dùng chung trước khi sửa một ô trong nhóm
  unshare(si, a) {
    const x = this.sheets[si].x, f = X.kid(x?.cells.get(a), 'f'); if (f?.getAttribute('t') !== 'shared') return;
    const id = f.getAttribute('si');
    for (const [k, c] of x.cells) {
      const g = X.kid(c, 'f');
      if (g?.getAttribute('t') === 'shared' && g.getAttribute('si') === id) { const full = this.sheets[si].ws[k]?.f; for (const n of ['t', 'si', 'ref']) g.removeAttribute(n); if (full) { g.textContent = full; this.fDirty.add(this.key(si, k)); } }
    }
  }

  snap(si, a) { const c = this.sheets[si].ws[a], e = this.sheets[si].x?.cells.get(a); return { si, a, cell: c && { ...c }, s: e?.getAttribute('s') ?? null, f: X.kid(e, 'f')?.cloneNode(true), cm: e?.getAttribute('cm') }; }
  put(o) {
    const S = this.sheets[o.si];
    if (o.cell) S.ws[o.a] = { ...o.cell }; else delete S.ws[o.a];
    if (S.x) { const e = this.el(o.si, o.a); o.s === null ? e.removeAttribute('s') : e.setAttribute('s', o.s); }
    this.flush(o.si, o.a, true); this.grow(S, o.a);
    if (S.x && o.f) { const e = this.el(o.si, o.a); X.kid(e, 'f')?.replaceWith(o.f.cloneNode(true)); if (o.cm) e.setAttribute('cm', o.cm); }
  }
  grow(S, a) { const p = X.dec(a); S.R = Math.max(S.R, p.r); S.C = Math.max(S.C, p.c); }

  /** list: [{a, input}] — trả về danh sách ô bị chặn */
  edit(si, list) {
    const S = this.sheets[si], bad = [], before = [];
    this.touched = true;
    for (let { a, input } of list) {
      const why = this.blocked(si, a); if (why) { bad.push({ a, why }); continue; } const num = typeof input === 'number' && isFinite(input) ? input : null; input = String(input);
      if (!this.csv && input.trim()[0] === '=' && input.trim().length > 1) {
        if (!this.wbx) { bad.push({ a, why: this.tooBig ? 'File quá lớn nên chưa nhập được công thức ở đây.' : 'Chưa nạp được bộ tính nên chưa nhập được công thức. Hãy kiểm tra mạng rồi thử lại.' }); continue; }
        try { input = '=' + this.parseF(si, a, input.trim().slice(1)); } catch (e) { bad.push({ a, why: 'Công thức chưa đúng cú pháp nên chưa được nhập: ' + input }); try { this.push1(si, a); } catch { } continue; }
      }
      this.unshare(si, a); before.push(this.snap(si, a));
      if (this.csv) { if (input === '') delete S.ws[a]; else S.ws[a] = { t: 's', v: input, w: input }; this.grow(S, a); continue; }
      const old = S.ws[a], r = num !== null ? { t: 'n', v: num } : readInput(input), e = this.el(si, a);
      let z = old?.z ?? this.numFmt(this.styleIdx(si, a));
      if (r.t === 'f') { const d = /^(TODAY|DATE|EDATE|EOMONTH|WORKDAY(\.INTL)?|NOW)\(/.exec(r.v); if (d) r.fmt = d[1] === 'NOW' ? 'dd/mm/yyyy hh:mm' : 'dd/mm/yyyy'; }
      if (r.fmt && (!z || z === 'General')) { z = r.fmt; e.setAttribute('s', this.restyle(this.styleIdx(si, a), { fmt: z })); }
      if (r.t === null) delete S.ws[a];
      else if (r.t === 'f') S.ws[a] = { f: r.v, z };
      else S.ws[a] = this.show({ t: r.t, v: r.v, z });
      this.flush(si, a, true); this.grow(S, a);
    }
    if (before.length) { this.push(before); this.calc(before); }
    return bad;
  }
  numFmt(i) { const id = +this.xf(i)?.getAttribute('numFmtId') || 0; return [...(this.part('numFmts')?.children || [])].find(e => +e.getAttribute('numFmtId') === id)?.getAttribute('formatCode') || XLSX.SSF.get_table()[id] || 'General'; }
  show(c) { try { c.w = c.t === 'n' ? XLSX.SSF.format(c.z || 'General', c.v) : c.t === 'b' ? String(c.v).toUpperCase() : c.t === 'e' ? c.w : String(c.v); } catch { c.w = String(c.v); } return c; }
  flag(si, cells, flag) {
    const ok = cells.filter(a => !this.blocked(si, a)); if (!ok.length) return false;
    const has = a => this.cssOf(this.styleIdx(si, a)).includes(flag === 'b' ? 'font-weight' : 'font-style'), on = !ok.every(has);
    this.push(ok.map(a => this.snap(si, a)));
    for (const a of ok) this.el(si, a).setAttribute('s', this.restyle(this.styleIdx(si, a), { flag, on }));
    return true;
  }
  // đổi định dạng nhiều ô một lần; trả về số ô đã đổi
  style(si, cells, o) {
    const ok = cells.filter(a => !this.blocked(si, a) || this.kids.has(this.key(si, a))); if (!ok.length) return 0; const memo = new Map(), S = this.sheets[si]; this.touched = true;
    this.push(ok.map(a => this.snap(si, a)));
    for (const a of ok) { const i = this.styleIdx(si, a); let n = memo.get(i); if (n === undefined) { n = i; if (typeof o.b === 'boolean') n = this.restyle(n, { flag: 'b', on: o.b }); if (typeof o.i === 'boolean') n = this.restyle(n, { flag: 'i', on: o.i }); n = this.restyle(n, { fmt: o.fmt, fill: o.fill, color: o.color, align: o.align }); memo.set(i, n); } this.el(si, a).setAttribute('s', n); if (o.fmt && S.ws[a]) { S.ws[a].z = o.fmt; this.show(S.ws[a]); } }
    return ok.length;
  }
  push(b) { this.undoS.push(b); if (this.undoS.length > 100) this.undoS.shift(); this.redoS = []; }
  step(from, to) {
    const b = from.pop(); if (!b) return null;
    to.push(b.map(o => this.snap(o.si, o.a))); b.forEach(o => this.put(o)); if (!this.csv) this.calc(b); return b[0];
  }
  undo() { return this.step(this.undoS, this.redoS); }
  redo() { return this.step(this.redoS, this.undoS); }

  async save() {
    if (this.csv) {
      const S = this.sheets[0], q = v => new RegExp(`["\\r\\n${this.delim === '|' ? '\\|' : this.delim}]`).test(v) ? '"' + v.replace(/"/g, '""') + '"' : v, out = [];
      for (let r = 0; r <= S.R; r++) { const l = []; for (let c = 0; c <= S.C; c++) l.push(q(String(S.ws[X.enc(r, c)]?.v ?? ''))); out.push(l.join(this.delim)); }
      return new Blob(['\ufeff' + out.join('\r\n') + '\r\n'], { type: 'text/csv' });
    }
    await this.fileFormulas();
    for (const x of this.xs) if (x) {
      // <dimension> cũ có thể sai sau khi thêm ô; Excel tự tính lại khi thiếu
      X.kid(x.d.documentElement, 'dimension')?.remove(); this.zip.file(x.path, X.xml(x.d));
    }
    this.zip.file(this.stylesPath, X.xml(this.styles));
    if (this.dirtyCalc) {
      const root = this.wbXml.documentElement; let cp = X.kid(root, 'calcPr');
      if (!cp) { cp = X.make(root, 'calcPr'); const prev = ['definedNames', 'externalReferences', 'functionGroups', 'sheets'].map(n => X.kid(root, n)).find(Boolean); prev.after(cp); }
      cp.setAttribute('fullCalcOnLoad', 1); this.zip.file(this.wbPath, X.xml(this.wbXml));
      const cc = Object.values(this.wbRels.m).find(r => r.type === 'calcChain');
      if (cc && this.zip.file(cc.path)) {
        this.zip.remove(cc.path); cc.el.remove(); this.zip.file(this.wbRels.path, X.xml(this.wbRels.d));
        const ct = X.parse(await this.zip.file('[Content_Types].xml').async('string')); X.all(ct, 'Override').find(o => o.getAttribute('PartName') === '/' + cc.path)?.remove(); this.zip.file('[Content_Types].xml', X.xml(ct));
      }
    }
    return this.zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
}
