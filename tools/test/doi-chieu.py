# So file đã lưu với bản gốc: phần không sửa phải còn nguyên, kết quả công thức phải khớp LibreOffice.
import sys, os, json, zipfile, subprocess, datetime
from lxml import etree
import openpyxl, docx
D = sys.argv[1]; P = lambda n: os.path.join(D, n); bad = 0
def ok(c, t, x=''):
    global bad; print(('ĐẠT   ' if c else 'HỎNG  ') + t + ('' if c else '  ' + str(x)[:600])); bad += not c
c14 = lambda e: etree.tostring(e, method='c14n', exclusive=True)
def parts(n): z = zipfile.ZipFile(P(n)); assert z.testzip() is None; return {i: z.read(i) for i in z.namelist() if not i.endswith('/')}
EDIT = {'B3', 'J8', 'J9', 'J10', 'J11', 'J12', 'D5', 'B30', 'J5', 'H8'}
def style(c): return (c.number_format, repr(c.font), repr(c.fill), repr(c.border), repr(c.alignment), repr(c.protection))
subprocess.run(['soffice', f'-env:UserInstallation=file://{os.path.abspath(D)}/lo1', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', P('tinh'), P('phuctap-sau.xlsx'), P('libre-sau.xlsx')], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=60)
subprocess.run(['soffice', f'-env:UserInstallation=file://{os.path.abspath(D)}/lo1', '--headless', '--convert-to', 'pdf', '--outdir', P('tinh'), P('vanban-sau.docx')], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=60)
for n in ('phuctap', 'libre'):
    try:
        a, b = parts(n + '.xlsx'), parts(n + '-sau.xlsx')
        may = lambda k: k.startswith('xl/worksheets/sheet') or k in ('xl/styles.xml', 'xl/workbook.xml', 'xl/calcChain.xml', '[Content_Types].xml', 'xl/_rels/workbook.xml.rels')
        diff = [k for k in a if not may(k) and a[k] != b.get(k)]; ok(not diff and any('chart' in k for k in a) and any('media' in k for k in a) and any('table' in k for k in a), n + ': biểu đồ, ảnh, Table, ghi chú giữ nguyên từng byte', diff)
        lost = []
        for k in a:
            if not k.startswith('xl/worksheets/sheet'): continue
            x, y = etree.fromstring(a[k]), etree.fromstring(b[k]); f = lambda r: [c14(e) for e in r if etree.QName(e).localname not in ('sheetData', 'dimension')]
            if f(x) != f(y): lost.append(k)
            rows = [int(r.get('r')) for r in y.iter('{*}row')]
            if rows != sorted(set(rows)): lost.append(k + ' thứ tự dòng')
            for r in y.iter('{*}row'):
                cs = [openpyxl.utils.cell.coordinate_from_string(c.get('r'))[0] for c in r]; ix = [openpyxl.utils.column_index_from_string(c) for c in cs]
                if ix != sorted(set(ix)): lost.append(k + ' thứ tự ô')
        ok(not lost, n + ': gộp ô, định dạng có điều kiện, danh sách chọn, cố định dòng giữ nguyên', lost)
        A, B = openpyxl.load_workbook(P(n + '.xlsx')), openpyxl.load_workbook(P(n + '-sau.xlsx')); dv, ds = [], []
        for s in A:
            t = B[s.title]
            for row in s.iter_rows():
                for c in row:
                    if s.title == 'Đơn hàng' and c.coordinate in EDIT: continue
                    e = t[c.coordinate]
                    if c.value != e.value: dv.append((c.coordinate, c.value, e.value))
                    if style(c) != style(e): ds.append(c.coordinate)
        ok(not dv, n + ': ô không sửa giữ nguyên giá trị và công thức', dv); ok(not ds, n + ': ô không sửa giữ nguyên định dạng', ds)
        s = B['Đơn hàng']; g = {k: s[k].value for k in EDIT}
        want = {'B3': 99, 'J8': '00123', 'J9': datetime.datetime(2026, 12, 25), 'J10': 'Tiếng Việt & <thẻ> "nháy"', 'J12': .125, 'D5': 777, 'B30': -1234.5, 'J5': None}
        ok(all(g[k] == v for k, v in want.items()), n + ': các ô đã sửa ghi đúng', g); ok('SUMPRODUCT(Ton[SL],Ton[Giá])' in str(g['J11']), n + ': công thức mới lưu đúng dạng Excel', g['J11'])
        ok(s['H8'].font.b and s['J5'].fill.fgColor.rgb == 'FFFFFF00', n + ': in đậm được lưu, xóa nội dung không mất màu ô')
        app = json.load(open(P(n + '.json'))); L = openpyxl.load_workbook(P('tinh/' + n + '-sau.xlsx'), data_only=True); C = openpyxl.load_workbook(P(n + '-sau.xlsx'), data_only=True); w = []; k = 0
        for i, m in enumerate(app):
            for q, v in m.items():
                k += 1
                for src, u in (('LibreOffice', L.worksheets[i][q].value), ('trong file', C.worksheets[i][q].value)):
                    if not (isinstance(v, (int, float)) and isinstance(u, (int, float)) and abs(u - v) < 1e-6 * max(1, abs(v)) or u == v): w.append((q, v, src, u))
        ok(k > 25 and not w, f'{n}: {k} kết quả công thức khớp LibreOffice', w)
    except Exception as e: ok(False, n, repr(e))
try:
    a, b = parts('vanban.docx'), parts('vanban-sau.docx'); diff = [k for k in a if k != 'word/document.xml' and a[k] != b.get(k)]; ok(not diff, 'Word: ảnh, kiểu, đầu trang, chân trang giữ nguyên từng byte', diff)
    x, y = docx.Document(P('vanban.docx')), docx.Document(P('vanban-sau.docx')); t = [p.text for p in y.paragraphs]
    want = ['Biên bản họp', 'Mở đầu chữ đậm và đỏ thêm chữ Việt', 'Đoạn sẽ bị tách', ' đôi', 'Mục một', 'Mục hai', 'Mục ba', '', 'Đoạn cuối, không đụng tới.']
    ok([q.strip() for q in t] == [q.strip() for q in want], 'Word: nội dung sau khi sửa đúng', t)
    ok(y.tables[0].cell(1, 1).text == 'Ô 4 sửa' and y.tables[0].cell(0, 0).text == 'Ô 1', 'Word: sửa trong bảng'); r = y.paragraphs[1].runs
    ok(r[1].bold and r[1].text == 'chữ đậm' and str(r[2].font.color.rgb) == 'D2051E' and r[2].font.size.pt == 14 and all(q.bold for q in y.paragraphs[4].runs), 'Word: đậm, màu, cỡ chữ đúng')
    ok(y.paragraphs[6].style.name == 'List Bullet' and len(y.inline_shapes) == 1, 'Word: mục mới giữ dấu đầu dòng, ảnh còn'); ok(c14(x.paragraphs[-1]._p) == c14(y.paragraphs[-1]._p), 'Word: đoạn không sửa giữ nguyên XML'); ok(os.path.exists(P('tinh/vanban-sau.pdf')), 'Word: LibreOffice mở được')
except Exception as e: ok(False, 'Word', repr(e))
sys.exit(bool(bad))
