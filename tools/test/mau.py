# Tạo file mẫu cho kiểm thử. Dùng: python3 mau.py <thư mục>
import sys, os, zipfile, re, subprocess, io
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.drawing.image import Image
from PIL import Image as PI
import docx
from docx.shared import RGBColor, Pt
from pptx import Presentation
out = sys.argv[1]; os.makedirs(out, exist_ok=True); P = lambda n: os.path.join(out, n)

wb = Workbook(); s = wb.active; s.title = 'Đơn hàng'
s.append(['Mã', 'SL', 'Giá', 'Thành tiền', 'Ngày', 'Trạng thái'])
import datetime
for i in range(2, 22): s.append([f'{i:05d}', i * 3, 1000 + i * 250, f'=B{i}*C{i}', datetime.date(2026, 1, i), 'Đủ' if i % 3 else 'Thiếu'])
t = Table(displayName='Ton', ref='A1:F21'); t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True); s.add_table(t)
for r in range(2, 22): s[f'C{r}'].number_format = '#,##0'; s[f'D{r}'].number_format = '#,##0.00'; s[f'E{r}'].number_format = 'dd/mm/yyyy'
s['H1'] = 'Tổng'; s['H1'].font = Font(bold=True, color='FFD2051E', name='Arial'); s['H1'].border = Border(bottom=Side('double'))
s['H2'] = '=SUM(D2:D21)'; s['H3'] = '=SUMPRODUCT(Ton[SL],Ton[Giá])'; s['H4'] = '=SUMIFS(B2:B21,F2:F21,"Thiếu")'
s['H5'] = "=VLOOKUP(\"A2\",'Danh mục'!A1:B5,2,FALSE)"; s['H6'] = '=IFERROR(H4/0,"Lỗi")'; s['H7'] = '=HeSo*2'; s['H8'] = '=ROUND(AVERAGE(C2:C21),1)'
s['H9'] = '=COUNTIF(F2:F21,"Đủ")'; s['H10'] = '=IF(H3>1000,"Lớn","Nhỏ")'
s['J1'] = 'Gộp ô'; s.merge_cells('J1:L2'); s['J1'].alignment = Alignment(horizontal='center', wrap_text=True); s['J1'].fill = PatternFill('solid', fgColor='FFE6E2DC')
s['J5'].fill = PatternFill('solid', fgColor='FFFFFF00'); s['J5'] = 'ghi chú'; s['J5'].comment = Comment('Ghi chú gốc', 'A')
s['J6'] = 'Liên kết'; s['J6'].hyperlink = 'https://example.com/'
s.conditional_formatting.add('B2:B21', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='D2051E'))
s.conditional_formatting.add('F2:F21', FormulaRule(formula=['$F2="Thiếu"'], fill=PatternFill('solid', bgColor='FFFFC7CE')))
dv = DataValidation(type='list', formula1='"Đủ,Thiếu"'); dv.add('F2:F21'); s.add_data_validation(dv)
s.freeze_panes = 'B2'; s.column_dimensions['A'].width = 22; s.print_title_rows = '1:1'; s.page_setup.orientation = 'landscape'
ch = BarChart(); ch.add_data(Reference(s, min_col=2, min_row=1, max_row=21), titles_from_data=True); s.add_chart(ch, 'N2')
b = io.BytesIO(); PI.new('RGB', (40, 20), '#D2051E').save(b, 'PNG'); png = b.getvalue(); b.seek(0); s.add_image(Image(b), 'N20')
d = wb.create_sheet('Danh mục'); d.append(['Mã', 'Tên']); d.append(['A1', 'Khoan']); d.append(['A2', 'Búa & <đục> "x"']); d.append(['A3', 'Vít']); d['D1'] = 1.5
h = wb.create_sheet('Ẩn'); h['A1'] = 'bí mật'; h.sheet_state = 'hidden'
wb.defined_names['HeSo'] = DefinedName('HeSo', attr_text="'Danh mục'!$D$1")
wb.save(P('goc.xlsx'))
# nhóm công thức dùng chung như Excel ghi (openpyxl không tự tạo)
z = zipfile.ZipFile(P('goc.xlsx')); o = zipfile.ZipFile(P('phuctap.xlsx'), 'w', zipfile.ZIP_DEFLATED)
for n in z.namelist():
    x = z.read(n)
    if n == 'xl/worksheets/sheet1.xml':
        x = x.decode(); x, k = re.subn(r'<f>B2\*C2</f>', '<f t="shared" ref="D2:D21" si="0">B2*C2</f>', x); assert k == 1
        x, k = re.subn(r'<f>B(\d+)\*C\1</f>', '<f t="shared" si="0"/>', x); assert k == 19; x = x.encode()
    o.writestr(n, x)
o.close(); os.remove(P('goc.xlsx'))
# bản thứ hai do LibreOffice xuất: có sẵn kết quả công thức và chuỗi dùng chung
subprocess.run(['soffice', f'-env:UserInstallation=file://{os.path.abspath(out)}/lo0', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', P('lo'), P('phuctap.xlsx')], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=60)
os.replace(P('lo/phuctap.xlsx'), P('libre.xlsx'))

w = docx.Document(); w.add_heading('Biên bản họp', 1)
p = w.add_paragraph('Mở đầu '); r = p.add_run('chữ đậm'); r.bold = True; r = p.add_run(' và đỏ'); r.font.color.rgb = RGBColor(0xD2, 5, 0x1E); r.font.size = Pt(14)
w.add_paragraph('Đoạn sẽ bị tách đôi'); w.add_paragraph('Mục một', style='List Bullet'); w.add_paragraph('Mục hai', style='List Bullet')
tb = w.add_table(2, 2, style='Table Grid')
for i in range(4): tb.cell(i // 2, i % 2).text = f'Ô {i + 1}'
w.add_picture(io.BytesIO(png)); w.add_paragraph('Đoạn cuối, không đụng tới.')
w.sections[0].header.paragraphs[0].text = 'Đầu trang'; w.sections[0].footer.paragraphs[0].text = 'Chân trang'; w.save(P('vanban.docx'))
pp = Presentation(); l = pp.slides.add_slide(pp.slide_layouts[0]); l.shapes.title.text = 'Slide khi mất mạng'; pp.save(P('slide.pptx'))
