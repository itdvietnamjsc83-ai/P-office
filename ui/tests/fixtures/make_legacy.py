"""Tệp Office 97–2003 cho kiểm thử bộ đọc .xls/.doc/.ppt: dựng bằng openpyxl/python-docx/python-pptx rồi LibreOffice lưu sang định dạng cũ.
Chạy: python3 make_legacy.py (cần soffice). Kết quả: legacy/sample.xls (… .doc, .ppt)."""
import os, subprocess, tempfile, shutil
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

here = os.path.dirname(os.path.abspath(__file__)); out = os.path.join(here, 'legacy'); os.makedirs(out, exist_ok=True)
tmp = tempfile.mkdtemp()

wb = Workbook(); ws = wb.active; ws.title = 'Tổng hợp'
ws['A1'] = 'BẢNG DỰ TOÁN'; ws['A1'].font = Font(name='Times New Roman', size=14, bold=True, color='C00000'); ws.merge_cells('A1:D1')
ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
thin = Side(style='thin'); bd = Border(left=thin, right=thin, top=thin, bottom=thin)
for i, h in enumerate(['STT', 'Nội dung', 'Số lượng', 'Thành tiền']):
    c = ws.cell(row=3, column=i + 1, value=h); c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='D9D9D9'); c.border = bd
for r in range(4, 14):
    ws.cell(row=r, column=1, value=r - 3); ws.cell(row=r, column=2, value=f'Hạng mục {r - 3}'); ws.cell(row=r, column=3, value=(r - 3) * 1.5)
    ws.cell(row=r, column=4, value=f'=C{r}*\'Đơn giá\'!$B$2')
    for c in range(1, 5): ws.cell(row=r, column=c).border = bd
ws['C14'] = 'Tổng'; ws['D14'] = '=SUM(D4:D13)'; ws['D14'].number_format = '#,##0'
ws['E4'] = '=IF(D4>100,"Lớn","Nhỏ")'; ws['E5'] = '=ROUND(D5/3,2)'; ws['E6'] = '=VLOOKUP(2,A4:D13,4,FALSE)'; ws['E7'] = '=CONCATENATE(B4," - ",B5)'
ws['E8'] = '=SUMIF(C4:C13,">5",D4:D13)'; ws['E9'] = '=COUNTIF(C4:C13,">5")'; ws['E10'] = '=Tong_cong*2'
ws.column_dimensions['B'].width = 30; ws.row_dimensions[1].height = 30; ws.freeze_panes = 'B4'
ws2 = wb.create_sheet('Đơn giá'); ws2['A2'] = 'Đơn giá'; ws2['B2'] = 1250000
from openpyxl.workbook.defined_name import DefinedName
wb.defined_names['Tong_cong'] = DefinedName('Tong_cong', attr_text="'Tổng hợp'!$D$14")
p = os.path.join(tmp, 'sample.xlsx'); wb.save(p)

for src, fmt in [(p, 'xls')]:
    subprocess.run(['soffice', '--headless', '--convert-to', fmt, '--outdir', out, src], check=True, capture_output=True, timeout=180)
shutil.rmtree(tmp)
print('ok', os.listdir(out))
