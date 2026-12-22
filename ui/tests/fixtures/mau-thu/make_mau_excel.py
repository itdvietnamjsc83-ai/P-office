"""Tệp mẫu Excel vận hành thử: nhiều phông, định dạng số, công thức, gộp ô, định dạng có điều kiện,
cố định ngăn, lọc, xác thực dữ liệu, nhận xét, biểu đồ, thiết lập in, dữ liệu dài.
Chạy: python3 -I make_mau_excel.py <thư-mục-ra>  →  06-bang-tinh.xlsx"""
import sys, os, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.workbook.defined_name import DefinedName

out = sys.argv[1] if len(sys.argv) > 1 else '.'
wb = Workbook()
thin = Side(style='thin', color='000000'); B = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD = PatternFill('solid', fgColor='1F4E79')
FONTS = ['Times New Roman', 'Arial', 'Calibri', 'Tahoma', 'Courier New', 'Cambria', 'Verdana', 'Segoe UI']

# ---- Trang 1: danh mục 300 dòng, mỗi cột một phông, công thức, định dạng số
ws = wb.active; ws.title = 'Danh mục'
ws.merge_cells('A1:J1'); ws['A1'] = 'BẢNG TỔNG HỢP DANH MỤC THIẾT BỊ VÀ KINH PHÍ (MẪU 06)'
ws['A1'].font = Font(name='Times New Roman', size=16, bold=True, color='C00000'); ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[1].height = 32
ws.merge_cells('A2:J2'); ws['A2'] = 'Đơn vị tính: đồng; số liệu thử nghiệm, nhiều phông chữ, nhiều định dạng số'
ws['A2'].font = Font(name='Times New Roman', size=11, italic=True); ws['A2'].alignment = Alignment(horizontal='center')
hdr = ['STT', 'Hạng mục', 'Mô tả chi tiết (xuống dòng)', 'Đơn vị', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Tỷ lệ', 'Ngày giao', 'Ghi chú']
for i, h in enumerate(hdr, 1):
    c = ws.cell(3, i, h); c.font = Font(name='Arial', size=10, bold=True, color='FFFFFF'); c.fill = HEAD; c.border = B
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[3].height = 30
widths = [6, 34, 42, 9, 10, 14, 17, 9, 12, 24]
for i, w in enumerate(widths): ws.column_dimensions[chr(65 + i)].width = w
N = 300
for r in range(N):
    R = r + 4; f = FONTS[r % len(FONTS)]
    long = r % 7 == 0
    vals = [r + 1, f'Hạng mục số {r + 1} – thiết bị {"phần mềm nền tảng dùng chung" if long else "mạng"}',
            ('Mô tả kỹ thuật chi tiết: cấu hình, bảo hành, lắp đặt, đào tạo; ' * (3 if long else 1)).strip(),
            ['Bộ', 'Gói', 'Cái', 'Hệ thống'][r % 4], (r % 9) + 1, 1250000 + r * 37500, None, None,
            datetime.date(2027, 1 + r % 12, 1 + r % 28), 'Ưu tiên' if r % 5 == 0 else '']
    for i, v in enumerate(vals, 1):
        c = ws.cell(R, i, v); c.border = B; c.font = Font(name=f, size=10 + (r % 3))
    ws.cell(R, 7, f'=E{R}*F{R}'); ws.cell(R, 8, f'=G{R}/$G${N + 4}')
    ws.cell(R, 3).alignment = Alignment(wrap_text=True, vertical='top')
    ws.cell(R, 2).alignment = Alignment(vertical='top')
    ws.cell(R, 1).alignment = Alignment(horizontal='center', vertical='top')
    ws.cell(R, 6).number_format = '#,##0'; ws.cell(R, 7).number_format = '#,##0'; ws.cell(R, 8).number_format = '0.00%'
    ws.cell(R, 9).number_format = 'dd/mm/yyyy'
T = N + 4
ws.cell(T, 2, 'TỔNG CỘNG').font = Font(name='Times New Roman', bold=True, size=12)
ws.cell(T, 5, f'=SUM(E4:E{T - 1})'); ws.cell(T, 7, f'=SUM(G4:G{T - 1})'); ws.cell(T, 8, f'=SUM(H4:H{T - 1})')
for i in range(1, 11):
    c = ws.cell(T, i); c.border = B; c.fill = PatternFill('solid', fgColor='FFF2CC'); c.font = Font(name='Times New Roman', bold=True, size=12)
ws.cell(T, 7).number_format = '#,##0'; ws.cell(T, 8).number_format = '0%'
ws.cell(T + 1, 2, 'Bằng chữ (văn bản dài tràn sang các ô trống bên phải): Một trăm hai mươi ba tỷ bốn trăm năm mươi sáu triệu đồng chẵn')
ws.cell(T + 2, 2, 'Trung bình đơn giá'); ws.cell(T + 2, 6, f'=ROUND(AVERAGE(F4:F{T - 1}),0)'); ws.cell(T + 2, 6).number_format = '#,##0'
ws.cell(T + 3, 2, 'Lớn nhất / nhỏ nhất'); ws.cell(T + 3, 6, f'=MAX(F4:F{T - 1})'); ws.cell(T + 3, 7, f'=MIN(F4:F{T - 1})')
ws.cell(T + 4, 2, 'Số hạng mục "Ưu tiên"'); ws.cell(T + 4, 5, f'=COUNTIF(J4:J{T - 1},"Ưu tiên")')
ws.cell(T + 5, 2, 'Tra cứu đơn giá hạng mục 10'); ws.cell(T + 5, 6, f'=VLOOKUP(10,A4:G{T - 1},6,FALSE)')
ws.cell(T + 6, 2, 'Điều kiện IF'); ws.cell(T + 6, 5, f'=IF(G{T}>1000000000,"Trên 1 tỷ","Dưới 1 tỷ")')
ws.cell(T + 7, 2, 'Văn bản TEXT'); ws.cell(T + 7, 5, f'=TEXT(I4,"dd/mm/yyyy")&" – "&UPPER(D4)')
ws.cell(T + 8, 2, 'SUMIF theo đơn vị Bộ'); ws.cell(T + 8, 7, f'=SUMIF(D4:D{T - 1},"Bộ",G4:G{T - 1})'); ws.cell(T + 8, 7).number_format = '#,##0'
ws.freeze_panes = 'C4'
ws.auto_filter.ref = f'A3:J{T - 1}'
ws.conditional_formatting.add(f'G4:G{T - 1}', DataBarRule(start_type='min', end_type='max', color='5B9BD5'))
ws.conditional_formatting.add(f'E4:E{T - 1}', ColorScaleRule(start_type='min', start_color='F8696B', mid_type='percentile', mid_value=50, mid_color='FFEB84', end_type='max', end_color='63BE7B'))
ws.conditional_formatting.add(f'F4:F{T - 1}', CellIsRule(operator='greaterThan', formula=['10000000'], fill=PatternFill('solid', bgColor='FFC7CE'), font=Font(color='9C0006')))
ws.conditional_formatting.add(f'J4:J{T - 1}', FormulaRule(formula=['$J4="Ưu tiên"'], font=Font(bold=True, color='0070C0')))
dv = DataValidation(type='list', formula1='"Bộ,Gói,Cái,Hệ thống"', allow_blank=True); ws.add_data_validation(dv); dv.add(f'D4:D{T - 1}')
ws['B4'].comment = Comment('Nhận xét thử: kiểm tra cấu hình với nhà cung cấp.', 'Người thử')
ws['G10'].comment = Comment('Thành tiền = Số lượng × Đơn giá', 'Người thử')
ws.row_dimensions[20].hidden = True; ws.column_dimensions['H'].hidden = False
ws.print_title_rows = '3:3'
ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.oddHeader.center.text = '&"Times New Roman,Bold"BẢNG TỔNG HỢP'; ws.oddFooter.center.text = 'Trang &P / &N'
wb.defined_names['TongTien'] = DefinedName('TongTien', attr_text=f"'Danh mục'!$G${T}")

# ---- Trang 2: định dạng số, căn lề, xoay chữ, viền, tham chiếu sang trang 1
w2 = wb.create_sheet('Định dạng')
w2.column_dimensions['A'].width = 34; w2.column_dimensions['B'].width = 22; w2.column_dimensions['C'].width = 30
rows = [
    ('Số nguyên phân cách nghìn', 1234567, '#,##0'), ('Hai chữ số thập phân', 1234.5, '#,##0.00'),
    ('Âm trong ngoặc đỏ', -98765, '#,##0;[Red](#,##0)'), ('Phần trăm', 0.1234, '0.0%'),
    ('Tiền tệ đồng', 2500000, '#,##0 "đ"'), ('Kế toán', 1500000, '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-'),
    ('Ngày dd/mm/yyyy', datetime.date(2026, 12, 22), 'dd/mm/yyyy'), ('Ngày giờ', datetime.datetime(2026, 12, 22, 14, 30), 'dd/mm/yyyy hh:mm'),
    ('Giờ', datetime.time(8, 45), 'hh:mm:ss'), ('Khoa học', 0.000123456, '0.00E+00'), ('Phân số', 0.75, '# ?/?'),
    ('Văn bản giữ số 0 đầu', '0012345', '@'), ('Số rất dài', 123456789012345, '0'), ('Tổng tiền từ trang 1', "=TongTien", '#,##0'),
    ('Tham chiếu chéo trang', "='Danh mục'!E" + str(T), '#,##0'),
]
for i, (lab, v, fmt) in enumerate(rows, 1):
    w2.cell(i, 1, lab).font = Font(name='Calibri', size=11); c = w2.cell(i, 2, v); c.number_format = fmt; c.border = B
al = [('Căn trái', 'left'), ('Căn giữa', 'center'), ('Căn phải', 'right'), ('Căn đều', 'justify')]
for i, (lab, h) in enumerate(al):
    c = w2.cell(i + 1, 3, lab + ' – chữ thử nghiệm'); c.alignment = Alignment(horizontal=h); c.border = B
c = w2.cell(6, 3, 'Xoay 45°'); c.alignment = Alignment(text_rotation=45, horizontal='center')
c = w2.cell(7, 3, 'Chữ dọc'); c.alignment = Alignment(text_rotation=90); w2.row_dimensions[7].height = 60
c = w2.cell(8, 3, 'Thụt lề 2'); c.alignment = Alignment(indent=2)
c = w2.cell(9, 3, 'Thu nhỏ cho vừa ô – chuỗi rất dài cần co lại'); c.alignment = Alignment(shrink_to_fit=True)
c = w2.cell(10, 3, 'Xuống dòng tự động khi chữ dài hơn bề rộng cột'); c.alignment = Alignment(wrap_text=True, vertical='center')
w2.merge_cells('C12:C15'); w2['C12'] = 'Ô gộp dọc căn giữa'; w2['C12'].alignment = Alignment(horizontal='center', vertical='center'); w2['C12'].fill = PatternFill('solid', fgColor='E2EFDA')
styles = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair', 'mediumDashed']
for i, s in enumerate(styles):
    sd = Side(style=s, color=['000000', 'C00000', '0070C0', '00B050'][i % 4]); c = w2.cell(18 + i, 3, 'Viền ' + s)
    c.border = Border(left=sd, right=sd, top=sd, bottom=sd)
for i, f in enumerate(FONTS):
    c = w2.cell(18 + i, 1, f'{f}: Tiếng Việt ĐƯỜNG ĐI Ơ Ư ỹ 0123'); c.font = Font(name=f, size=11 + i, bold=i % 2 == 0, italic=i % 3 == 0, underline='single' if i == 4 else None, strike=i == 5, color=['000000', 'C00000', '0070C0', '7030A0'][i % 4])
w2.cell(28, 1, 'Chỉ số trên x²').font = Font(vertAlign='superscript')

# ---- Trang 3: số liệu theo tháng + biểu đồ
w3 = wb.create_sheet('Biểu đồ')
w3.append(['Tháng', 'Kế hoạch', 'Thực hiện', 'Lũy kế'])
for m in range(1, 13):
    w3.append([f'T{m}', 100 + m * 12, 90 + m * 14 - (m % 3) * 8, None]); w3.cell(m + 1, 4, f'=SUM($C$2:C{m + 1})')
for c in w3[1]: c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='DDEBF7')
bar = BarChart(); bar.title = 'Kế hoạch và thực hiện'; bar.y_axis.title = 'Tỷ đồng'
bar.add_data(Reference(w3, min_col=2, min_row=1, max_col=3, max_row=13), titles_from_data=True); bar.set_categories(Reference(w3, min_col=1, min_row=2, max_row=13))
w3.add_chart(bar, 'F2')
ln = LineChart(); ln.title = 'Lũy kế thực hiện'; ln.add_data(Reference(w3, min_col=4, min_row=1, max_row=13), titles_from_data=True); ln.set_categories(Reference(w3, min_col=1, min_row=2, max_row=13))
w3.add_chart(ln, 'F18')
pie = PieChart(); pie.title = 'Cơ cấu quý I'; pie.add_data(Reference(w3, min_col=3, min_row=1, max_row=4), titles_from_data=True); pie.set_categories(Reference(w3, min_col=1, min_row=2, max_row=4))
w3.add_chart(pie, 'O2')

# ---- Trang 4: trang trống được bảo vệ + trang ẩn
w4 = wb.create_sheet('Bảo vệ'); w4['A1'] = 'Trang được bảo vệ – gõ vào sẽ bị chặn'; w4.protection.sheet = True
w5 = wb.create_sheet('Ẩn'); w5['A1'] = 'Trang ẩn'; w5.sheet_state = 'hidden'
os.makedirs(out, exist_ok=True)
wb.save(os.path.join(out, '06-bang-tinh.xlsx')); print('ok', os.path.join(out, '06-bang-tinh.xlsx'))
