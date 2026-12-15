# Sinh tệp mẫu XLSX để kiểm thử bộ đọc/ghi của P.Office Sheet (chạy: python3 -I make_xlsx.py)
import datetime, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, DataBarRule, ColorScaleRule
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference
from openpyxl.workbook.defined_name import DefinedName

here = os.path.dirname(os.path.abspath(__file__))
wb = Workbook()
ws = wb.active
ws.title = 'Dữ liệu'
ws.append(['Hạng mục', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Ngày', 'OK', 'Ghi chú'])
rows = [('Máy tính', 2, 15000000), ('Máy in', 1, 4500000), ('Màn hình', 3, 3200000), ('Chuột', 5, 250000)]
for i, (n, q, p) in enumerate(rows, start=2):
    ws.cell(i, 1, n); ws.cell(i, 2, q); ws.cell(i, 3, p)
    ws.cell(i, 4, f'=B{i}*C{i}'); ws.cell(i, 5, datetime.date(2026, 12, 10 + i)); ws.cell(i, 6, i % 2 == 0)
    ws.cell(i, 3).number_format = '#,##0'; ws.cell(i, 4).number_format = '#,##0.00'; ws.cell(i, 5).number_format = 'dd/mm/yyyy'
ws['A7'] = 'Tổng'; ws['D7'] = '=SUM(D2:D5)'; ws['D7'].number_format = '#,##0'
ws['B8'] = '=SUMIF(A2:A5,"Máy*",B2:B5)'; ws['C8'] = 0.125; ws['C8'].number_format = '0.0%'
ws['E8'] = '=XLOOKUP("Chuột",A2:A5,C2:C5)'; ws['F8'] = '=UNSUPPORTEDFN(1)'; ws['G8'] = '=1/0'
hdr = Font(bold=True, color='FFFFFF', name='Arial', size=12)
fill = PatternFill('solid', fgColor='0F766E')
thin = Side(style='thin'); thick = Side(style='medium'); dbl = Side(style='double')
for c in range(1, 8):
    cell = ws.cell(1, c); cell.font = hdr; cell.fill = fill; cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = Border(left=thin, right=thin, top=thick, bottom=dbl)
ws['A7'].font = Font(italic=True, underline='single', color='C00000')
ws['A9'] = 'Ô gộp A9:C10'; ws.merge_cells('A9:C10'); ws['A9'].alignment = Alignment(horizontal='center', vertical='center')
ws['A11'] = "Chữ dài cần xuống dòng trong ô này để kiểm tra wrap"; ws['A11'].alignment = Alignment(wrap_text=True, indent=1)
ws['B11'] = '=HYPERLINK("https://example.com","Trang")'
ws['C11'].hyperlink = 'https://example.com/x'; ws['C11'].value = 'Liên kết ngoài'
ws['D11'].hyperlink = "#'Tổng hợp'!A1"; ws['D11'].value = 'Liên kết trong'
ws['A1'].comment = Comment('Đây là ghi chú đầu bảng', 'Dũng')
ws.column_dimensions['A'].width = 24; ws.column_dimensions['C'].width = 14; ws.column_dimensions['G'].hidden = True
ws.row_dimensions[1].height = 30; ws.row_dimensions[12].hidden = True
ws.freeze_panes = 'B2'
ws.auto_filter.ref = 'A1:G5'
ws.conditional_formatting.add('D2:D5', CellIsRule(operator='greaterThan', formula=['5000000'], fill=PatternFill('solid', fgColor='FFC7CE')))
ws.conditional_formatting.add('B2:B5', DataBarRule(start_type='min', end_type='max', color='638EC6'))
ws.conditional_formatting.add('C2:C5', ColorScaleRule(start_type='min', start_color='F8696B', end_type='max', end_color='63BE7B'))
dv = DataValidation(type='list', formula1='"Có,Không,Chưa rõ"', allow_blank=True); dv.add('F2:F5'); ws.add_data_validation(dv)
dv2 = DataValidation(type='whole', operator='between', formula1='1', formula2='100'); dv2.add('B2:B5'); ws.add_data_validation(dv2)
ws.protection.sheet = True
ws.sheet_properties.tabColor = '9D174D'
ws.print_area = 'A1:G12'; ws.print_title_rows = '1:1'
ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_options.gridLines = True; ws.print_options.horizontalCentered = True
ws.oddHeader.center.text = '&A'; ws.oddFooter.center.text = 'Trang &P / &N'
ws.row_dimensions.group(14, 16, hidden=False)
ws.column_dimensions.group('H', 'I', hidden=False)
for r in range(14, 17): ws.cell(r, 1, f'Chi tiết {r}')
ws['A17'] = 'Tổng nhóm'; ws['B17'] = '=SUM(B14:B16)'
# bảng và biểu đồ ở trang 2
ws2 = wb.create_sheet('Tổng hợp')
ws2.append(['Tháng', 'Doanh thu', 'Chi phí'])
for m in range(1, 7): ws2.append([f'Tháng {m}', 1000 + m * 137, 800 + m * 91])
tab = Table(displayName='BangDoanhThu', ref='A1:C7'); tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium9', showRowStripes=True); ws2.add_table(tab)
chart = BarChart(); chart.title = 'Doanh thu'; chart.add_data(Reference(ws2, min_col=2, min_row=1, max_row=7), titles_from_data=True); chart.set_categories(Reference(ws2, min_col=1, min_row=2, max_row=7)); ws2.add_chart(chart, 'E2')
ws2['E12'] = '=SUM(BangDoanhThu[Doanh thu])'
ws3 = wb.create_sheet('Ẩn'); ws3['A1'] = 'trang ẩn'; ws3.sheet_state = 'hidden'
wb.defined_names['Don_gia'] = DefinedName('Don_gia', attr_text="'Dữ liệu'!$C$2:$C$5")
ws2['F12'] = '=SUM(Don_gia)'
wb.active = 1
wb.save(os.path.join(here, 'sample1.xlsx'))
print('wrote sample1.xlsx')
