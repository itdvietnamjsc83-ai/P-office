"""Bảng báo giá tự dựng: Alt+Enter trong ô gộp, viền ngoài sát vùng in, chữ tràn, thụt lề, xoay… (kịch bản sheet-print-same)."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
wb = Workbook(); ws = wb.active; ws.title = 'Báo giá'
thin, med = Side(style='thin', color='000000'), Side(style='medium', color='000000')
F = lambda **k: Font(name='Arial', size=k.pop('size', 12), **k)
def put(a, v, font=None, **al):
    c = ws[a]; c.value = v; c.font = font or F(); c.alignment = Alignment(**al); return c
for c, w in zip('ABCDEF', (6, 30, 9, 11, 14, 17)): ws.column_dimensions[c].width = w
ws.merge_cells('A1:F1'); put('A1', 'CÔNG TY CỔ PHẦN THƯƠNG MẠI VÀ DỊCH VỤ MẪU\nBÁO GIÁ THIẾT BỊ', F(b=True, size=14), horizontal='center', vertical='center', wrap_text=True); ws.row_dimensions[1].height = 42
ws.merge_cells('A2:F2'); put('A2', 'Kính gửi: Quý khách hàng, công ty chúng tôi xin gửi tới Quý khách bảng chào giá thiết bị và dịch vụ kèm theo (Phần thiết bị) để xin ý kiến của đơn vị trước khi triển khai', horizontal='left', vertical='top', wrap_text=True); ws.row_dimensions[2].height = 48
put('F3', 'Đơn vị tính: VNĐ', F(i=True, color='1F497D'), horizontal='right')
for i, h in enumerate(('TT', 'Nội dung', 'ĐVT', 'Số lượng', 'Đơn giá', 'Thành tiền')): put(f'{L(i+1)}4', h, F(b=True), horizontal='center', vertical='center', wrap_text=True)
ws.row_dimensions[4].height = 34
rows = [(1, 'Thiết bị chuyển mạch 24 cổng, tốc độ 1 Gb/s, kèm phụ kiện lắp đặt', 'Bộ', 2, 12500000), (2, 'Dây nhảy quang\n(loại 3 m)', 'Sợi', 24, 85000), (3, 'Công lắp đặt', 'Gói', 1, 3500000)]
for k, (a, b, c, d, e) in enumerate(rows):
    r = 5 + k
    put(f'A{r}', a, horizontal='center', vertical='center'); put(f'B{r}', b, vertical='center', wrap_text=True); put(f'C{r}', c, horizontal='center', vertical='center')
    put(f'D{r}', d, vertical='center'); put(f'E{r}', e, vertical='center').number_format = '#,##0'; put(f'F{r}', f'=D{r}*E{r}', vertical='center').number_format = '#,##0'
for r in range(4, 8):
    for c in range(1, 7): ws.cell(r, c).border = Border(top=thin, bottom=thin, left=thin, right=thin)
ws.merge_cells('A8:E8'); put('A8', 'Tổng cộng', F(b=True), horizontal='center', vertical='center'); put('F8', '=SUM(F5:F7)', F(b=True)).number_format = '#,##0'
for c in range(1, 7): ws.cell(8, c).border = Border(top=thin, bottom=med, left=thin, right=thin)
put('A10', 'Ghi chú:', F(b=True, i=True, u='single'))
put('A11', 'Đơn giá trên đã bao gồm thuế GTGT 8% và các chi phí có liên quan.')
put('A12', 'Báo giá có hiệu lực 90 ngày kể từ ngày báo giá.', indent=1)
ws.merge_cells('C14:F14'); put('C14', 'Hà Nội, ngày 08 tháng 7 năm 2026', horizontal='center')
ws.merge_cells('C15:F15'); put('C15', 'CÔNG TY CỔ PHẦN THƯƠNG MẠI\nDỊCH VỤ MẪU', F(b=True), horizontal='center', vertical='center', wrap_text=True); ws.row_dimensions[15].height = 34
put('B17', 'Chữ căn giữa dài hơn bề rộng của cột chứa nó', horizontal='center'); put('F18', 'Chữ căn phải tràn sang các cột bên trái', horizontal='right')
for c in 'CDEF': ws[f'{c}19'].alignment = Alignment(horizontal='centerContinuous')
put('C19', 'Căn giữa qua vùng chọn', horizontal='centerContinuous')
put('A20', True); put('B20', 'Chỉ một dòng, hàng cao'); ws.row_dimensions[20].height = 40
ws.merge_cells('C22:F22'); put('C22', 'CÔNG TY CỔ PHẦN MẪU', F(b=True), horizontal='center', vertical='center', wrap_text=True, indent=6); put('C23', 'Giữa', horizontal='center', indent=3) # Excel bỏ qua mức thụt khi căn giữa
ws.merge_cells('C24:F24'); put('C24', 'CÔNG TY CỔ PHẦN THƯƠNG MẠI VÀ PHÁT TRIỂN HẠ TẦNG VIỄN THÔNG MẪU', F(b=True), horizontal='center', vertical='center', wrap_text=True); ws.row_dimensions[24].height = 48 # tự xuống dòng
put('B25', 'Đoạn căn đều hai bên của ô, chữ tự xuống dòng nhiều lần để so chỗ ngắt', horizontal='justify', vertical='top', wrap_text=True)
ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_margins.left = ws.page_margins.right = 0.5; ws.sheet_view.showGridLines = False
if len(sys.argv) > 2: # hàng không ghi chiều cao
    for r in (2, 15): del ws.row_dimensions[r]
wb.save(sys.argv[1])
