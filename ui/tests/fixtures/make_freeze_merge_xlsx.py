"""Sổ kiểu dự toán: cố định 5 hàng × 3 cột, tiêu đề gộp A1:H1 / A2:H2 vắt qua đường cố định cột, các ô gộp B47:G47…B50:G50
phía dưới, vùng in A1:H37, chữ dài ở cột B (ngăn cố định). Góp ý 18/12/2026 12:34–12:44.
Dùng: python3 make_freeze_merge_xlsx.py out.xlsx"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
wb = Workbook(); ws = wb.active; ws.title = 'Tổng hợp'
ws['A1'] = 'TỔNG DỰ TOÁN'; ws.merge_cells('A1:H1'); ws['A1'].alignment = Alignment(horizontal='center'); ws['A1'].font = Font(bold=True, size=16)
ws['A2'] = 'Dự án: Đầu tư nền tảng phát triển hệ thống ứng dụng quản lý điều hành phục vụ chuyển đổi số'; ws.merge_cells('A2:H2'); ws['A2'].alignment = Alignment(horizontal='center')
for c, t in zip('ABCDEFGH', ['TT', 'Khoản mục', 'Diễn giải', 'Trước VAT', 'VAT', 'Thuế', 'Thành tiền', 'Ghi chú']):
    ws[c + '5'] = t; ws[c + '5'].font = Font(bold=True); ws[c + '5'].fill = PatternFill('solid', fgColor='FFFF00')
for r in range(6, 60):
    ws[f'A{r}'] = r - 5; ws[f'B{r}'] = f'Khoản mục {r - 5}'; ws[f'D{r}'] = (r - 5) * 1000; ws[f'G{r}'] = f'=D{r}*1.1'
for r in range(47, 51):
    ws[f'B{r}'] = None; ws[f'D{r}'] = None; ws[f'G{r}'] = None; ws.merge_cells(f'B{r}:G{r}')
    ws[f'B{r}'] = f'Ghi chú gộp {r}'; ws[f'B{r}'].fill = PatternFill('solid', fgColor='D9D9D9')
ws['A3'] = 'Số, ngày báo giá: 123/BG ngày 10/12/2026'  # ngăn cố định cả hàng và cột: chữ tràn sang B3, C3
ws['D3'] = 'Đơn vị tính tiền: đồng – chữ tràn sang các ô trống bên phải'  # hàng cố định, cột cuộn
ws['B39'] = 'Tổng các khoản mục theo báo giá (không gồm dự phòng) – chữ dài tràn sang phải'
for c, w in zip('ABCDEFGHIJKLMNOP', [6, 34, 22, 18, 10, 16, 20, 40] + [16] * 8):
    ws.column_dimensions[c].width = w
ws.freeze_panes = 'D6'
ws.print_area = 'A1:H37'
wb.save(sys.argv[1])
