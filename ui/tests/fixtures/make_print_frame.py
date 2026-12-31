# Trang tính nhiều cột, có vùng in, cột ẩn, cố định ngăn, khóa trang: khung xanh ở Xem ngắt trang phải trùng mép ô.
import sys, openpyxl
from openpyxl.utils import get_column_letter as L
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Lương'
W = [9.57, 3.86, 13.14, 5.43, 8.71, 4.29, 11.3]
for c in range(1, 34): ws.column_dimensions[L(c)].width = W[c % 7]
for c in ('D', 'H'): ws.column_dimensions[c].hidden = True
for r in range(3, 20):
    for c in range(1, 28): ws.cell(r, c, r * c * 100)
ws.print_area = 'A1:Z30'; ws.freeze_panes = 'C5'; ws.sheet_view.view = 'pageBreakPreview'
if len(sys.argv) > 2: ws.protection.sheet = True
wb.save(sys.argv[1])
