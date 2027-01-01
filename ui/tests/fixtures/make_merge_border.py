"""Bảng có ô gộp, viền ghi trên từng ô thành phần như Excel (cạnh dưới của ô gộp nằm ở ô hàng cuối, ô đầu không có)."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Border, Side, PatternFill, Alignment, Font
w = Workbook(); s = w.active; t = Side(style='thin'); fill = PatternFill('solid', fgColor='CCFFFF')
def cell(a, v=None, f=True, **b):
    c = s[a]; c.value = v; c.border = Border(**{k: t for k in b}); c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True); c.font = Font(name='Times New Roman', bold=True)
    if f: c.fill = fill
for col, v in zip('BCD', ['Mức chuyên gia', 'Khối lượng chuyên gia', 'Ngày công']):
    cell(col + '2', v, left=1, right=1, top=1); cell(col + '3', left=1, right=1, bottom=1); s.merge_cells(f'{col}2:{col}3')
    s[col + '2'].border = Border(left=t, right=t, top=t); s[col + '3'].border = Border(left=t, right=t, bottom=t); s[col + '3'].fill = fill
    cell(col + '4', 'BCD'.index(col) + 3, left=1, right=1)  # số thứ tự cột: chỉ dựa vào viền dưới của ô gộp
cell('A2', 'TT', left=1, right=1, top=1); cell('A3', left=1, right=1, bottom=1); cell('A4', 2, left=1, right=1)
cell('E2', 'Đơn giá', left=1, right=1, top=1); cell('E3', 'đồng', left=1, right=1, bottom=1); cell('E4', 6, left=1, right=1)
# ô gộp ngang, phía dưới chỉ một cột có viền; ô gộp dọc, bên phải chỉ một hàng có viền
s.merge_cells('B7:D7'); s['B7'] = 'Gộp ngang'; cell('C8', 'x', False, top=1)
s.merge_cells('B10:B12'); s['B10'] = 'Gộp dọc'; cell('C11', 'y', False, left=1)
for r in (2, 3, 4): s.row_dimensions[r].height = 30
for c in 'ABCDE': s.column_dimensions[c].width = 14
w.save(sys.argv[1])
