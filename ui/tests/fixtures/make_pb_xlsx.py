"""Sổ có phông mặc định Times New Roman 13, hàng không đặt chiều cao, ô xuống dòng nhiều dòng, vùng in A1:H60 –
như bảng tổng mức đầu tư của người dùng (góp ý 11:42 18/12/2026: đường vùng in lệch giữa ô)."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
wb = Workbook()
ws = wb.active
ws.title = 'TMDT'
wb._fonts[0] = Font(name='Times New Roman', size=13)  # phông mặc định của sổ
thin = Side(style='thin')
for c, w in zip('ABCDEFGH', [6, 40, 22, 18, 8, 18, 20, 30]):
    ws.column_dimensions[c].width = w
for r in range(1, 61):
    for c in range(1, 9):
        cell = ws.cell(r, c, value=(f'Nội dung dài hàng {r} cần xuống dòng nhiều lần để hàng cao lên như tệp thật' if c == 2 and r % 4 == 0 else r * 1000 + c))
        cell.font = Font(name='Times New Roman', size=13, bold=(r % 10 == 0))
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        if c == 2: cell.alignment = Alignment(wrap_text=True, vertical='center')
ws.print_area = 'A1:H60'
wb.save(sys.argv[1])
