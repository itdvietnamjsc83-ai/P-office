"""Bảng Định dạng như bảng có nét kẻ ở mọi cạnh (Trung bình 24), hàng tiêu đề tự kẻ viền đen; nội dung tự soạn."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Border, Side, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
wb = Workbook(); ws = wb.active; ws.title = 'Bang ke'
k = Side(style='thin', color='000000')
for c, t in enumerate(['STT', 'Ten hang', 'So luong', 'Ghi chu'], 2):
    x = ws.cell(3, c, t); x.border = Border(left=k, right=k, top=k, bottom=k); x.fill = PatternFill('solid', fgColor='B4C7E7')
for r in range(4, 12):
    ws.cell(r, 2, r - 3)
ws.add_table(Table(displayName='BangKe', ref='B3:E11', tableStyleInfo=TableStyleInfo(name='TableStyleMedium24', showRowStripes=True)))
wb.save(sys.argv[1])
