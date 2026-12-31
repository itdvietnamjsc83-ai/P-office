# Sổ Excel mới (phông Normal là Aptos Narrow), tiêu đề đậm vừa khít cột 13,36, vùng in tới AH, ngắt trang tay, xem ở Xem ngắt trang.
import sys, openpyxl
from openpyxl.styles import Font, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.pagebreak import Break, ColBreak
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Rút vốn'
wb._fonts[0] = Font(name='Aptos Narrow', size=11); wb._named_styles['Normal'].font = Font(name='Aptos Narrow', size=11)
k = Side(style='thin')
for c in range(1, 16):
    ws.column_dimensions[L(c)].width = 13.36
    for r in range(5, 16):
        x = ws.cell(r, c, f'Số tiền rút lần {c}' if r == 5 else r * c * 1000); x.font = Font(name='Aptos Narrow', size=11, bold=r == 5); x.border = Border(k, k, k, k)
ws.print_area = 'A1:O15'; ws.page_setup.orientation = 'landscape'; ws.sheet_view.view = 'pageBreakPreview'
ws.row_breaks.append(Break(id=10))
wb.save(sys.argv[1])
