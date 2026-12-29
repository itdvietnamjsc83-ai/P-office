"""Sổ thử viền khi in: mỗi trang tính một kiểu trang; ô ghi địa chỉ của chính nó. Ghi kèm JSON các cạnh viền phải có (kịch bản sheet-print-borders)."""
import json, sys
from copy import copy
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.properties import PageSetupProperties
wb = Workbook(); wb.remove(wb.active); spec = {}
def sheet(name, nr, nc, inner='thin', outer='thin', r0=2, c0=1, widths=None, merges=(), fill=None, own=True):
    """own=False: viền phải và dưới ghi ở ô bên cạnh nằm ngoài bảng (viền trái, trên của ô đó)"""
    ws = wb.create_sheet(name); ws.sheet_view.showGridLines = False; ws.page_setup.paperSize = 9; ws.page_margins.left = ws.page_margins.right = 0.5; H, V = {}, {}
    r1, c1 = r0 + nr - 1, c0 + nc - 1
    for c in range(c0, c1 + 1): ws.column_dimensions[L(c)].width = (widths or [13] * nc)[c - c0]
    def cell(r, c): return ws.cell(r, c)
    def add(r, c, **k):
        b = cell(r, c).border; d = {s: getattr(b, s) for s in ('left', 'right', 'top', 'bottom')}
        d.update({s: Side(style=v, color='000000') for s, v in k.items()}); cell(r, c).border = Border(**d)
    inside = lambda r, c, m: m[0] <= r <= m[2] and m[1] <= c <= m[3]
    for r in range(r0, r1 + 1):
        ws.row_dimensions[r].height = 18
        for c in range(c0, c1 + 1):
            x = cell(r, c); x.value = f'{L(c)}{r}'; x.alignment = Alignment(horizontal='left', vertical='center')
            if fill and (r - r0) % 2 == 0: x.fill = PatternFill('solid', fgColor=fill)
            m = next((m for m in merges if inside(r, c, m)), None)
            right = outer if c == c1 else inner; bottom = outer if r == r1 else inner
            if c == c0: add(r, c, left=outer); V[f'{r},{c - 1}'] = outer
            if r == r0: add(r, c, top=outer); H[f'{r - 1},{c}'] = outer
            if not (m and c < m[3]):
                if own or c < c1: add(r, c, right=right)
                else: add(r, c + 1, left=right)
                V[f'{r},{c}'] = right
            if not (m and r < m[2]):
                if own or r < r1: add(r, c, bottom=bottom)
                else: add(r + 1, c, top=bottom)
                H[f'{r},{c}'] = bottom
    for m in merges:
        for r in range(m[0], m[2] + 1):
            for c in range(m[1], m[3] + 1):
                if (r, c) != (m[0], m[1]): cell(r, c).value = None
        keep = {(r, c): copy(cell(r, c).border) for r in range(m[0], m[2] + 1) for c in range(m[1], m[3] + 1)}
        ws.merge_cells(start_row=m[0], start_column=m[1], end_row=m[2], end_column=m[3])
        for (r, c), b in keep.items(): cell(r, c).border = b
    spec[name] = {'H': H, 'V': V, 'merges': [list(m) for m in merges]}
    return ws
def fit(ws, w=1, h=0): ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True); ws.page_setup.fitToWidth = w; ws.page_setup.fitToHeight = h
fit(sheet('Vừa ngang', 8, 6, widths=[20] * 6))
fit(sheet('Thu nhỏ', 10, 12, widths=[16] * 12))
sheet('Cỡ thật', 6, 5)
ws = sheet('Viền đậm', 6, 5, outer='medium'); fit(ws); ws.print_area = 'A2:E7'
ws = sheet('Viền dày', 6, 6, outer='thick', widths=[18] * 6); fit(ws); ws.print_area = 'A2:F7'
ws = sheet('Lề 0', 6, 6, widths=[18] * 6); fit(ws); ws.page_margins.left = ws.page_margins.right = ws.page_margins.top = ws.page_margins.bottom = 0
ws = sheet('Trang ngang', 6, 9, widths=[18] * 9); ws.page_setup.orientation = 'landscape'; fit(ws)
ws = sheet('Căn giữa', 6, 5); ws.print_options.horizontalCentered = True
sheet('Ô gộp', 8, 6, merges=[(2, 1, 2, 6), (4, 5, 6, 6), (8, 1, 9, 2)], outer='medium')
ws = sheet('Viền ô ngoài', 6, 6, own=False, widths=[18] * 6); fit(ws); ws.print_area = 'A2:F7'
ws = sheet('Nhiều trang', 70, 9, widths=[14] * 9, r0=1); ws.print_title_rows = '1:1'
ws = sheet('Hai vùng in', 12, 5); ws.print_area = 'A2:E5,A8:E13'
ws = sheet('Tô nền', 8, 6, fill='DDEBF7', widths=[20] * 6); fit(ws)
for st in ('double', 'dashed', 'dotted', 'hair', 'mediumDashed'): fit(sheet('Nét ' + st, 5, 6, inner=st, outer=st, widths=[20] * 6))
wb.save(sys.argv[1]); json.dump(spec, open(sys.argv[2], 'w'), ensure_ascii=False)
