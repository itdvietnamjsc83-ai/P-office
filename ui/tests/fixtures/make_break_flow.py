"""Sổ như soạn bằng Excel để thử ngắt trang: ngắt thủ công kết hợp Vừa chiều rộng, chiều cao, hàng cột ẩn, hai vùng in, sang ngang trước, ô gộp vắt trang (kịch bản sheet-break-flow)."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.pagebreak import Break, ColBreak
from openpyxl.worksheet.properties import PageSetupProperties
wb=Workbook(); wb.remove(wb.active); s=Side(style='thin')
def sh(n,nr,nc,w=10,h=18):
    ws=wb.create_sheet(n); ws.page_setup.paperSize=9; ws.page_margins.left=ws.page_margins.right=0.5; ws.page_margins.top=ws.page_margins.bottom=0.75
    for c in range(1,nc+1): ws.column_dimensions[L(c)].width=w
    for r in range(1,nr+1):
        ws.row_dimensions[r].height=h
        for c in range(1,nc+1):
            x=ws.cell(r,c,f'{L(c)}{r}'); x.border=Border(left=s,right=s,top=s,bottom=s); x.font=Font(name='Calibri',size=11)
    return ws
def fit(ws,w,h): ws.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True); ws.page_setup.fitToWidth=w; ws.page_setup.fitToHeight=h
def brk(ws,rows=(),cols=()):
    for r in rows: ws.row_breaks.append(Break(id=r))
    for c in cols: ws.col_breaks.append(Break(id=c))
a=sh('Thường',90,12); a.print_area='A1:L90'; a.print_title_rows='1:2'; a.page_setup.scale=80; brk(a,[30],[6]); a.sheet_view.view='pageBreakPreview'
b=sh('Vừa ngang',90,16); fit(b,1,0); brk(b,[20,50])
c=sh('Vừa dọc',60,30); fit(c,0,1); brk(c,[20],[5,12])
d=sh('Vừa 1x1',60,12); fit(d,1,1); brk(d,[20])
e=sh('Hàng ẩn',80,8); brk(e,[25,50],[4]);
for r in range(24,31): e.row_dimensions[r].hidden=True
e.column_dimensions['E'].hidden=True
f=sh('Hai vùng',60,8); f.print_area='A1:H20,A30:H60'; brk(f,[10,40])
g=sh('Ngang rồi dọc',90,20); g.page_setup.pageOrder='overThenDown' ; brk(g,[30]); g.print_title_cols='A:A'; g.print_title_rows='1:1'
h=sh('Ô gộp',60,8); h.merge_cells('A28:C34'); h.merge_cells('E1:H1'); brk(h,[30])
for q in ('B5','C5'): h[q].fill=PatternFill('solid',fgColor='FFFFFFFF')
wb.save(sys.argv[1])
