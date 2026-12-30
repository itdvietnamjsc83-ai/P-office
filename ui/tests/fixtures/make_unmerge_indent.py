import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment,Font,Border,Side
b=Workbook(); w=b.active; w.title='BaoGia'
for c,x in zip('ABCDEF',[5.7,69,13.3,8.7,23.3,20.7]): w.column_dimensions[c].width=x
s=Side(style='thin')
for r in (3,4):
  for c,t in zip('ABCDEF',['1','Tư vấn lập Báo cáo kinh tế - kỹ thuật','Gói thầu','1',114578000,114578000]):
    w[f'{c}{r}']=t; w[f'{c}{r}'].border=Border(s,s,s,s); w[f'{c}{r}'].number_format='#,##0'
# ô gộp có mức thụt lớn ở mọi ô, như tệp Excel
for r,al in ((8,dict(horizontal='left',indent=31)),(10,dict(horizontal='left',indent=31,wrap_text=True)),(12,dict(horizontal='right',indent=31)),(14,dict(horizontal='center',wrap_text=True))):
  for c in 'CDEF': w[f'{c}{r}'].alignment=Alignment(vertical='center',**al); w[f'{c}{r}'].font=Font(name='Arial',size=13,bold=True)
  w[f'C{r}']='CÔNG TY CỔ PHẦN ĐẦU TƯ VÀ PHÁT TRIỂN'; w.merge_cells(f'C{r}:F{r}'); w.row_dimensions[r].height=36
w['A16']='cuối'
w.print_area='A1:F16'; w.page_setup.paperSize=9; w.sheet_properties.pageSetUpPr=__import__('openpyxl').worksheet.properties.PageSetupProperties(fitToPage=True); w.page_setup.fitToHeight=0
b.save(sys.argv[1])
