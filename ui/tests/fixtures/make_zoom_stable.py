import sys
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment,Border,Side
wb=Workbook(); w=wb.active; w.title='BG'
F=lambda **k: Font(name='Arial',size=k.pop('size',13),**k); s=Side(style='thin'); B=Border(left=s,right=s,top=s,bottom=s)
for c,x in zip('ABCDEFG',(6.5,70,14,9.5,24,21.5,18)): w.column_dimensions[c].width=x
def m(r,t,**k):
    w.merge_cells(f'A{r}:F{r}'); w[f'A{r}']=t; w[f'A{r}'].font=F(bold=k.get('b')); w[f'A{r}'].alignment=Alignment(horizontal=k.get('h'),vertical='center',wrap_text=True)
m(1,'B Á O  G I Á',b=1,h='center'); m(7,'Văn phòng giao dịch: Số 6 Lô 1, Hà Nội'); m(9,'Kính gửi: Ban Quản lý chất lượng và Đánh giá sự phù hợp, Văn phòng Ủy ban Tiêu chuẩn Đo lường Chất lượng Quốc gia',b=1,h='center'); m(10,'Căn cứ nhu cầu của Quý Cơ quan về việc thu thập báo giá '*8)
w.row_dimensions[9].height=45; w.row_dimensions[10].height=107; w.merge_cells('E12:F12'); w['E12']='Đơn vị tính: VNĐ'
for r,l in ((13,['TT','Danh mục dịch vụ','ĐVT','SL','Đơn giá đã bao gồm thuế GTGT','Thành tiền']),(14,[1,'Tư vấn lập Báo cáo','Gói thầu',1,114578000,114578000]),(15,[2,'Tư vấn thẩm tra','Gói thầu',1,20726000,20726000])):
    for c,v in enumerate(l,1): q=w.cell(r,c,v); q.font=F(bold=r==13); q.border=B; q.alignment=Alignment(wrap_text=True); q.number_format='#,##0'
w['G14']=855080000; w.row_dimensions[16].hidden=w.row_dimensions[17].hidden=True
w.merge_cells('A24:F24'); w['A24']='CÔNG TY'; w.print_area='A1:F24'; w.sheet_view.view='pageBreakPreview'
w.merge_cells('B28:C28'); w['B28']='Ô gộp xuống dòng trong hàng chưa đặt chiều cao '*5; w['B28'].alignment=Alignment(wrap_text=True); w['A28']='x2'; w['A28'].font=Font(vertAlign='superscript')
w.sheet_properties.pageSetUpPr=__import__('openpyxl').worksheet.properties.PageSetupProperties(fitToPage=True); w.page_setup.paperSize=9
wb.save(sys.argv[1])
