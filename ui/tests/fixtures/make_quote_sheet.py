# Tệp báo giá tự dựng (S99): dòng chữ dài tràn cột, ô gộp nhiều cột, hàng rất mỏng, ô Xuống dòng nằm khít hàng – đúng cấu trúc làm lộ lỗi kéo hàng thì cột phình ra
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
wb = Workbook(); s = wb.active; s.title = 'BAOGIA'
for k, w in dict(A=5.4, B=53.1, C=11.6, D=9.7, E=26.1, F=19.1, G=13.7, I=13.9).items(): s.column_dimensions[k].width = w
H = {1: 44.25, 2: 12.75, 3: 2.25, 4: 19.5, 5: 15.75, 6: 19.5, 7: 24, 8: 15.75, 9: 28.5, 10: 71.25, 11: 6.75, 12: 15.75, 13: 28.5, 14: 14.25, 15: 14.25, 16: 14.25, 17: 14.25, 18: 16.5, 19: 14.25, 20: 15.75, 21: 15.75, 22: 15.75, 23: 22.5, 24: 28.5}
for r, h in H.items(): s.row_dimensions[r].height = h
F = lambda sz=10, b=False: Font(name='Arial', size=sz, bold=b); t = Side(style='thin'); box = Border(left=t, right=t, top=t, bottom=t)
def put(a, v, b=False, sz=10, wrap=False, al=None, va=None, fmt=None, bd=False):
    c = s[a]; c.value = v; c.font = F(sz, b); c.alignment = Alignment(wrap_text=wrap, horizontal=al, vertical=va)
    if fmt: c.number_format = fmt
    if bd: c.border = box
put('A1', 'B Á O  G I Á', True, 28, al='center'); put('A4', 'CÔNG TY CỔ PHẦN MẪU THỬ VÀ PHÁT TRIỂN HẠ TẦNG SỐ', True)
put('A5', 'Địa chỉ: Số 1, đường Thử Nghiệm, tổ dân phố số 9, phường Mẫu, thành phố Mẫu'); put('D5', 'Tel: 0900.000000'); put('A6', 'thành phố Mẫu'); put('D6', 'Email: lienhe@example.com')
put('A7', 'Văn phòng giao dịch: Số 6 Lô 1, Ngõ 1, đường Thử Nghiệm, thành phố Mẫu')
put('A9', 'Kính gửi: Ban Quản lý mẫu và Đánh giá sự phù hợp, Văn phòng Ủy ban Tiêu chuẩn mẫu Quốc gia để xem xét', True, wrap=True, al='center')
put('A10', 'Căn cứ nhu cầu của Quý Cơ quan về việc thu thập báo giá thực hiện các dịch vụ tư vấn liên quan đến nhiệm vụ nâng cấp phần mềm để phù hợp hiện trạng hệ thống và yêu cầu thực tế. ' * 3, wrap=True, al='left', va='center')
put('F12', 'Đơn vị tính: VNĐ', al='right')
for a, v in zip('ABCDEF', ['TT', 'Danh mục dịch vụ', 'ĐVT', 'SL', 'Đơn giá đã bao gồm thuế GTGT', 'Thành tiền']): put(a + '13', v, True, wrap=True, al='center', va='center', bd=True)
for r, n in ((14, 'Tư vấn lập Báo cáo kinh tế - kỹ thuật'), (15, 'Tư vấn thẩm tra báo cáo kinh tế kỹ thuật')):
    put(f'A{r}', r - 13, wrap=True, al='center', bd=True); put(f'B{r}', n, wrap=True, al='left', bd=True); put(f'C{r}', 'Gói thầu', wrap=True, al='center', bd=True); put(f'D{r}', 1, wrap=True, al='center', bd=True)
    put(f'E{r}', None, wrap=True, al='right', fmt='#,##0', bd=True); put(f'F{r}', f'=E{r}*D{r}', wrap=True, al='right', fmt='#,##0', bd=True)
put('B16', 'Giảm giá dịch vụ', wrap=True, al='left', bd=True); put('B17', 'Tổng cộng (đã bao gồm VAT)', True, wrap=True, al='center', bd=True); put('F17', '=SUM(F14:F16)', True, wrap=True, al='right', fmt='#,##0', bd=True)
put('A19', 'Ghi chú:', True, wrap=True, al='left'); put('A20', 'Đơn giá trên đã bao gồm thuế GTGT và các chi phí có liên quan đến gói thầu.', al='left'); put('A21', 'Báo giá có hiệu lực 90 ngày kể từ ngày báo giá.', al='left')
put('C23', 'Thành phố Mẫu, ngày 01 tháng 01 năm 2027', al='center'); put('C24', 'CÔNG TY CỔ PHẦN MẪU THỬ\nHẠ TẦNG SỐ', True, wrap=True, al='center')
for m in ('A1:F1', 'A7:F7', 'A9:F9', 'A10:F10', 'A19:B19', 'C23:F23', 'C24:F24'): s.merge_cells(m)
wb.save(sys.argv[1])
