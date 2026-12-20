"""Bảng có hàng cao ngắt qua trang, hai ô đầu căn giữa theo chiều dọc (góp ý 20/12/2026)."""
import sys
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as V

d = Document()
for i in range(30):
    d.add_paragraph('Đoạn mở đầu số %d để đẩy bảng xuống cuối trang.' % i)
t = d.add_table(rows=1, cols=3)
t.style = 'Table Grid'
c = t.rows[0].cells
c[0].text = '16'
c[1].text = 'Dịch vụ hỗ trợ kỹ thuật Phần mềm'
for x in c[:2]:
    x.vertical_alignment = V.CENTER
c[2].text = '\n'.join('Dòng nội dung dài số %d của ô thông số kỹ thuật' % k for k in range(40))
d.save(sys.argv[1])
