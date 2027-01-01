"""Vùng chia hai cột (section Liên tục), dấu ngắt trang cuối đoạn, bảng lồng cuối ô, hàng tên nhóm "giữ với đoạn sau",
chữ dài nhất vừa khít cột (24/12/2026: đối chiếu PDF Word của tệp mẫu 02, 04)."""
import sys
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

d = Document()
W = 'Dự án chuyển đổi số được triển khai nhằm nâng cao hiệu quả quản lý, điều hành và cung cấp dịch vụ công trực tuyến. '
d.add_paragraph('Phần mở đầu một cột. ' + W)
s = d.add_section(WD_SECTION.CONTINUOUS)
for i in range(4):
    d.add_paragraph('Cột đoạn %d. ' % (i + 1) + W * 2)
c = s._sectPr.find(qn('w:cols'))
if c is None:
    c = OxmlElement('w:cols'); s._sectPr.append(c)
for k, v in (('num', '2'), ('sep', '1'), ('space', '567')):
    c.set(qn('w:' + k), v)
s = d.add_section(WD_SECTION.CONTINUOUS)
c = s._sectPr.find(qn('w:cols'))
for k in ('num', 'sep'):
    del c.attrib[qn('w:' + k)]
d.add_paragraph('Phần sau vùng cột. ' + W)
t = d.add_table(rows=2, cols=2); t.style = 'Table Grid'
t.cell(0, 0).text = 'Ô có bảng lồng'
n = t.cell(0, 1).add_table(rows=1, cols=2); n.style = 'Table Grid'; n.cell(0, 0).text = 'lồng'
if t.cell(0, 1)._tc[-1].tag != qn('w:p'):
    t.cell(0, 1).add_paragraph('')
t.cell(1, 0).text = 'Hàng sau bảng lồng'
s = d.add_section(WD_SECTION.NEW_PAGE)
s.orientation = WD_ORIENT.LANDSCAPE
s.page_width, s.page_height = s.page_height, s.page_width
t = d.add_table(rows=0, cols=2); t.style = 'Table Grid'
for g in range(30):
    r = t.add_row(); m = r.cells[0].merge(r.cells[1]); m.text = 'Nhóm: %d' % (g + 1); m.paragraphs[0].paragraph_format.keep_with_next = True
    for q in range(1 + g % 3):
        r = t.add_row(); r.cells[0].text = 'Mã %d.%d' % (g + 1, q + 1); r.cells[1].text = 'Nội dung'
d.save(sys.argv[1])
