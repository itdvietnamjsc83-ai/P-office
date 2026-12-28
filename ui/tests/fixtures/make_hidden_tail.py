"""Tệp Word nhiều trang kết thúc bằng bảng rồi một đoạn trống có dấu đoạn là chữ ẩn (vanish) – như bản Luật tải từ mạng."""
import sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
d = Document()
for i in range(1, 121):
    d.add_paragraph(f'Khoản {i}. ' + 'Nội dung quy định của điều luật này được viết dài để sang nhiều trang. ' * 4)
t = d.add_table(rows=1, cols=2); t.cell(0, 0).text = 'Nơi nhận'; t.cell(0, 1).text = 'CHỦ TỊCH'
p = d.add_paragraph(); r = OxmlElement('w:rPr'); r.append(OxmlElement('w:vanish')); p._p.get_or_add_pPr().append(r)
d.save(sys.argv[1])
