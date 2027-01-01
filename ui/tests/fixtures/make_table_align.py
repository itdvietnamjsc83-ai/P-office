"""Bảng dài qua nhiều trang, hàng tiêu đề lặp lại (L40-01, L40-02). Dùng: make_table_align.py ra.docx"""
import sys
from docx import Document
from docx.oxml import OxmlElement

d = Document()
d.add_paragraph('Đoạn đầu: chữ để so lề trái, lề phải của vùng chữ.')
t = d.add_table(rows=91, cols=3); t.style = 'Table Grid'
t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
for i, r in enumerate(t.rows):
    for j, c in enumerate(r.cells):
        c.text = f'Tiêu đề {j + 1}' if i == 0 else f'Ô {i}.{j + 1}'
d.add_paragraph('Đoạn cuối.')
d.save(sys.argv[1])
