# Ba bảng dùng chung kiểu có cờ Tự động cập nhật (autoRedefine), như hồ sơ Word thật (W177)
import sys
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
d = Document()
for n in ('Bang_ND', 'A_Normal'):
    s = d.styles.add_style(n, WD_STYLE_TYPE.PARAGRAPH); s.base_style = d.styles['Normal']; e = OxmlElement('w:autoRedefine'); s.element.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}basedOn').addnext(e)
T = 'Nội dung khá dài để chữ xuống hai dòng trong ô khi căn đều hai bên thì thấy khác hẳn căn trái'
for k in range(1, 4):
    d.add_paragraph(f'Đoạn {k} đứng trước bảng, dùng kiểu chung của hồ sơ, đủ dài để xuống dòng thứ hai trên trang giấy A4 khổ dọc.', style='A_Normal')
    t = d.add_table(3, 3, style='Table Grid')
    for r in range(3):
        for c in range(3): t.cell(r, c).paragraphs[0].style = d.styles['Bang_ND']; t.cell(r, c).paragraphs[0].add_run(f'B{k}{r}{c} {T}')
d.save(sys.argv[1])
