import sys, docx
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
d = docx.Document()
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(12)
st.paragraph_format.space_after = Pt(0); st.paragraph_format.line_spacing = 1.0
sec = d.sections[0]; sec.page_width = Mm(210); sec.page_height = Mm(297); sec.left_margin = Mm(30); sec.right_margin = Mm(15)
d.add_paragraph('Phụ lục Hợp đồng được lập thành 06 bộ có giá trị pháp lý như nhau, Bên A giữ 04 bộ, Bên B giữ 02 bộ./.')
d.add_paragraph('')
t = d.add_table(rows=1, cols=2)
for i, (a, b) in enumerate([('ĐẠI DIỆN BÊN A', 'Nguyễn Trường Giang'), ('ĐẠI DIỆN BÊN B', 'Bùi Tiến Dũng')]):
    cell = t.rows[0].cells[i]
    p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run(a); r.bold = True
    p = cell.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('GIÁM ĐỐC'); r.bold = True
    for k in range(4):
        p = cell.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # dấu đoạn đậm như khi người dùng Enter sau dòng đậm
        from lxml import etree
        W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        p._p.get_or_add_pPr().append(etree.fromstring(f'<w:rPr xmlns:w="{W}"><w:b/><w:sz w:val="28"/></w:rPr>'))
    p = cell.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run(b); r.bold = True
d.add_paragraph('')
d.save(sys.argv[1])
