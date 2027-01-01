# Tệp mẫu: n đoạn văn (TNR 14, giãn 1,15, thụt dòng đầu) rồi bảng ký tên hai cột ở cuối trang 2 và 4 đoạn trống – thử chia trang khi Enter/Ctrl+Enter cuối tài liệu (góp ý 17/12/2026).
# python3 make_sig_page.py <tệp.docx> [n=30]
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
d = Document()
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(14)
st.paragraph_format.line_spacing = 1.15; st.paragraph_format.space_after = Pt(0); st.paragraph_format.space_before = Pt(0)
s = d.sections[0]; s.top_margin = Cm(2); s.bottom_margin = Cm(2); s.left_margin = Cm(3); s.right_margin = Cm(1.5)
n = int(sys.argv[2]) if len(sys.argv) > 2 else 60
for i in range(n):
    p = d.add_paragraph(f'Đoạn {i+1}: Phụ lục Hợp đồng có hiệu lực kể từ ngày ký và là bộ phận không tách rời của Hợp đồng.')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(1)
d.add_paragraph('')
t = d.add_table(rows=1, cols=2)
def cellp(c, txt, bold=True, first=False):
    p = c.paragraphs[0] if first else c.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(txt); r.bold = bold
for ci, (a, nm) in enumerate([('ĐẠI DIỆN BÊN A', 'Nguyễn Trường Giang'), ('ĐẠI DIỆN BÊN B', 'Bùi Tiến Dũng')]):
    c = t.rows[0].cells[ci]
    cellp(c, a, first=True); cellp(c, 'GIÁM ĐỐC')
    for _ in range(5): cellp(c, '')
    cellp(c, nm)
for _ in range(4): d.add_paragraph('')
d.save(sys.argv[1])
