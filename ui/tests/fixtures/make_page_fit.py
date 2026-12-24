# Tệp thử dòng sát lề dưới: 70 đoạn một dòng cỡ 12 giãn đơn (13,8 pt mỗi dòng), vùng chữ cao đúng AREA pt; cuối tệp có bảng hai cột 2.500 twip.
#   python3 make_page_fit.py <ra.docx> <AREA pt>
import sys
from docx import Document
from docx.shared import Pt, Twips
from docx.oxml.ns import qn

d = Document(); n = d.styles['Normal']; n.font.name = 'Times New Roman'; n.font.size = Pt(12)
f = n.paragraph_format; f.space_before = f.space_after = Pt(0); f.line_spacing = 1.0; f.widow_control = False
s = d.sections[0]; s.top_margin = s.bottom_margin = Pt(60); s.header_distance = s.footer_distance = Pt(30)
s.page_width = Pt(595.3); s.page_height = Twips(round((float(sys.argv[2]) + 120) * 20))
for i in range(70): d.add_paragraph(f'DONG{i + 1} hết.')
t = d.add_table(rows=1, cols=2); t.style = 'Table Grid'; t.autofit = False
w = t._tbl.tblPr.find(qn('w:tblW'))
if w is None: w = t._tbl.tblPr.makeelement(qn('w:tblW'), {}); t._tbl.tblPr.append(w)
w.set(qn('w:type'), 'dxa'); w.set(qn('w:w'), '5000')
for g in t._tbl.tblGrid: g.set(qn('w:w'), '2500')
for j, c in enumerate(t.rows[0].cells): c.width = Twips(2500); c.text = f'COT{j + 1}'
d.save(sys.argv[1])
