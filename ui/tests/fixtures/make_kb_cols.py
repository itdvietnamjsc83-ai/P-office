"""KB-215 (sổ kịch bản 31/12/2026): đoạn một cột, vùng hai cột (section liên tục) 12 đoạn, rồi lại một cột."""
import sys
from docx import Document
from docx.shared import Pt
from docx.enum.section import WD_SECTION
from docx.oxml import parse_xml
d = Document(); d.styles['Normal'].font.size = Pt(12)
d.add_paragraph('Phần một cột đầu. ' + 'Chữ mở đầu chạy hết bề ngang trang. ' * 4)
s = d.add_section(WD_SECTION.CONTINUOUS)
for i in range(1, 13): d.add_paragraph(f'Cột đoạn {i:02d}. ' + 'Nội dung trong vùng chia hai cột để thử nối chữ. ' * 2)
d.add_section(WD_SECTION.CONTINUOUS)
d.add_paragraph('Phần một cột cuối. ' + 'Chữ kết thúc chạy hết bề ngang trang. ' * 4)
sp = d.sections[1]._sectPr
for c in sp.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}cols'): sp.remove(c)
g = sp.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}docGrid'); g.addprevious(parse_xml('<w:cols xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:num="2" w:space="708"/>'))
d.save(sys.argv[1])
