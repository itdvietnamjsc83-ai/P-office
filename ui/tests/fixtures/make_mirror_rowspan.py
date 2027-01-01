# Bảng nhiều trang có ô gộp dọc (Số TT, Loại, Quy định) trong tài liệu lề đối xứng – góp ý 27/12/2026 (W118)
import sys
from docx import Document
from docx.shared import Mm, Pt
from docx.oxml import OxmlElement
d = Document(); s = d.sections[0]
s.page_width, s.page_height, s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(210), Mm(297), Mm(30), Mm(15), Mm(20), Mm(20)
d.settings.element.insert(0, OxmlElement('w:mirrorMargins'))
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(14)
W = [Mm(13), Mm(27), Mm(41), Mm(54), Mm(30)]
t = d.add_table(rows=1, cols=5); t.style = 'Table Grid'; t.autofit = False
for c, x in zip(t.rows[0].cells, ['Số TT', 'Loại tiêu chuẩn', 'Ký hiệu tiêu chuẩn', 'Tên đầy đủ của tiêu chuẩn', 'Quy định áp dụng']): c.text = x
t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
for g in range(1, 45):
    n = 1 + g % 4; rows = [t.add_row() for _ in range(n)]
    for i, r in enumerate(rows):
        r.cells[2].text = f'XML v{g}.{i} Edition'; r.cells[3].text = f'Extensible Markup Language version {g}.{i} (Edition)' + (' bổ sung thêm phần mô tả dài hơn' if g % 3 == 0 else '')
    for c, x in ((0, f'2.{g}'), (1, 'Ngôn ngữ định dạng văn bản'), (4, 'Bắt buộc áp dụng một trong hai tiêu chuẩn')):
        a = rows[0].cells[c]
        if n > 1: a = a.merge(rows[-1].cells[c])
        a.text = x
for r in t.rows:
    for c, w in zip(r.cells, W): c.width = w
d.save(sys.argv[1])
