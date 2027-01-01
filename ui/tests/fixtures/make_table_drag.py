# Bảng thường để kéo cạnh/đường kẻ như Word (góp ý W27, 17/12/2026): 3 cột 40/50/60 mm, lề trái 30 mm, phải 15 mm.
# python3 -I make_table_drag.py <tệp.docx>
import sys
import docx
from docx.shared import Pt, Mm

d = docx.Document()
s = d.sections[0]
s.page_width, s.page_height = Mm(210), Mm(297)
s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Mm(20), Mm(20), Mm(30), Mm(15)
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(13)
st.paragraph_format.space_after = Pt(0)
d.add_paragraph('Bảng kéo thử: đoạn trước bảng.')
t = d.add_table(rows=3, cols=3); t.style = 'Table Grid'
W = [Mm(40), Mm(50), Mm(60)]
for ri, row in enumerate(t.rows):
    for ci, (c, w) in enumerate(zip(row.cells, W)):
        c.width = w
        c.paragraphs[0].add_run(f'Ô {ri + 1}.{ci + 1}')
for gc, w in zip(t._tbl.tblGrid.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}gridCol'), W):
    gc.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w', str(int(w.twips if hasattr(w, 'twips') else w / 635)))
d.add_paragraph('Đoạn sau bảng.')
d.save(sys.argv[1])
