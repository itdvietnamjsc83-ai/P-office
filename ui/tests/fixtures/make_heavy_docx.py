# Tệp Word dài (~44 trang) nhiều run định dạng khác nhau + bảng 120 hàng nhiều đoạn trong ô – đo tốc độ định dạng cả tài liệu (W26)
# python3 -I make_heavy_docx.py <tệp.docx>
import sys, random
import docx
from docx.shared import Pt, Mm
random.seed(1)
d = docx.Document()
s = d.sections[0]; s.page_width, s.page_height = Mm(210), Mm(297)
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(13)
W = 'Ý kiến thẩm định về nội dung hồ sơ dự án chuyển đổi số theo quy định hiện hành của Nhà nước'.split()
def para(p, n):
    for k in range(n):
        r = p.add_run(' '.join(random.choice(W) for _ in range(random.randint(2, 6))) + ' ')
        r.font.name = 'Times New Roman'; r.font.size = Pt(13)
        if k % 5 == 1: r.bold = True
        if k % 7 == 3: r.italic = True
for i in range(80):
    para(d.add_paragraph(), 10)
t = d.add_table(rows=1, cols=3); t.style = 'Table Grid'
for c, h in zip(t.rows[0].cells, ['Ý kiến thẩm định', 'Nội dung giải trình, tiếp thu', 'Căn cứ, vị trí trong hồ sơ']): c.paragraphs[0].add_run(h).bold = True
for i in range(120):
    row = t.add_row().cells
    for c in row:
        para(c.paragraphs[0], 4)
        for _ in range(random.randint(0, 2)): para(c.add_paragraph(), 3)
for i in range(40):
    para(d.add_paragraph(), 10)
d.save(sys.argv[1])
