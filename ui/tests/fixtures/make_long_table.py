# Bảng giải trình dài nhiều trang (góp ý W24, 17/12/2026): hàng tiêu đề lặp lại (w:tblHeader) "Ý kiến thẩm định | Nội dung
# giải trình, tiếp thu | Căn cứ, vị trí trong hồ sơ", có hàng rất cao (nhiều đoạn trong ô) phải ngắt qua trang như Word,
# một hàng đặt "không cho ngắt qua trang" (w:cantSplit) để kiểm cả hai trường hợp.
# python3 -I make_long_table.py <tệp.docx>
import sys
import docx
from docx.shared import Pt, Mm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

d = docx.Document()
s = d.sections[0]
s.page_width, s.page_height = Mm(210), Mm(297)
s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Mm(20), Mm(20), Mm(30), Mm(15)
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(13)
st.paragraph_format.space_after = Pt(0)
d.add_paragraph('BÁO CÁO GIẢI TRÌNH, TIẾP THU Ý KIẾN THẨM ĐỊNH').runs[0].bold = True
for i in range(8): d.add_paragraph(f'Đoạn mở đầu {i + 1}: nội dung giới thiệu trước bảng giải trình.')
t = d.add_table(rows=1, cols=3); t.style = 'Table Grid'
W = [Mm(55), Mm(70), Mm(40)]
hdr = t.rows[0]
trPr = hdr._tr.get_or_add_trPr(); h = OxmlElement('w:tblHeader'); trPr.append(h)
for c, txt, w in zip(hdr.cells, ['Ý kiến thẩm định', 'Nội dung giải trình, tiếp thu', 'Căn cứ, vị trí trong hồ sơ'], W):
    c.width = w; r = c.paragraphs[0].add_run(txt); r.bold = True
LINE = 'Đơn vị tư vấn đã rà soát, cập nhật số liệu theo ý kiến của cơ quan thẩm định và hoàn thiện hồ sơ.'
for i in range(14):
    row = t.add_row()
    n = 16 if i in (3, 9) else (4 + (i % 3) * 2)   # hàng 4 và 10 rất cao (vắt qua trang)
    if i == 6:
        trPr = row._tr.get_or_add_trPr(); cs = OxmlElement('w:cantSplit'); trPr.append(cs); n = 6
    for k, (c, w) in enumerate(zip(row.cells, W)):
        c.width = w
        c.paragraphs[0].add_run(f'{i + 1}.{k + 1} Ý {i + 1} cột {k + 1}')
        for j in range(n if k == 1 else max(1, n // 3)):
            c.add_paragraph(f'- {LINE} (dòng {j + 1})')
d.add_paragraph('Đoạn sau bảng.')
d.save(sys.argv[1])
