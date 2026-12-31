"""Nhiều loại bảng có hàng vắt qua trang (tự dựng), để thử kéo đường kẻ hàng: mỗi bảng ở một đầu trang mới."""
import sys, random
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as VA, WD_ROW_HEIGHT_RULE as HR
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.oxml import OxmlElement
random.seed(5); W = 'chi phí thuê thấp hơn hoặc tương đương chi phí đầu tư theo giá niêm yết và thời hạn thuê dòng hai là loại khác chỉ để đối chiếu mặt bằng giá'.split()
txt = lambda n: ' '.join(random.choice(W) for _ in range(n)).capitalize() + '.'
d = Document(); s = d.styles['Normal']; s.font.name = 'Times New Roman'; s.font.size = Pt(13)
sec = d.sections[0]; sec.page_width, sec.page_height = Cm(21), Cm(29.7); sec.top_margin = sec.bottom_margin = Cm(2); sec.left_margin = Cm(3); sec.right_margin = Cm(2)
def flag(row, name): row._tr.get_or_add_trPr().append(OxmlElement('w:' + name))
def table(title, rows, hdr=True, pad=30):
    p = d.add_paragraph(title); p.paragraph_format.page_break_before = True
    for _ in range(pad): d.add_paragraph('Dòng dẫn trước bảng.').paragraph_format.space_after = Pt(0)
    t = d.add_table(len(rows) + (1 if hdr else 0), 4, style='Table Grid'); t.autofit = False
    if hdr:
        for c, x in zip(t.rows[0].cells, ['TT', 'Nội dung, vị trí', 'Câu hiện tại', 'Sửa thành']): c.paragraphs[0].add_run(x).bold = True; c.paragraphs[0].alignment = AL.CENTER
        flag(t.rows[0], 'tblHeader')
    for r, row in zip(t.rows[1:] if hdr else t.rows, rows):
        for k, (c, x) in enumerate(zip(r.cells, row)):
            for i, part in enumerate(x if isinstance(x, list) else [x]):
                q = c.paragraphs[0] if i == 0 else c.add_paragraph(); q.add_run(part); q.paragraph_format.space_after = Pt(4)
                if k == 3: q.alignment = AL.JUSTIFY
    for r in t.rows:
        for c, w in zip(r.cells, [1.4, 4, 5, 5.6]): c.width = Cm(w)
    return t
row = lambda k, n, m=1: [f'{k}', f'Ý {k}, ' + txt(4), [txt(n) for _ in range(m)], [txt(n + 6) for _ in range(m)]]
# A: tiêu đề lặp, ô căn giữa, vài hàng vắt trang như hồ sơ
t = table('Bảng A tiêu đề lặp lại', [row(f'A{i}', 14 if i % 3 else 34, 1 if i % 3 else 2) for i in range(1, 15)])
for i in (3, 6, 9): t.cell(i, 3).vertical_alignment = VA.CENTER
# B: không tiêu đề, hàng có chiều cao ít nhất
t = table('Bảng B chiều cao ít nhất', [row(f'B{i}', 30, 2) for i in range(1, 8)], hdr=False)
for r in t.rows: r.height = Cm(1.2); r.height_rule = HR.AT_LEAST
# C: một hàng dài hơn một trang
table('Bảng C hàng dài hơn trang', [row('C1', 12), ['C2', 'Ý C2', [txt(24) for _ in range(22)], [txt(26) for _ in range(20)]], row('C3', 10), row('C4', 10)], pad=22)
# D: ô gộp dọc
t = table('Bảng D ô gộp dọc', [row(f'D{i}', 26, 2) for i in range(1, 9)], pad=26)
for a, b in ((2, 4), (5, 7)):
    for r in range(a + 1, b + 1): [c.clear() for c in t.cell(r, 1).paragraphs]
    t.cell(a, 1).merge(t.cell(b, 1))
# E: không cho ngắt, chính xác
t = table('Bảng E không ngắt và chính xác', [row(f'E{i}', 26, 2) for i in range(1, 8)])
for r in t.rows[1:5]: flag(r, 'cantSplit')
t.rows[6].height = Cm(3); t.rows[6].height_rule = HR.EXACTLY
d.add_paragraph('Hết tài liệu thử.')
d.save(sys.argv[1])
