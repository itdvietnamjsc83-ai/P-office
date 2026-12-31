"""Tài liệu dài tự dựng cho các ca hiệu năng của sổ kịch bản vận hành thử (31/12/2026, KB-090, 092, 267, 287, 292):
300 trang, mỗi trang một đề mục "Trang NNN" và hai đoạn chữ; cứ 10 trang một bảng nhỏ; cuối tài liệu là bảng 4 hàng có ô đầu "Ô đầu bảng cuối"."""
import sys
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_BREAK
d = Document(); s = d.styles['Normal']; s.font.name = 'Times New Roman'; s.font.size = Pt(12)
txt = 'Nội dung thuyết minh dùng để đo tốc độ đổi phông, cỡ chữ và thụt lề trên tài liệu dài nhiều trang. ' * 5
for i in range(1, 301):
    d.add_heading(f'Trang {i:03d}', level=2)
    d.add_paragraph(f'Đoạn một của trang {i:03d}. ' + txt); d.add_paragraph(f'Đoạn hai của trang {i:03d}. ' + txt)
    if i % 10 == 0:
        t = d.add_table(3, 3, style='Table Grid')
        for r in range(3):
            for c in range(3): t.cell(r, c).text = f'Bảng trang {i:03d} ô {r + 1}.{c + 1}'
        d.add_paragraph(f'Sau bảng trang {i:03d}.')
    if i < 300: d.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)
t = d.add_table(4, 2, style='Table Grid'); t.cell(0, 0).text = 'Ô đầu bảng cuối'
for r in range(1, 4): t.cell(r, 0).text = f'Bảng cuối hàng {r + 1}'; t.cell(r, 1).text = 'Giá trị'
d.add_paragraph('Đoạn cuối tài liệu dài.')
d.save(sys.argv[1])
