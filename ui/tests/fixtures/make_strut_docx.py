"""Kiểu Normal 12 pt, chữ trong đoạn đặt 13 pt, giãn 1,2 – cỡ dấu dòng khác cỡ chữ (như tệp BCĐXCT, góp ý 26/12)."""
import sys
from docx import Document
from docx.shared import Pt

d = Document()
n = d.styles['Normal']
n.font.name = 'Times New Roman'
n.font.size = Pt(12)
for i in range(1, 121):
    p = d.add_paragraph()
    p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.2
    r = p.add_run(f'Đoạn {i}. ' + 'Dự án đầu tư nền tảng phát triển hệ thống ứng dụng quản lý tập trung. ' * (1 + i % 5))
    r.font.size = Pt(13)
d.save(sys.argv[1])
