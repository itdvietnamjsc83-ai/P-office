# Tài liệu dài kiểu thuyết minh dự án (không cần LibreOffice nên chạy được trên máy Mac của GitHub): đề mục, đoạn căn đều có chữ
# đậm/nghiêng xen giữa, danh sách, bảng. Phông đặt thẳng trên từng run như tệp nhiều người sửa.
# python3 -I make_long_text.py <tệp.docx> [số chương = 40, mỗi chương khoảng 4 trang]
import sys
import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt

W = ('dự án chuyển đổi số hạ tầng nền tảng dữ liệu dùng chung cơ quan nhà nước phần mềm ứng dụng kết nối liên thông an toàn thông tin '
     'bảo mật hệ thống máy chủ trung tâm điều hành người dân doanh nghiệp dịch vụ công trực tuyến quy trình nghiệp vụ hiệu quả').split()
seed = 7
def words(n):
    global seed
    out = []
    for _ in range(n):
        seed = (seed * 1103515245 + 12345) % 2147483648
        out.append(W[(seed >> 8) % len(W)])
    return ' '.join(out)

d = docx.Document()
s = d.sections[0]
s.page_width, s.page_height = Mm(210), Mm(297)
s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(30), Mm(15), Mm(20), Mm(20)
d.styles['Normal'].font.name = 'Times New Roman'
d.styles['Normal'].font.size = Pt(13)
def run(p, t, **k):
    r = p.add_run(t); r.font.name = 'Times New Roman'; r.font.size = Pt(13)
    for a, v in k.items(): setattr(r, a, v)
for c in range(int(sys.argv[2]) if len(sys.argv) > 2 else 40):
    d.add_heading(f'Chương {c + 1}. ' + words(6), 1)
    for m in range(3):
        d.add_heading(f'{c + 1}.{m + 1}. ' + words(7), 2)
        for _ in range(4):
            p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.first_line_indent = Mm(10); p.paragraph_format.space_after = Pt(6)
            run(p, words(30).capitalize() + ' '); run(p, words(5), bold=True); run(p, ' ' + words(25) + ' '); run(p, words(6), italic=True); run(p, ' ' + words(12) + '.')
        for _ in range(4):
            p = d.add_paragraph(style='List Bullet'); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; run(p, words(22).capitalize() + '.')
    t = d.add_table(rows=12, cols=4); t.style = 'Table Grid'
    for i, row in enumerate(t.rows):
        for j, cell in enumerate(row.cells): run(cell.paragraphs[0], str(i + 1) if j == 0 else words(5 + j * 2))
d.save(sys.argv[1])
