"""Dựng các tệp mẫu lớn không có trong du-lieu-van-hanh.tgz: python3 -I make_thieu.py /tmp/kb"""
import sys, os, copy, datetime
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml import OxmlElement
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches
R = sys.argv[1]; D, H = R + '/d/', R + '/h/'
os.makedirs(D, exist_ok=True); os.makedirs(H, exist_ok=True)
new = lambda p: not os.path.exists(p)
CAU = 'Hệ thống được xây dựng theo kiến trúc nhiều lớp, bảo đảm an toàn thông tin và khả năng mở rộng. '

def perf350(p):
    d = Document(); d.styles['Normal'].font.name = 'Times New Roman'; d.styles['Normal'].font.size = Pt(13); n = 0
    for c in range(1, 36):
        d.add_heading(f'Chương {c}. Nội dung phần {c}', 1)
        for m in range(1, 6):
            d.add_heading(f'{c}.{m}. Mục {m}', 2)
            for _ in range(10):
                n += 1; q = d.add_paragraph(f'Đoạn {n}. '); q.add_run(CAU * 2); q.add_run('Yêu cầu bắt buộc. ').bold = True; q.add_run(CAU * 2)
            t = d.add_table(rows=6, cols=4, style='Table Grid')
            for i, r in enumerate(t.rows):
                for j, x in enumerate(r.cells): x.text = ['STT', 'Tên', 'Đơn vị', 'Ghi chú'][j] if not i else f'{i}.{j} dữ liệu'
        d.add_page_break()
    d.save(p)

def w02(p):
    d = Document(); s = d.sections[0]; s.left_margin = s.right_margin = Cm(2)
    d.styles['Normal'].font.name = 'Times New Roman'; d.styles['Normal'].font.size = Pt(12)
    d.add_paragraph('BẢNG KHỐI LƯỢNG'); N = 160; t = d.add_table(rows=3 + N, cols=7, style='Table Grid'); c = t._cells
    at = lambda r, k: c[r * 7 + k]
    for k, x in enumerate(['STT', 'Tên hạng mục', 'Đơn vị', 'Khối lượng', 'Đơn giá', 'Mô tả', 'Thành tiền']): at(0, k).text = x
    for k in (0, 1, 2, 6): at(0, k).merge(at(2, k))
    for k, x in enumerate(['(a)', '(b)', '(c)']): at(1, 3 + k).text = x
    for k, x in enumerate(['1', '2', '3']): at(2, 3 + k).text = x
    for i in range(1, N + 1):
        for k, x in enumerate([str(i), f'Hạng mục số {i}', 'cái', str(i * 2), '1.000', 'Theo hồ sơ', f'{i * 2}.000']): at(i + 2, k).text = x
    for r in t.rows[:3]:
        r._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    d.add_paragraph('Hết bảng.'); d.save(p)

def w06(p, cot):
    b = Workbook(); s = b.active; s.title = 'DanhSach'; s.append(['Họ_tên', 'Số_tiền', 'Ngày_sinh', cot, 'Địa_chỉ'])
    ten = ['Khánh Ngân', 'Minh Quân', 'Thu Hà', 'Đức Anh']
    for i in range(1, 3001):
        k = i - 1 if i % 500 == 0 else i  # sáu cặp trùng
        s.append([f'{ten[k % 4 - 1]} {k}', 1000000 + k * 1000, datetime.date(1980 + k % 25, k % 12 + 1, k % 28 + 1), f'Phòng {k % 9 + 1}', f'Số {k} đường Láng, Hà Nội'])
        s.cell(i + 1, 2).number_format = '#,##0\\ "₫"'; s.cell(i + 1, 3).number_format = 'dd/mm/yyyy'
    b.save(p)

def perf120(p):
    d = Presentation(); L = d.slide_layouts[1]; T = d.slide_layouts[5]
    for i in range(1, 121):
        s = d.slides.add_slide(T if i % 5 == 0 else L); s.shapes.title.text = f'Trang {i}. Nội dung trình bày'
        if i % 5: s.placeholders[1].text = 'Mục tiêu\nPhạm vi\nTiến độ thực hiện'
        else:
            t = s.shapes.add_table(6, 4, Inches(.6), Inches(1.8), Inches(8.6), Inches(3.5)).table
            for r in range(6):
                for c in range(4): t.cell(r, c).text = f'{r + 1}.{c + 1}'
        s.notes_slide.notes_text_frame.text = f'Ghi chú {i}'
    d.save(p)

for f, a in [(D + 'perf350.docx', (perf350,)), (H + 'w02.docx', (w02,)), (H + 'w06.xlsx', (w06, 'Phòng_ban')), (H + 'w06b.xlsx', (w06, 'Đơn_vị')), (D + 'perf120.pptx', (perf120,))]:
    if new(f): a[0](f, *a[1:]); print('đã dựng', f, os.path.getsize(f))
