# Tệp mẫu thể thức văn bản hành chính (NĐ 30/2020) cho bộ kịch bản soạn thảo (W23, 17/12/2026):
# A4, lề 2-2-3-1,5 cm, TNR 14, giãn dòng 1,15, thụt dòng đầu 1,27 cm, căn đều; bảng tiêu đề cơ quan – Quốc hiệu
# không viền (Tiêu ngữ có đường kẻ dưới bằng gạch chân), số ký hiệu + địa danh ngày tháng, tên loại + trích yếu,
# mục I/II/III in đậm, gạch đầu dòng "- ", bảng số liệu có viền, bảng Nơi nhận – chữ ký không viền,
# số trang ở giữa đầu trang từ trang 2 (trang đầu khác). Mỗi đoạn nội dung bắt đầu "Nhiệm vụ N:" để bài thử tìm.
# python3 make_admin_doc.py <tệp.docx> [số đoạn nội dung = 24]
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

out = sys.argv[1]
n = int(sys.argv[2]) if len(sys.argv) > 2 else 24
d = Document()
st = d.styles['Normal']
st.font.name = 'Times New Roman'; st.font.size = Pt(14)
st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
pf = st.paragraph_format
pf.line_spacing = 1.15; pf.space_after = Pt(0); pf.space_before = Pt(0)
s = d.sections[0]
s.page_width = Cm(21); s.page_height = Cm(29.7)
s.top_margin = Cm(2); s.bottom_margin = Cm(2); s.left_margin = Cm(3); s.right_margin = Cm(1.5)
s.header_distance = Cm(1); s.footer_distance = Cm(1)
s.different_first_page_header_footer = True

# số trang giữa đầu trang (từ trang 2)
hp = s.header.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
def fld(p, instr):
    r = p.add_run(); b = OxmlElement('w:fldChar'); b.set(qn('w:fldCharType'), 'begin'); r._r.append(b)
    r = p.add_run(); t = OxmlElement('w:instrText'); t.set(qn('xml:space'), 'preserve'); t.text = instr; r._r.append(t)
    r = p.add_run(); e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), 'separate'); r._r.append(e)
    p.add_run('2')
    r = p.add_run(); e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), 'end'); r._r.append(e)
fld(hp, ' PAGE ')

def no_borders(t):
    tblPr = t._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for k in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement(f'w:{k}'); e.set(qn('w:val'), 'nil'); b.append(e)
    tblPr.append(b)

def cp(cell, text='', bold=False, italic=False, size=None, first=False, align=WD_ALIGN_PARAGRAPH.CENTER, underline=False):
    p = cell.paragraphs[0] if first else cell.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing = 1.0
    if text:
        r = p.add_run(text); r.bold = bold; r.italic = italic; r.underline = underline
        if size: r.font.size = Pt(size)
    return p

# bảng tiêu đề: cơ quan | Quốc hiệu, Tiêu ngữ; số ký hiệu | địa danh, ngày tháng
t = d.add_table(rows=2, cols=2); no_borders(t); t.alignment = WD_TABLE_ALIGNMENT.CENTER
t.columns[0].width = Cm(6.5); t.columns[1].width = Cm(10)
for row in t.rows:
    row.cells[0].width = Cm(6.5); row.cells[1].width = Cm(10)
c = t.rows[0].cells[0]
cp(c, 'UBND TỈNH ABC', size=13, first=True)
cp(c, 'SỞ KHOA HỌC VÀ CÔNG NGHỆ', bold=True, size=13, underline=True)
c = t.rows[0].cells[1]
cp(c, 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold=True, size=13, first=True)
cp(c, 'Độc lập - Tự do - Hạnh phúc', bold=True, size=14, underline=True)
cp(t.rows[1].cells[0], 'Số: 123/KH-SKHCN', size=13, first=True)
cp(t.rows[1].cells[1], 'ABC, ngày 17 tháng 12 năm 2026', italic=True, size=14, first=True)

d.add_paragraph('')
p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('KẾ HOẠCH'); r.bold = True
p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('Triển khai phần mềm văn phòng P.Office năm 2027'); r.bold = True
p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run('__________')

def body(text, bold_head=None):
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(1.27); p.paragraph_format.space_before = Pt(6)
    if bold_head:
        r = p.add_run(bold_head); r.bold = True
    p.add_run(text)
    return p

def heading(text):
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(1.27); p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text); r.bold = True
    return p

TXT = ('triển khai thống nhất phần mềm soạn thảo văn bản, bảng tính và trình chiếu tại các phòng, đơn vị trực thuộc; '
       'bảo đảm văn bản mở trên P.Office giữ nguyên thể thức như khi soạn bằng Word, in ấn đúng khổ giấy và lề trang theo quy định.')
heading('I. MỤC ĐÍCH, YÊU CẦU')
k = 0
for sec, title in enumerate(['II. NỘI DUNG THỰC HIỆN', 'III. TỔ CHỨC THỰC HIỆN']):
    for _ in range(n // 3):
        k += 1
        body(' ' + TXT, bold_head=f'Nhiệm vụ {k}:')
    for j in range(3):
        p = d.add_paragraph(f'- Nội dung gạch đầu dòng {sec * 3 + j + 1} của mục, viết ngắn gọn một dòng;')
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.first_line_indent = Cm(1.27)
    if sec == 0:
        # bảng số liệu có viền
        tb = d.add_table(rows=1, cols=4); tb.style = 'Table Grid'; tb.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, h in enumerate(['TT', 'Đơn vị', 'Số máy', 'Ghi chú']):
            cp(tb.rows[0].cells[i], h, bold=True, size=13, first=True)
        for i in range(6):
            cells = tb.add_row().cells
            for ci, v in enumerate([str(i + 1), f'Phòng {i + 1}', str(10 + i), '']):
                cp(cells[ci], v, size=13, first=True, align=WD_ALIGN_PARAGRAPH.LEFT if ci == 1 else WD_ALIGN_PARAGRAPH.CENTER)
    heading(title)
while k < n:
    k += 1
    body(' ' + TXT, bold_head=f'Nhiệm vụ {k}:')
d.add_paragraph('')

# Nơi nhận | chữ ký
t = d.add_table(rows=1, cols=2); no_borders(t)
c = t.rows[0].cells[0]
p = cp(c, 'Nơi nhận:', bold=True, italic=True, size=12, first=True, align=WD_ALIGN_PARAGRAPH.LEFT)
for x in ['- Như trên;', '- Giám đốc Sở;', '- Lưu: VT, VP.']:
    cp(c, x, size=11, align=WD_ALIGN_PARAGRAPH.LEFT)
c = t.rows[0].cells[1]
cp(c, 'GIÁM ĐỐC', bold=True, first=True)
for _ in range(3): cp(c, '')
cp(c, 'Nguyễn Văn A', bold=True)
d.save(out)
