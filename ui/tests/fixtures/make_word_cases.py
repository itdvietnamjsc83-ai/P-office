"""Tệp thử tổng hợp các cơ chế định dạng của Word (20/12/2026) – mở bằng Word xuất PDF làm chuẩn so với P.Office.
Mỗi trường hợp mở đầu bằng dòng "TH<n>." để dò vị trí. Dùng: make_word_cases.py <ra.docx>"""
import sys, copy
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as V
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

VN = ('Đề án chuyển đổi số của đơn vị gồm nhiều hạng mục: hạ tầng kỹ thuật, nền tảng dữ liệu dùng chung, các ứng dụng nghiệp vụ, '
      'an toàn thông tin và đào tạo người dùng; mỗi hạng mục có mục tiêu, phạm vi, tiến độ và kinh phí riêng được phê duyệt.')

d = Document()
sec = d.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = Cm(3), Cm(2), Cm(2), Cm(2)

def el(tag, **a):
    e = OxmlElement(tag)
    for k, v in a.items(): e.set(qn(k), str(v))
    return e

# Normal như mẫu hồ sơ: Times 13, trước/sau 6 pt, dòng 1,1, thụt đầu dòng, căn đều
st = d.styles['Normal']
st.font.name = 'Times New Roman'; st.font.size = Pt(13)
pf = st.paragraph_format
pf.space_before, pf.space_after, pf.line_spacing = Pt(6), Pt(6), 1.1
pf.first_line_indent = Cm(0.5); pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
# docDefaults khác Normal (Word: Normal thắng)
rpd = d.styles.element.find(qn('w:docDefaults')).find(qn('w:rPrDefault')).find(qn('w:rPr'))
for x in rpd.findall(qn('w:sz')) + rpd.findall(qn('w:szCs')): rpd.remove(x)
rpd.append(el('w:sz', **{'w:val': 22})); rpd.append(el('w:szCs', **{'w:val': 22}))

for i, (sz, b) in enumerate([(14, True), (13, True), (13, False)], 1):
    h = d.styles['Heading %d' % i]
    h.font.name = 'Times New Roman'; h.font.size = Pt(sz); h.font.bold = b; h.font.italic = i == 3; h.font.color.rgb = RGBColor(0, 0, 0)
    h.paragraph_format.space_before, h.paragraph_format.space_after = Pt(12 if i == 1 else 6), Pt(6)
    h.paragraph_format.keep_with_next = True; h.paragraph_format.first_line_indent = Cm(0)

# kiểu kế thừa 3 tầng: A (dựa Normal: cỡ 12) → B (dựa A: đậm, sau 0) → C (dựa B: thụt trái 1 cm, giãn dòng chính xác 18 pt)
A = d.styles.add_style('Cap A', WD_STYLE_TYPE.PARAGRAPH); A.base_style = d.styles['Normal']; A.font.size = Pt(12)
B = d.styles.add_style('Cap B', WD_STYLE_TYPE.PARAGRAPH); B.base_style = A; B.font.bold = True; B.paragraph_format.space_after = Pt(0)
C = d.styles.add_style('Cap C', WD_STYLE_TYPE.PARAGRAPH); C.base_style = B; C.paragraph_format.left_indent = Cm(1)
C.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY; C.paragraph_format.line_spacing = Pt(18)
K = d.styles.add_style('Nhan manh do', WD_STYLE_TYPE.CHARACTER); K.font.color.rgb = RGBColor(0xC0, 0, 0); K.font.bold = True

def case(n, title): d.add_paragraph('TH%d. %s' % (n, title), style='Heading 2')

d.add_paragraph('TỆP THỬ CƠ CHẾ ĐỊNH DẠNG WORD', style='Title')
d.add_paragraph('1. Kiểu đoạn và kế thừa', style='Heading 1')
case(1, 'Đoạn Normal không ghi định dạng riêng'); d.add_paragraph(VN); d.add_paragraph(VN)
case(2, 'Đoạn ghi riêng chỉ khoảng cách sau = 0 (khoảng cách trước lấy theo Normal)')
for _ in range(3):
    p = d.add_paragraph(VN[:90]); p.paragraph_format.space_after = Pt(0)
case(3, 'Kiểu kế thừa ba tầng A → B → C')
d.add_paragraph('Đoạn kiểu Cap A. ' + VN, style='Cap A'); d.add_paragraph('Đoạn kiểu Cap B. ' + VN, style='Cap B'); d.add_paragraph('Đoạn kiểu Cap C. ' + VN, style='Cap C')
case(4, 'Chữ bị tách thành nhiều đoạn định dạng như khi gõ tiếng Việt')
p = d.add_paragraph()
for ch in VN: p.add_run(ch)
case(5, 'Kiểu ký tự, đậm/nghiêng trong đoạn, cỡ chữ khác nhau trên một dòng')
p = d.add_paragraph('Mở đầu '); p.add_run('nhấn mạnh đỏ', style='Nhan manh do'); p.add_run(' rồi '); r = p.add_run('chữ 16 pt'); r.font.size = Pt(16)
p.add_run(' và '); r = p.add_run('chữ 9 pt nghiêng'); r.font.size = Pt(9); r.italic = True; p.add_run('. ' + VN)
case(6, 'Giãn dòng: đơn, 1,5, gấp đôi, chính xác 20 pt, tối thiểu 24 pt')
for rule, v, lab in [(WD_LINE_SPACING.SINGLE, None, 'đơn'), (WD_LINE_SPACING.ONE_POINT_FIVE, None, '1,5'), (WD_LINE_SPACING.DOUBLE, None, 'gấp đôi'), (WD_LINE_SPACING.EXACTLY, Pt(20), 'chính xác 20'), (WD_LINE_SPACING.AT_LEAST, Pt(24), 'tối thiểu 24')]:
    p = d.add_paragraph('Giãn ' + lab + ': ' + VN); p.paragraph_format.line_spacing_rule = rule
    if v: p.paragraph_format.line_spacing = v
case(7, 'Căn trái, giữa, phải, đều; thụt treo; thụt phải')
for al in (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = d.add_paragraph(VN[:150]); p.alignment = al
p = d.add_paragraph('Thụt treo 1 cm: ' + VN); p.paragraph_format.left_indent = Cm(1); p.paragraph_format.first_line_indent = Cm(-1)
p = d.add_paragraph('Thụt phải 2 cm: ' + VN); p.paragraph_format.right_indent = Cm(2)

d.add_paragraph('2. Danh sách', style='Heading 1')
case(8, 'Dấu đầu dòng và đánh số của Word (List Bullet / List Number)')
for i in range(3): d.add_paragraph('Mục gạch đầu dòng %d: %s' % (i + 1, VN[:110]), style='List Bullet')
for i in range(3): d.add_paragraph('Mục đánh số %d: %s' % (i + 1, VN[:110]), style='List Number')
case(9, 'List Paragraph có "không thêm khoảng cách giữa các đoạn cùng kiểu"')
for i in range(3):
    p = d.add_paragraph('Đoạn danh sách %d. %s' % (i + 1, VN[:100]), style='List Paragraph')
    p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(6)
    p._p.get_or_add_pPr().append(el('w:contextualSpacing'))

d.add_paragraph('3. Bảng', style='Heading 1')
case(10, 'Bảng Table Grid: chữ trong ô theo Normal (trước/sau 6 pt), hàng tiêu đề lặp, ô căn giữa, hàng ngắt qua trang')
t = d.add_table(rows=1, cols=4); t.style = 'Table Grid'; t.autofit = False
for gc, w in zip(t._tbl.tblGrid.findall(qn('w:gridCol')), (1.2, 3.5, 4.5, 6.8)): gc.set(qn('w:w'), str(int(w * 567)))
for c, w, s in zip(t.rows[0].cells, (1.2, 3.5, 4.5, 6.8), ('TT', 'Hạng mục', 'Hiện trạng', 'Số liệu khảo sát')):
    c.width = Cm(w); c.text = s; c.paragraphs[0].runs[0].bold = True; c.vertical_alignment = V.CENTER
tr = t.rows[0]._tr.get_or_add_trPr(); tr.append(el('w:tblHeader'))
for k in range(1, 9):
    r = t.add_row().cells
    r[0].text = str(k); r[1].text = 'Hạng mục số %d' % k; r[2].text = VN[:120]
    r[3].text = '• Số liệu thứ nhất của hạng mục.'
    for j in range(2 + k % 4):
        p = r[3].add_paragraph('+ Đơn vị %d: %d hồ sơ/năm;' % (j + 1, 100 * (j + 1))); p.paragraph_format.space_after = Pt(0)
    for c in r[:2]: c.vertical_alignment = V.CENTER
    for c, w in zip(r, (1.2, 3.5, 4.5, 6.8)): c.width = Cm(w)
case(11, 'Bảng không viền, khoảng cách ô mặc định, chữ trong ô có dòng chính xác')
t = d.add_table(rows=3, cols=2)
for row in t.rows:
    for c in row.cells:
        c.text = VN[:80]; c.paragraphs[0].paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY; c.paragraphs[0].paragraph_format.line_spacing = Pt(16)

d.add_paragraph('4. Giữ đoạn và ngắt trang', style='Heading 1')
case(12, 'Giữ với đoạn sau, giữ các dòng cùng nhau, kiểm soát dòng mồ côi')
for i in range(6):
    p = d.add_paragraph(('Đoạn %d. ' % (i + 1)) + VN * 2)
    if i == 2: p.paragraph_format.keep_together = True
    if i == 3: p.paragraph_format.keep_with_next = True
    if i == 4: p.paragraph_format.widow_control = False
case(13, 'Ngắt trang trước đoạn')
p = d.add_paragraph('Đoạn này luôn bắt đầu trang mới. ' + VN); p.paragraph_format.page_break_before = True
case(14, 'Chữ có dấu tiếng Việt ở nhiều phông: Times New Roman, Arial, Calibri, Tahoma')
for f in ('Times New Roman', 'Arial', 'Calibri', 'Tahoma'):
    p = d.add_paragraph(); r = p.add_run(f + ': ' + VN); r.font.name = f
    r._r.get_or_add_rPr().find(qn('w:rFonts')).set(qn('w:hint'), 'eastAsia')
for i in range(4): d.add_paragraph('Đoạn kết %d. ' % (i + 1) + VN)
d.save(sys.argv[1])
