# Lề đối xứng: phần dọc, phần ngang có nhiều bảng dài lặp hàng tiêu đề, rồi phần dọc – góp ý 27/12/2026 22:12 (W128)
# python3 -I make_mirror_landscape.py <tệp.docx>
import sys
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import OxmlElement
from docx.shared import Mm, Pt
d = Document()
d.settings.element.insert(0, OxmlElement('w:mirrorMargins'))
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(13)
def page(s, w, h, l, r, o):
    s.orientation = o; s.page_width, s.page_height, s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(w), Mm(h), Mm(l), Mm(r), Mm(20), Mm(20)
page(d.sections[0], 210, 297, 25, 20, WD_ORIENT.PORTRAIT)
W = [Mm(12), Mm(47), Mm(41), Mm(40), Mm(32), Mm(32), Mm(53)]
def table(rows, k=1):
    t = d.add_table(rows=1, cols=7); t.style = 'Table Grid'
    for c, x in zip(t.rows[0].cells, ['STT', 'Khoản mục chi phí', 'Báo giá 1 (gồm thuế GTGT)', 'Báo giá 2 (gồm thuế GTGT)', 'Giá thấp nhất trước thuế', 'Giá lựa chọn', 'Cách xác định']): c.text = x
    t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    for i in range(rows):
        for c, x in zip(t.add_row().cells, [str(i + 1), f'Chi phí thẩm định hồ sơ số {i + 1}', '718.318.000', '793.900.000', '665.109.259', '731.620.185', 'Hợp đồng số 0711/2026/HĐTV/ABCDEFGH-IK ngày 07/11/2026']): c.text = x
    for r in t.rows:
        for c, w in zip(r.cells, W): c.width = int(w * k)
d.add_paragraph('Trang đầu.'); d.add_page_break()
d.add_paragraph('Bảng 0. Bảng nằm gọn trong trang 2'); table(6, 0.63)
for i in range(60): d.add_paragraph(f'Đoạn {i + 1} của phần dọc: nội dung thuyết minh chi phí trang thiết bị, chi phí tư vấn và chi phí khác của dự án. ' * 2)
page(d.add_section(WD_SECTION.NEW_PAGE), 297, 210, 20, 20, WD_ORIENT.LANDSCAPE)
for g in range(8):
    d.add_paragraph(f'Bảng {g + 1}. So sánh giá theo báo giá'); table(8 + g % 3)
page(d.add_section(WD_SECTION.NEW_PAGE), 210, 297, 25, 20, WD_ORIENT.PORTRAIT)
for i in range(6): d.add_paragraph('Phụ lục báo giá của các đơn vị.')
d.save(sys.argv[1])
