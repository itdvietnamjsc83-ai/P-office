"""Điểm dừng tab và kiểm soát dòng mồ côi như Word (tệp BCĐXCT, 20/12/2026).
Trang 1: tab trái riêng 2 cm, tab mặc định sau thụt trái 1 cm (→ 1,27 cm), tab phải 16 cm.
Khổ A4 lề 2 cm, chữ 12 pt dòng đơn (52 dòng/trang): 48 dòng đệm + đoạn 5 dòng TẮT widowControl (Word để 1 dòng ở cuối trang) và đoạn tương tự BẬT (cả đoạn sang trang)."""
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_TAB_ALIGNMENT

d = Document()
sec = d.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Cm(2)
st = d.styles['Normal']
st.font.name = 'Times New Roman'
st.font.size = Pt(12)
st.paragraph_format.space_after = Pt(0)
st.paragraph_format.space_before = Pt(0)
st.paragraph_format.line_spacing = 1.0

p = d.add_paragraph('TABA\tTABB')
p.paragraph_format.tab_stops.add_tab_stop(Cm(2))
p = d.add_paragraph('\tTABC')
p.paragraph_format.left_indent = Cm(1)
p = d.add_paragraph('Tên mục\tTABR')
p.paragraph_format.tab_stops.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT)
for i in range(48):
    d.add_paragraph('Dòng đệm số %d.' % i)
long = ' '.join(['chữ'] * 130)
p = d.add_paragraph('WCOFF ' + long)
p.paragraph_format.widow_control = False
for i in range(47):
    d.add_paragraph('Dòng đệm trang hai số %d.' % i)
p = d.add_paragraph('WCON ' + long)
p.paragraph_format.widow_control = True
d.save(sys.argv[1])
