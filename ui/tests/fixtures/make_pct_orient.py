"""Bảng rộng 100 % (w:tblW pct 5000, viền 0,5 pt) ở trang dọc, tài liệu có thêm một trang ngang (tệp BCKTKT, 27/12/2026)."""
import sys
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

d = Document()
W = nsdecls('w')
TW = lambda n: n * 635  # twip → EMU
def page(s, land):
    s.orientation = WD_ORIENT.LANDSCAPE if land else WD_ORIENT.PORTRAIT
    s.page_width, s.page_height = (TW(16838), TW(11906)) if land else (TW(11906), TW(16838))
    s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = TW(1701), TW(1134), TW(1134), TW(1134)
def table(name, jc=''):
    b = ''.join(f'<w:{k} w:val="single" w:sz="4" w:space="0" w:color="auto"/>' for k in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    row = lambda i: '<w:tr>' + ''.join(f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="pct"/></w:tcPr><w:p><w:r><w:t>{name} {i}.{k}</w:t></w:r></w:p></w:tc>' for k, w in enumerate((1000, 2500, 1500))) + '</w:tr>'
    body = d.element.body
    body.insert(len(body) - 1, parse_xml(f'<w:tbl {W}><w:tblPr><w:tblW w:w="5000" w:type="pct"/>{jc}<w:tblBorders>{b}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="1814"/><w:gridCol w:w="4535"/><w:gridCol w:w="2722"/></w:tblGrid>{"".join(row(i) for i in range(45 if not jc else 4))}</w:tbl>'))
page(d.sections[0], False)
d.add_paragraph('Trang dọc')
table('BDOC')
d.add_paragraph('Giữa hai bảng')
table('BGIUA', '<w:jc w:val="center"/>')
page(d.add_section(WD_SECTION.NEW_PAGE), True)
d.add_paragraph('Trang ngang')
table('BNGANG', '<w:jc w:val="left"/>')
d.save(sys.argv[1])
