"""Mục lục hai dấu tab như tệp BCKTKT của người dùng (27/12/2026): số + tab trái 1 cm + chữ + tab phải có dấu chấm + số trang.
Chữ TNR 14 đậm: "14.1." rộng 28 pt, điểm dừng 28,35 pt – chỉ hở 0,35 pt, Word vẫn dừng ở đó."""
import sys
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

d = Document()
W = nsdecls('w')
S = d.styles.element
R = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:sz w:val="28"/>'
TABS = '<w:tabs><w:tab w:val="left" w:pos="567"/><w:tab w:val="right" w:leader="dot" w:pos="9062"/></w:tabs>'
for n in (1, 2):
    S.append(parse_xml(f'<w:style {W} w:type="paragraph" w:styleId="TOC{n}"><w:name w:val="toc {n}"/><w:basedOn w:val="Normal"/><w:pPr>{TABS}<w:spacing w:before="60" w:after="60"/><w:jc w:val="both"/></w:pPr><w:rPr>{R}</w:rPr></w:style>'))
sec = d.sections[0]
sec.page_width, sec.page_height = 7560310, 10692130
sec.left_margin = sec.right_margin = 900430  # 2,5 cm
body = d.element.body
add = lambda x: body.insert(len(body) - 1, parse_xml(x))
fc = lambda t: f'<w:r><w:fldChar w:fldCharType="{t}"/></w:r>'
T = [(1, '14.', 'DỰ TOÁN CHI TIẾT', '154'), (2, '14.1.', 'Bảo trì, bảo dưỡng hệ thống', '154'), (2, '15.7.', 'Đơn vị phụ trách quản lý vận hành', '158'),
     (2, '2.1.', 'Chi phí trang thiết bị', '165'), (2, '11.1.', 'Hiệu quả về quản lý nhà nước', '158')]
for i, (l, n, t, pg) in enumerate(T):
    head = fc('begin') + '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r>' + fc('separate') if i == 0 else ''
    add(f'<w:p {W}><w:pPr><w:pStyle w:val="TOC{l}"/></w:pPr>{head}<w:hyperlink w:anchor="_Toc2{i}" w:history="1"><w:r><w:t>{n}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>{t}</w:t></w:r><w:r><w:tab/></w:r>{fc("begin")}<w:r><w:instrText xml:space="preserve"> PAGEREF _Toc2{i} \\h </w:instrText></w:r>{fc("separate")}<w:r><w:t>{pg}</w:t></w:r>{fc("end")}</w:hyperlink></w:p>')
add(f'<w:p {W}>{fc("end")}</w:p>')
# đoạn thường, cùng điểm dừng: số hở 0,35 pt; và chữ đã VƯỢT điểm dừng 1 cm (dừng ở điểm kế 3 cm)
P = '<w:pPr><w:tabs><w:tab w:val="left" w:pos="567"/><w:tab w:val="left" w:pos="1701"/></w:tabs></w:pPr>'
for a, b in (('14.2.', 'SÁTTAB'), ('14.25.', 'VƯỢTTAB')):
    add(f'<w:p {W}>{P}<w:r><w:rPr>{R}</w:rPr><w:t>{a}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:rPr>{R}</w:rPr><w:t>{b}</w:t></w:r></w:p>')
for i, (l, n, t, pg) in enumerate(T):
    add(f'<w:p {W}><w:pPr><w:pStyle w:val="Heading{l}"/></w:pPr><w:bookmarkStart w:id="{i + 50}" w:name="_Toc2{i}"/><w:r><w:t>{t}</w:t></w:r><w:bookmarkEnd w:id="{i + 50}"/></w:p>')
d.save(sys.argv[1])
