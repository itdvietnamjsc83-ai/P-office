"""Tài liệu tự dựng cho các ca P0 Writer của sổ kịch bản vận hành thử (31/12/2026): hình nổi xoay, hình trong ô bảng, hình chồng nhau, ô gộp hai đoạn khác cỡ,
bảng 12 cm căn trái, bảng dài R001–R150 có tiêu đề lặp, bảng ba cột căn khác nhau, chữ đen cạnh chữ vàng, ô hẹp có H₂O và m²."""
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.enum.table import WD_TABLE_ALIGNMENT as TA
from docx.oxml import parse_xml
from docx.oxml.ns import qn
d = Document(); s = d.styles['Normal']; s.font.name = 'Times New Roman'; s.font.size = Pt(13)
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
n = [200]
def shape(p, text, clr, x, y, w=1600000, h=700000, rot=0, wrap='<wp:wrapSquare wrapText="bothSides"/>', z=251659264, cell=False):
    n[0] += 1; r = f' rot="{rot}"' if rot else ''
    body = f'<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm{r}><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{clr}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr anchor="ctr"/></wps:wsp>'
    p._p.append(parse_xml(f'<w:r {NS}><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="{z}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>{x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>{y}</wp:posOffset></wp:positionV><wp:extent cx="{w}" cy="{h}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap}<wp:docPr id="{n[0]}" name="Hình {text}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">{body}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'))
def para(c, text, al=None, b=False, z=None, color=None, hl=None):
    p = c.add_paragraph(); r = p.add_run(text); r.bold = b
    if z: r.font.size = Pt(z)
    if color: r.font.color.rgb = RGBColor.from_string(color)
    if al is not None: p.alignment = al
    return p
def fill(cell, text, **k): p = para(cell, text, **k); q = cell.paragraphs[0]; q._p.getparent().remove(q._p); return p
lorem = 'Văn bản bao quanh hình để thử chữ chạy quanh khung khi căn và đổi cỡ. ' * 6
# 1. KB-007: hai hình nổi A, B; B xoay 90°
p = para(d, 'Mốc hình nổi. ' + lorem); shape(p, 'Hình A', 'DEEAF6', 0, 300000); shape(p, 'Hình B', 'FCE4D6', 3000000, 300000, rot=5400000, z=251659265)
for _ in range(2): para(d, lorem)
# 2. KB-011, 012, 045: hình có chữ, hình chồng nhau
p = para(d, 'Mốc hình chữ. ' + lorem); shape(p, 'ABCD', 'E2EFDA', 0, 200000, w=1300000, h=600000); shape(p, 'EFGH', 'FFF2CC', 1700000, 200000, w=1300000, h=600000)
shape(p, 'ABC', 'EDE2F6', 3400000, 200000, w=1300000, h=600000); shape(p, 'XYZ', 'DDEBF7', 3400000, 1000000, w=1300000, h=600000)
for _ in range(2): para(d, lorem)
p = para(d, 'Mốc hình chồng. ' + lorem); shape(p, 'Dưới A', 'C6E0B4', 0, 200000, w=2200000, h=900000, z=251659266); shape(p, 'Trên B', 'F8CBAD', 600000, 450000, w=2200000, h=900000, z=251659270)
for _ in range(3): para(d, lorem)
# 3. KB-008: hình A trong ô giữa bảng, hình C ngoài bảng
t = d.add_table(3, 3, style='Table Grid')
for r in range(3):
    for c in range(3): fill(t.cell(r, c), f'Ô {r + 1}.{c + 1}')
shape(t.cell(1, 1).paragraphs[0], 'Hình trong ô', 'BDD7EE', 0, 0, w=900000, h=400000, wrap='<wp:wrapNone/>')
p = para(d, 'Mốc hình C. ' + lorem); shape(p, 'Hình C', 'FFE699', 3500000, 0, w=1200000, h=500000)
for _ in range(2): para(d, lorem)
# 4. KB-009: ô gộp hai đoạn 11 đen, 16 đỏ
t = d.add_table(2, 3, style='Table Grid'); m = t.cell(0, 0).merge(t.cell(0, 1)); fill(m, 'Đoạn nhỏ cỡ mười một màu đen', z=11, color='000000'); para(m, 'Đoạn lớn cỡ mười sáu màu đỏ', z=16, color='C00000')
fill(t.cell(0, 2), 'Ô bên gộp', z=11); fill(t.cell(1, 0), 'Ô dưới một', z=11); fill(t.cell(1, 1), 'Ô dưới hai', z=11); fill(t.cell(1, 2), 'Ô dưới ba', z=11)
para(d, 'Sau bảng gộp.')
# 5. KB-010, KB-044: bảng 12 cm căn trái, hàng 2 căn trái, hàng 3 căn phải
t = d.add_table(4, 3, style='Table Grid'); t.alignment = TA.LEFT; t.autofit = False
for r in range(4):
    for c in range(3): t.cell(r, c).width = Cm(4); fill(t.cell(r, c), f'Bảng mười hai {r + 1}.{c + 1}', al=AL.RIGHT if r == 2 else AL.LEFT)
fill(t.cell(0, 1), 'Chữ căn phải trong ô', al=AL.RIGHT)
para(d, 'Sau bảng mười hai.')
# 6. KB-018: bảng ba cột trái, giữa, phải, mỗi cột 4 ô
t = d.add_table(4, 3, style='Table Grid')
for r in range(4):
    for c, al in enumerate((AL.LEFT, AL.CENTER, AL.RIGHT)): fill(t.cell(r, c), f'Cột {c + 1} ô {r + 1}', al=al).paragraph_format.line_spacing = 1.15
para(d, 'Sau bảng ba cột.')
# 7. KB-005, KB-006: chữ đen cạnh chữ vàng; ô hẹp có H₂O và m²
p = d.add_paragraph(); p.add_run('Chữ đen liền '); y = p.add_run('chữ vàng'); y.font.color.rgb = RGBColor(0xFF, 0xC0, 0x00); p.add_run(' rồi đen tiếp.')
t = d.add_table(1, 4, style='Table Grid'); t.autofit = False
for c in range(4): t.cell(0, c).width = Cm(2.2 if c == 3 else 4); fill(t.cell(0, c), f'Ô rộng {c + 1}')
q = t.cell(0, 3).paragraphs[0]; q.text = ''; q.add_run('H'); s2 = q.add_run('2'); s2.font.subscript = True; q.add_run('O và m'); s3 = q.add_run('2'); s3.font.superscript = True
para(d, 'Sau ô hẹp.')
# 8. KB-017: bảng dài R001–R150, tiêu đề lặp
d.add_page_break(); para(d, 'Bảng dài một trăm năm mươi mã')
t = d.add_table(151, 2, style='Table Grid'); fill(t.cell(0, 0), 'Mã'); fill(t.cell(0, 1), 'Nội dung')
t.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:tblHeader {NS}/>'))
for i in range(1, 151): fill(t.cell(i, 0), f'R{i:03d}'); fill(t.cell(i, 1), f'Nội dung hàng {i:03d}')
para(d, 'Hết tài liệu sổ kịch bản')
d.save(sys.argv[1])
