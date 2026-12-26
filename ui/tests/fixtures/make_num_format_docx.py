"""Số đề mục, số danh sách như Word (góp ý 26/12): số dài sát điểm dừng tab, w:suff space kèm thụt treo riêng,
định dạng số theo dấu đoạn và theo cấp danh sách."""
import sys
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt

d = Document()
num = d.part.numbering_part.element
for e in list(num):
    num.remove(e)
n = d.styles['Normal']
n.font.name = 'Times New Roman'
n.font.size = Pt(13)
n.element.get_or_add_pPr().append(parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="left" w:pos="567"/><w:tab w:val="left" w:pos="1134"/></w:tabs>'))


def lvl(i, fmt, text, left, hang, ps='', suff='', rpr='', start=1):
    return (f'<w:lvl w:ilvl="{i}"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/>' + (f'<w:pStyle w:val="{ps}"/>' if ps else '') + (f'<w:suff w:val="{suff}"/>' if suff else '')
            + f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{left}" w:hanging="{hang}"/></w:pPr>' + (f'<w:rPr>{rpr}</w:rPr>' if rpr else '') + '</w:lvl>')


H = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:sz w:val="28"/>'
for a, body in (
    (1, lvl(0, 'upperRoman', '%1.', 567, 567, 'Heading1', '', H, 4) + lvl(1, 'decimal', '%1.%2.', 720, 720, 'Heading2', '', H)),
    (2, lvl(0, 'decimal', '2.%1.', 0, 0, 'MucCach', 'space')),
    (3, lvl(0, 'decimal', '%1.', 720, 360)),
    (4, lvl(0, 'bullet', '-', 720, 360, rpr='<w:color w:val="FF0000"/>')),
):
    num.append(parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{a}"><w:multiLevelType w:val="multilevel"/>{body}</w:abstractNum>'))
for i in range(1, 5):
    num.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{i}"><w:abstractNumId w:val="{i}"/></w:num>'))
for h in ('Heading 1', 'Heading 2'):
    rp = d.styles[h].element.get_or_add_rPr()
    rp.remove(rp.find(qn('w:rFonts')))
    d.styles[h].font.name = 'Times New Roman'
s = d.styles.add_style('MucCach', 1)
s.base_style = n
for name, nid, il in (('Heading 1', 1, 0), ('Heading 2', 1, 1), ('MucCach', 2, 0)):
    d.styles[name].element.get_or_add_pPr().insert(0, parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{il}"/><w:numId w:val="{nid}"/></w:numPr>'))


def para(text, style=None, ppr='', mark='', run=''):
    p = d.add_paragraph(style=style)
    pp = p._p.get_or_add_pPr()
    for x in parse_xml(f'<w:pPr {nsdecls("w")}>{ppr}' + (f'<w:rPr>{mark}</w:rPr>' if mark else '') + '</w:pPr>'):
        pp.append(x)
    r = p.add_run(text)
    if run:
        r._r.insert(0, parse_xml(f'<w:rPr {nsdecls("w")}>{run}</w:rPr>'))


L = lambda n_: f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{n_}"/></w:numPr>'
B = '<w:b/><w:bCs/>'
d.add_heading('Đề mục cấp một', 1)
d.add_heading('Lựa chọn giải pháp', 2)
para('Căn cứ lập tổng mức', 'MucCach', '<w:ind w:left="567" w:hanging="567"/>')
para('Mục đậm cả dấu đoạn', None, L(3), B + '<w:color w:val="0000FF"/><w:sz w:val="32"/>', B + '<w:color w:val="0000FF"/><w:sz w:val="32"/>')
para('Mục chỉ đậm chữ', None, L(3), '', B)
para('Mục thường', None, L(3))
para('Dấu gạch màu theo cấp', None, L(4), '<w:sz w:val="36"/>', '<w:sz w:val="36"/>')
d.save(sys.argv[1])
