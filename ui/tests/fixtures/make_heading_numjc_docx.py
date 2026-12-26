"""Heading 3 nối danh sách căn số PHẢI (lvlJc right); vài đề mục tự đặt danh sách khác căn TRÁI "%1.%2." (góp ý 26/12, tệp BCĐXCT)."""
import sys
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

d = Document()
num = d.part.numbering_part.element
for e in list(num):
    num.remove(e)


def lvl(i, text, jc, left, hang, pstyle=''):
    ps = f'<w:pStyle w:val="{pstyle}"/>' if pstyle else ''
    return f'<w:lvl w:ilvl="{i}"><w:start w:val="{3 if text == "%1." else 1}"/><w:numFmt w:val="decimal"/>{ps}<w:lvlText w:val="{text}"/><w:lvlJc w:val="{jc}"/><w:pPr><w:ind w:left="{left}" w:hanging="{hang}"/></w:pPr></w:lvl>'


for a, body in ((1, lvl(0, '1.%1', 'right', 786, 360, 'Heading3')), (2, lvl(0, '%1.', 'left', 400, 400) + lvl(1, '%1.%2.', 'left', 720, 720))):
    num.append(parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{a}"><w:multiLevelType w:val="multilevel"/>{body}</w:abstractNum>'))
for n in (1, 2):
    num.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{n}"><w:abstractNumId w:val="{n}"/></w:num>'))
st = d.styles['Heading 3'].element.get_or_add_pPr()
st.append(parse_xml(f'<w:numPr {nsdecls("w")}><w:numId w:val="1"/></w:numPr>'))
d.add_paragraph('Đoạn mở đầu sát lề trái để so vị trí.')
d.add_heading('Đề mục theo kiểu', 3)
for t in ('Dự kiến tổng mức đầu tư', 'Cơ cấu nguồn vốn đầu tư'):
    p = d.add_heading(t, 3)
    p._p.get_or_add_pPr().find(qn('w:pStyle')).addnext(parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr>'))
d.save(sys.argv[1])
