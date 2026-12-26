"""Tệp Word kiểu hồ sơ thiết kế thật (góp ý 18/12/2026, 8 tập thiết kế): đề mục dùng KIỂU RIÊNG (NTTH1/NTTH2) gắn danh sách
nhiều cấp qua w:lvl/w:pStyle (không phải Heading 1/2), kiểu NTTH2 chỉ ghi ilvl (numId kế thừa từ kiểu NTTH1); kiểu gạch đầu dòng
dựa trên List Paragraph có thụt riêng (thắng thụt của cấp danh sách); mục lục \\o "1-2" và danh mục hình \\t "Hinh,1".
Dùng: python3 make_style_list_docx.py out.docx"""
import sys
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt

out = sys.argv[1]
doc = Document()
st = doc.styles
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

def mk(name, sid, base=None, outline=None, numpr=None, ind=None, size=13, bold=False):
    s = st.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    s.element.set(qn('w:styleId'), sid)
    if base: s.base_style = st[base]
    s.font.size = Pt(size); s.font.bold = bold
    ppr = s.element.get_or_add_pPr()
    if numpr: ppr.append(parse_xml(f'<w:numPr {W}>{numpr}</w:numPr>'))
    if outline is not None: ppr.append(parse_xml(f'<w:outlineLvl {W} w:val="{outline}"/>'))
    if ind: ppr.append(parse_xml(f'<w:ind {W} {ind}/>'))
    return s

mk('NTTH1', 'NTTH1', outline=0, numpr='<w:numId w:val="7"/>', size=14, bold=True)
mk('NTTH2', 'NTTH2', base='NTTH1', outline=1, numpr='<w:ilvl w:val="1"/>', size=13, bold=True)
mk('Gach', 'Gach', base='List Paragraph', numpr='<w:numId w:val="8"/>', ind='w:left="567" w:hanging="283"')
mk('Hinh', 'Hinh', size=12)

# numbering.xml: abstract 30 (đề mục, cấp gắn kiểu), abstract 31 (gạch đầu dòng có thụt cấp 720/360 – bị kiểu Gach thắng)
numbering = doc.part.numbering_part.element
numbering.insert(0, parse_xml(f'''<w:abstractNum {W} w:abstractNumId="30"><w:multiLevelType w:val="multilevel"/>
  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="NTTH1"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>
  <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="NTTH2"/><w:lvlText w:val="%1.%2."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>
</w:abstractNum>'''))
numbering.insert(1, parse_xml(f'''<w:abstractNum {W} w:abstractNumId="31"><w:multiLevelType w:val="hybridMultilevel"/>
  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="-"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
</w:abstractNum>'''))
numbering.append(parse_xml(f'<w:num {W} w:numId="7"><w:abstractNumId w:val="30"/></w:num>'))
numbering.append(parse_xml(f'<w:num {W} w:numId="8"><w:abstractNumId w:val="31"/></w:num>'))

def field(p, instr):
    p._p.append(parse_xml(f'<w:r {W}><w:fldChar w:fldCharType="begin"/></w:r>'))
    p._p.append(parse_xml(f'<w:r {W}><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'))
    p._p.append(parse_xml(f'<w:r {W}><w:fldChar w:fldCharType="separate"/></w:r>'))
    p._p.append(parse_xml(f'<w:r {W}><w:t>Cập nhật mục lục</w:t></w:r>'))
    p._p.append(parse_xml(f'<w:r {W}><w:fldChar w:fldCharType="end"/></w:r>'))

doc.add_paragraph('MỤC LỤC')
field(doc.add_paragraph(), 'TOC \\o "1-2" \\h \\z \\u')
doc.add_paragraph('DANH MỤC HÌNH')
field(doc.add_paragraph(), 'TOC \\h \\z \\t "Hinh,1"')
doc.add_paragraph('Tổng quan', style='NTTH1')
doc.add_paragraph('Mục tiêu', style='NTTH2')
doc.add_paragraph('Nội dung thứ nhất của danh sách gạch đầu dòng', style='Gach')
doc.add_paragraph('Nội dung thứ hai', style='Gach')
doc.add_paragraph('Hình 1. Sơ đồ tổng thể', style='Hinh')
doc.add_paragraph('Phạm vi', style='NTTH2')
doc.add_paragraph('Giải pháp', style='NTTH1')
doc.add_paragraph('Kiến trúc', style='NTTH2')
doc.add_paragraph('Hình 2. Kiến trúc hệ thống', style='Hinh')
doc.add_paragraph('Đoạn văn thường.')
doc.save(out)
