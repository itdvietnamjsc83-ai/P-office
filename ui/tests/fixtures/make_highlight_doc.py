# Đoạn "Hà Nội, năm 2027" tô sáng theo nhiều cách Word ghi: w:highlight, w:shd, kiểu ký tự, theo dõi thay đổi, khung nội dung, trường, liên kết, đầu trang.
import sys, docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
d = docx.Document(); N = nsdecls('w'); B = '<w:b/>'
d.styles.element.append(parse_xml(f'<w:style {N} w:type="character" w:customStyle="1" w:styleId="ToVang"><w:name w:val="To Vang"/><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/></w:rPr></w:style>'))
d.styles.element.append(parse_xml(f'<w:style {N} w:type="character" w:customStyle="1" w:styleId="DauVang"><w:name w:val="Dau Vang"/><w:rPr><w:highlight w:val="yellow"/></w:rPr></w:style>'))
d.styles.element.append(parse_xml(f'<w:style {N} w:type="paragraph" w:customStyle="1" w:styleId="DoanVang"><w:name w:val="Doan Vang"/><w:rPr><w:highlight w:val="yellow"/></w:rPr></w:style>'))
R = lambda pr, t='năm 2027': f'<w:r><w:rPr>{pr}</w:rPr><w:t>{t}</w:t></w:r>'
HL, SH = '<w:highlight w:val="yellow"/>', '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'
cases = [
 R(B + HL), R(B + SH), R('<w:rStyle w:val="ToVang"/>' + B), R('<w:rStyle w:val="DauVang"/>' + B),
 '<w:ins w:id="5" w:author="An" w:date="2026-12-01T00:00:00Z">' + R(B + HL) + '</w:ins>',
 '<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>' + R(B + HL) + '</w:sdtContent></w:sdt>',
 f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE \\@ "yyyy" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{R(B + HL)}<w:r><w:fldChar w:fldCharType="end"/></w:r>',
 '<w:hyperlink w:anchor="x">' + R(B + HL) + '</w:hyperlink>', R(B + HL, 'năm ') + R('<w:i/>' + HL, '20') + R(B + HL, '27'), R(B + HL + SH),
]
for i, c in enumerate(cases): d.element.body.insert(i, parse_xml(f'<w:p {N}>' + R(B, f'{i}. Hà Nội, ') + c + '</w:p>'))
d.element.body.insert(len(cases), parse_xml(f'<w:p {N}><w:pPr><w:pStyle w:val="DoanVang"/></w:pPr>' + R(B, '10. Hà Nội, năm 2027') + '</w:p>'))
d.element.body.insert(len(cases) + 1, parse_xml(f'<w:p {N}><w:pPr>{SH}</w:pPr>' + R(B, '11. Hà Nội, năm 2027') + '</w:p>'))
d.save(sys.argv[1])
