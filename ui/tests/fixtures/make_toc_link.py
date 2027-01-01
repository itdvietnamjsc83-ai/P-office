"""Mục lục có kiểu ký tự Hyperlink (xanh, gạch chân). Dấu mở trường TOC nằm chung đoạn với tiêu đề "MỤC LỤC" nên đọc như đoạn thường;
mục 3 dùng kiểu riêng dựa trên Hyperlink; thêm một đoạn có chữ mang kiểu ký tự riêng màu xanh (góp ý 26/12, tệp BCKTKT IDP trên DeX)."""
import sys

FIELD = len(sys.argv) < 3  # tham số thứ hai: bỏ hẳn trường TOC, chỉ còn các dòng liên kết
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

d = Document()
W = nsdecls('w')
S = d.styles.element
S.append(parse_xml(f'<w:style {W} w:type="character" w:styleId="Siuktni"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>'))
S.append(parse_xml(f'<w:style {W} w:type="character" w:customStyle="1" w:styleId="LkRieng"><w:name w:val="Lk rieng"/><w:basedOn w:val="Siuktni"/><w:rPr><w:b/></w:rPr></w:style>'))
S.append(parse_xml(f'<w:style {W} w:type="character" w:customStyle="1" w:styleId="ChuXanh"><w:name w:val="Chu xanh"/><w:rPr><w:color w:val="0000FF"/></w:rPr></w:style>'))
S.append(parse_xml(f'<w:style {W} w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/></w:style>'))
body = d.element.body
add = lambda x: body.insert(len(body) - 1, parse_xml(x))
fc = lambda t: f'<w:r><w:fldChar w:fldCharType="{t}"/></w:r>'
HEAD = fc('begin') + '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>' + fc('separate')
add(f'<w:p {W}><w:r><w:t>MỤC LỤC</w:t></w:r>{HEAD if FIELD else ""}</w:p>')
T = ['1. Thông tin chung', '2. Sự cần thiết đầu tư', '3. Đánh giá sự phù hợp']
for i, t in enumerate(T):
    rs = 'LkRieng' if i == 2 else 'Siuktni'
    add(f'<w:p {W}><w:pPr><w:pStyle w:val="TOC1"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9356"/></w:tabs></w:pPr><w:hyperlink w:anchor="_Toc10{i}" w:history="1"><w:r><w:rPr><w:rStyle w:val="{rs}"/></w:rPr><w:t>{t}</w:t></w:r><w:r><w:tab/></w:r>{fc("begin")}<w:r><w:instrText xml:space="preserve"> PAGEREF _Toc10{i} \\h </w:instrText></w:r>{fc("separate")}<w:r><w:t>1</w:t></w:r>{fc("end")}</w:hyperlink></w:p>')
if FIELD:
    add(f'<w:p {W}>{fc("end")}</w:p>')
add(f'<w:p {W}><w:r><w:t xml:space="preserve">Đoạn có </w:t></w:r><w:r><w:rPr><w:rStyle w:val="ChuXanh"/></w:rPr><w:t>chữ kiểu xanh</w:t></w:r><w:r><w:t xml:space="preserve"> ở giữa.</w:t></w:r></w:p>')
for i, t in enumerate(T):
    add(f'<w:p {W}><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="{i + 50}" w:name="_Toc10{i}"/><w:r><w:t>{t}</w:t></w:r><w:bookmarkEnd w:id="{i + 50}"/></w:p>')
d.save(sys.argv[1])
