"""Tệp thử dòng vừa khít (24/12/2026): căn trái/giữa/phải, tên hình đánh số có tab, dấu cách liền nhau nằm ở nhiều run, dấu trang giữa chữ,
khổ giấy 11907 × 16839 twip, hàng có chiều cao tối thiểu ngắt qua trang trong tài liệu lề đối xứng.
   python3 make_line_fit.py <ra.docx> <JSON [[chữ, bề rộng dòng twip, căn], …]>   (mỗi mục: một đoạn thân bài + một ô bảng)"""
import json, re, sys, zipfile
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, Twips

AREA = 9000
d = Document(); n = d.styles['Normal']; n.font.name = 'Times New Roman'; n.font.size = Pt(13)
f = n.paragraph_format; f.space_before = f.space_after = Pt(0); f.line_spacing = 1.0; f.widow_control = False
s = d.sections[0]; s.page_width = Twips(11907); s.page_height = Twips(16839); s.left_margin = Twips(1701); s.right_margin = Twips(1206); s.top_margin = s.bottom_margin = Twips(1134)
s._sectPr.find(qn('w:pgMar')).set(qn('w:gutter'), '0')
body = d.element.body
def add(xml): body.insert(len(body) - 1, parse_xml(xml.replace('<w:p>', '<w:p %s>' % nsdecls('w'), 1) if xml.startswith('<w:p>') else xml.replace('<w:tbl>', '<w:tbl %s>' % nsdecls('w'), 1)))
run = lambda t: '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % t
BD = ''.join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="auto"/>' % k for k in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
rows = json.loads(sys.argv[2])
for t, w, jc in rows:
    add('<w:p><w:pPr><w:ind w:right="%d"/><w:jc w:val="%s"/></w:pPr>%s</w:p>' % (AREA - w, jc, run(t)))
for t, w, jc in rows:
    tw = w + 216
    add('<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/><w:tblBorders>%s</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="%d"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="%s"/></w:pPr>%s</w:p></w:tc></w:tr></w:tbl>' % (tw, BD, tw, tw, jc, run(t)))
    add('<w:p></w:p>')
# tên hình đánh số, căn giữa, tab sau số
add('<w:p><w:pPr><w:pStyle w:val="TenHinh"/></w:pPr>%s</w:p>' % run('Sơ đồ kết nối'))
# dấu cách ở ba run liền nhau; dấu trang nằm giữa một từ
add('<w:p>%s%s%s</w:p>' % (run('những '), run(' '), run(' hacker')))
add('<w:p>%s<w:bookmarkStart w:id="5" w:name="dau1"/><w:bookmarkEnd w:id="5"/>%s</w:p>' % (run('liền'), run('mạch')))
add('<w:p><w:bookmarkStart w:id="6" w:name="dau2"/><w:bookmarkEnd w:id="6"/></w:p>')
# hàng có chiều cao tối thiểu, ô căn giữa, ngắt qua trang
cell = lambda t, w: '<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>%s</w:tc>' % (w, ''.join('<w:p>%s</w:p>' % run(x) for x in t))
add('<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders>%s</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="4500"/></w:tblGrid>%s</w:tbl>' % (
    BD, ''.join('<w:tr><w:trPr><w:trHeight w:val="1500"/></w:trPr>%s%s</w:tr>' % (cell(['STT%d' % i], 1500), cell(['Hàng %d dòng %d' % (i, k) for k in range(1, 5)], 4500)) for i in range(1, 25))))
d.styles.element.append(parse_xml('<w:style %s w:type="paragraph" w:customStyle="1" w:styleId="TenHinh"><w:name w:val="Ten Hinh"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:numPr><w:numId w:val="77"/></w:numPr><w:jc w:val="center"/></w:pPr></w:style>' % nsdecls('w')))
d.save(sys.argv[1])

z = zipfile.ZipFile(sys.argv[1]); parts = {i.filename: z.read(i.filename) for i in z.infolist()}; z.close()
st = parts['word/settings.xml'].decode()
st = re.sub(r'<w:compat>.*?</w:compat>|<w:compat\s*/>', '', st, flags=re.S)
st = re.sub(r'(<w:settings[^>]*>)', r'\1<w:mirrorMargins/>', st, count=1)
parts['word/settings.xml'] = st.replace('</w:settings>', '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>').encode()
num = parts['word/numbering.xml'].decode()
ab = '<w:abstractNum w:abstractNumId="77"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="8"/><w:numFmt w:val="decimal"/><w:pStyle w:val="TenHinh"/><w:lvlText w:val="Hình %1:"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl></w:abstractNum>'
i = num.index('<w:abstractNum '); num = num[:i] + ab + num[i:]
parts['word/numbering.xml'] = num.replace('</w:numbering>', '<w:num w:numId="77"><w:abstractNumId w:val="77"/></w:num></w:numbering>').encode()
with zipfile.ZipFile(sys.argv[1], 'w', zipfile.ZIP_DEFLATED) as o:
    for k, v in parts.items(): o.writestr(k, v)
