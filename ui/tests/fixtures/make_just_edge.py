# Tệp thử luật co dòng căn đều sát ngưỡng, chú thích ghi "(số)" có hai dòng, viền trang dày–mảnh.
#   python3 make_just_edge.py <ra.docx> <JSON [[chữ, bề rộng dòng pt], …]>   (mỗi mục thành một đoạn thân bài và một ô bảng)
import json, re, sys, zipfile
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, Twips

d = Document(); n = d.styles['Normal']; n.font.name = 'Times New Roman'; n.font.size = Pt(13)
f = n.paragraph_format; f.space_before = f.space_after = Pt(0); f.line_spacing = 1.0; f.widow_control = False
s = d.sections[0]; s.page_width = Pt(595.3); s.page_height = Pt(841.9); s.left_margin = s.right_margin = Pt(60); s.top_margin = s.bottom_margin = Pt(60)
AREA = 475.3
s._sectPr.append(parse_xml('<w:pgBorders %s>%s</w:pgBorders>' % (nsdecls('w'), ''.join(
    f'<w:{k} w:val="{v}" w:sz="18" w:space="{p}" w:color="auto"/>' for k, v, p in (('top', 'thinThickMediumGap', 1), ('left', 'thinThickMediumGap', 4), ('bottom', 'thickThinMediumGap', 1), ('right', 'thickThinMediumGap', 4))))))
rows = json.loads(sys.argv[2])
for t, w in rows:
    p = d.add_paragraph(t); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; p.paragraph_format.right_indent = Twips(round((AREA - w) * 20))
for t, w in rows:
    tw = round(w * 20) + 216
    tb = d.add_table(rows=1, cols=1); tb.style = 'Table Grid'; tb.autofit = False
    q = tb._tbl.tblPr.find(qn('w:tblW'))
    if q is None: q = tb._tbl.tblPr.makeelement(qn('w:tblW'), {}); tb._tbl.tblPr.append(q)
    q.set(qn('w:type'), 'dxa'); q.set(qn('w:w'), str(tw))
    for g in tb._tbl.tblGrid: g.set(qn('w:w'), str(tw))
    c = tb.rows[0].cells[0]; c.width = Twips(tw); c.paragraphs[0].text = t; c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    d.add_paragraph('')
d.save(sys.argv[1])

# chế độ tương thích 15 + chú thích cuối trang
z = zipfile.ZipFile(sys.argv[1]); parts = {i.filename: z.read(i.filename) for i in z.infolist()}; z.close()
st = parts['word/settings.xml'].decode()
st = re.sub(r'<w:compat>.*?</w:compat>|<w:compat\s*/>', '', st, flags=re.S)
st = st.replace('</w:settings>', '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>')
parts['word/settings.xml'] = st.encode()
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
sup = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
parts['word/footnotes.xml'] = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r>{sup}<w:t>(</w:t></w:r><w:r>{sup}<w:footnoteRef/></w:r><w:r>{sup}<w:t>)</w:t></w:r><w:r><w:t xml:space="preserve"> Chú thích một</w:t></w:r></w:p><w:p><w:r><w:t>Dòng hai</w:t></w:r></w:p></w:footnote></w:footnotes>'''.encode()
x = parts['word/document.xml'].decode(); i = x.index('</w:p>')
parts['word/document.xml'] = (x[:i] + f'<w:r>{sup}<w:footnoteReference w:id="1"/></w:r>' + x[i:]).encode()
r = parts['word/_rels/document.xml.rels'].decode()
parts['word/_rels/document.xml.rels'] = r.replace('</Relationships>', '<Relationship Id="rIdFn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>').encode()
c = parts['[Content_Types].xml'].decode()
parts['[Content_Types].xml'] = c.replace('</Types>', '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>').encode()
with zipfile.ZipFile(sys.argv[1], 'w', zipfile.ZIP_DEFLATED) as o:
    for k, v in parts.items(): o.writestr(k, v)
