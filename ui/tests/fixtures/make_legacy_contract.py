"""Tệp .doc kiểu hợp đồng (W161, W162): đoạn nền trắng/nền màu vắt trang, giãn dòng chính xác với chữ khác cỡ đoạn, kiểu có khoảng cách Tự động nhưng đoạn tắt đi,
viền trang, đường kẻ, chữ nhật, hộp chữ, nhóm hình, ảnh đầu trang, số trang bắt đầu từ 0, danh sách đánh lại số, lề ô riêng.
Chạy: python3 make_legacy_contract.py (cần soffice) → legacy/contract.docx, legacy/contract.doc"""
import os, subprocess, tempfile, shutil
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from PIL import Image
here = os.path.dirname(os.path.abspath(__file__)); out = os.path.join(here, 'legacy'); tmp = tempfile.mkdtemp()
NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word"'
d = Document(); st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(13)
rf = st.element.rPr.rFonts
for k in ('w:eastAsia', 'w:cs', 'w:hAnsi'): rf.set(qn(k), 'Times New Roman')
s = d.sections[0]; s.page_width, s.page_height = Cm(21), Cm(29.7); s.left_margin = Cm(3); s.right_margin = Cm(2); s.top_margin = s.bottom_margin = Cm(2)
def P(x): b = d.element.body; p = parse_xml(x.replace('<w:p>', f'<w:p {NS}>', 1)); b.insert(len(b) - 1, p); return p
def R(t, pr=''): return f'<w:r><w:rPr>{pr}</w:rPr><w:t xml:space="preserve">{t}</w:t></w:r>'
def vml(x): return f'<w:r><w:pict>{x}</w:pict></w:r>'
# kiểu có khoảng cách Tự động + chữ nghiêng; đoạn dùng kiểu này tắt khoảng cách Tự động
d.styles.element.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:customStyle="1" w:styleId="Can"><w:name w:val="Can cu"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/></w:pPr><w:rPr><w:i/></w:rPr></w:style>'))
P('<w:p><w:pPr><w:jc w:val="center"/></w:pPr>' + R('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', '<w:b/>') + '</w:p>')
P('<w:p><w:pPr><w:spacing w:before="60"/><w:jc w:val="center"/></w:pPr>' + vml('<v:line id="L1" style="position:absolute;z-index:1" from="150pt,6pt" to="310pt,6pt" strokeweight=".75pt"/>') + '</w:p>')
P('<w:p>' + vml('<v:rect id="R1" style="position:absolute;margin-left:10pt;margin-top:10pt;width:90pt;height:40pt;z-index:2" fillcolor="#ffff99" strokecolor="#c00000" strokeweight="1.5pt"/>') + R('Đoạn neo hình chữ nhật.') + '</w:p>')
P('<w:p>' + vml('<v:shape id="T1" type="#_x0000_t202" style="position:absolute;margin-left:300pt;margin-top:10pt;width:120pt;height:44pt;z-index:3" strokecolor="black"><v:textbox><w:txbxContent><w:p>' + R('Chữ trong hộp') + '</w:p></w:txbxContent></v:textbox></v:shape>') + R('Đoạn neo hộp chữ.') + '</w:p>')
P('<w:p>' + vml('<v:group id="G1" style="position:absolute;margin-left:120pt;margin-top:10pt;width:100pt;height:40pt;z-index:4" coordorigin="0,0" coordsize="1000,400"><v:oval style="position:absolute;left:0;top:0;width:400;height:400" fillcolor="#99ccff"/><v:rect style="position:absolute;left:600;top:0;width:400;height:400" fillcolor="#ccffcc"/></v:group>') + R('Đoạn neo nhóm hình.') + '</w:p>')
for i in range(3): P('<w:p>' + R(f'Dòng giữ chỗ {i + 1}.') + '</w:p>')
for i in range(4): P('<w:p><w:pPr><w:pStyle w:val="Can"/><w:spacing w:before="0" w:beforeAutospacing="0" w:after="0" w:afterAutospacing="0"/></w:pPr>' + R(f'Căn cứ số {i + 1}.', '' if i else '<w:i w:val="0"/>') + '</w:p>')
P(f'<w:p><w:pPr/><w:r><w:br w:type="page"/></w:r></w:p>')
SH = '<w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/><w:ind w:firstLine="720"/><w:jc w:val="both"/>'
TXT = 'Nhà thầu tư vấn phải thu thập các thông tin liên quan đến các vấn đề có thể ảnh hưởng đến tiến độ, giá hợp đồng hoặc trách nhiệm của Nhà thầu tư vấn theo hợp đồng trong việc thực hiện công việc tư vấn xây dựng. '
for i in range(16):
    fill = 'FFE699' if i == 7 else 'FFFFFF'
    P('<w:p><w:pPr>' + SH % fill + '</w:pPr>' + R(f'Khoản {i + 1}. ') + R(TXT * 2, '<w:sz w:val="28"/>' if i % 2 else '') + '</w:p>')
# ô có lề riêng, thụt bảng
t = d.add_table(rows=2, cols=3); t.style = 'Table Grid'
t._tbl.tblPr.append(parse_xml(f'<w:tblCellMar {NS}><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/></w:tblCellMar>'))
for i in range(6): t.cell(i // 3, i % 3).text = f'Ô {i + 1}'
for i in range(3): d.add_paragraph(f'Mục lần một {i + 1}', style='List Number')
img = os.path.join(tmp, 'a.png'); Image.new('RGB', (120, 40), (30, 120, 200)).save(img)
s.header.paragraphs[0].add_run().add_picture(img, width=Cm(2))
sp = s._sectPr
sp.append(parse_xml(f'<w:pgBorders {NS} w:offsetFrom="text"><w:top w:val="double" w:sz="6" w:space="4" w:color="auto"/><w:left w:val="double" w:sz="6" w:space="4" w:color="auto"/><w:bottom w:val="double" w:sz="6" w:space="4" w:color="auto"/><w:right w:val="double" w:sz="6" w:space="4" w:color="auto"/></w:pgBorders>'))
sp.append(parse_xml(f'<w:pgNumType {NS} w:start="0"/>'))
f = s.footer.paragraphs[0]; f.alignment = 1
for x in ('<w:fldChar w:fldCharType="begin"/>', '<w:instrText xml:space="preserve"> PAGE </w:instrText>', '<w:fldChar w:fldCharType="end"/>'): f._p.append(parse_xml(f'<w:r {NS}>{x}</w:r>'))
p = os.path.join(tmp, 'contract.docx'); d.save(p); shutil.copy(p, out)
subprocess.run(['soffice', '--headless', '--convert-to', 'doc:MS Word 97', '--outdir', out, p], check=True, stdout=subprocess.DEVNULL)
