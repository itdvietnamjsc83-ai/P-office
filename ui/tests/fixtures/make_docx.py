# -*- coding: utf-8 -*-
"""Sinh tệp DOCX mẫu nhiều thành phần để kiểm thử bộ đọc/ghi của P.Office Writer.
Chạy: python3 make_docx.py  → sample1.docx (cùng thư mục)"""
import io, os, copy
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
doc = Document()
st = doc.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(13)
st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
st.paragraph_format.space_after = Pt(6); st.paragraph_format.line_spacing = 1.15
doc.core_properties.title = 'Tài liệu mẫu P.Office'

sec = doc.sections[0]
sec.page_width = Mm(210); sec.page_height = Mm(297)
sec.top_margin = Cm(2); sec.bottom_margin = Cm(2); sec.left_margin = Cm(3); sec.right_margin = Cm(1.5)
sec.header_distance = Cm(1); sec.footer_distance = Cm(1)

def add_field(par, instr, text='1'):
    r = par.add_run()
    for t, extra in (('begin', None), ('instr', instr), ('separate', None), ('text', text), ('end', None)):
        if t == 'instr':
            e = OxmlElement('w:instrText'); e.set(qn('xml:space'), 'preserve'); e.text = f' {extra} '
            r2 = par.add_run(); r2._r.append(e)
        elif t == 'text':
            par.add_run(extra)
        else:
            e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), t)
            r2 = par.add_run(); r2._r.append(e)

# đầu/chân trang: trái – giữa – phải bằng tab
hp = sec.header.paragraphs[0]; hp.text = 'Công ty ABC\tKế hoạch 2026\t'; hp.add_run('Mật')
fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER; fp.add_run('Trang '); add_field(fp, 'PAGE'); fp.add_run('/'); add_field(fp, 'NUMPAGES')

# tiêu đề và đề mục
doc.add_paragraph('KẾ HOẠCH TRIỂN KHAI 2026', style='Title')
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('Phiên bản dự thảo'); r.italic = True; r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

# mục lục (trường TOC có kết quả)
tocp = doc.add_paragraph()
add_field(tocp, 'TOC \\o "1-3" \\h \\z \\u', 'Mục tiêu .......... 1')

doc.add_heading('1. Mục tiêu', level=1)
p = doc.add_paragraph('Đoạn thường có ')
p.add_run('chữ đậm').bold = True; p.add_run(', ')
p.add_run('nghiêng').italic = True; p.add_run(', ')
p.add_run('gạch chân').underline = True; p.add_run(', ')
r = p.add_run('màu đỏ cỡ 16'); r.font.color.rgb = RGBColor(0xC0, 0, 0); r.font.size = Pt(16)
p.add_run(', ')
r = p.add_run('tô sáng'); r.font.highlight_color = WD_COLOR_INDEX.YELLOW
p.add_run(', ')
r = p.add_run('phông Arial'); r.font.name = 'Arial'; r._r.rPr.rFonts.set(qn('w:hAnsi'), 'Arial')
p.add_run(' và chỉ số H'); r = p.add_run('2'); r.font.subscript = True; p.add_run('O, x'); r = p.add_run('2'); r.font.superscript = True; p.add_run('.')
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
p.paragraph_format.first_line_indent = Cm(1.27)

p = doc.add_paragraph('Đoạn căn phải, thụt lề trái 2 cm, cách trên 12 pt.')
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p.paragraph_format.left_indent = Cm(2); p.paragraph_format.space_before = Pt(12)

doc.add_heading('1.1. Danh sách', level=2)
for t in ['Gạch đầu dòng một', 'Gạch đầu dòng hai']:
    doc.add_paragraph(t, style='List Bullet')
for t in ['Bước một', 'Bước hai', 'Bước ba']:
    doc.add_paragraph(t, style='List Number')
doc.add_paragraph('Mục con cấp hai', style='List Number 2')

doc.add_heading('1.1.1. Liên kết, dấu trang và nhận xét', level=3)
p = doc.add_paragraph('Xem thêm tại ')
# hyperlink ngoài
part = doc.part
rid = part.relate_to('https://example.com/poffice', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
h = OxmlElement('w:hyperlink'); h.set(qn('r:id'), rid)
nr = OxmlElement('w:r'); rpr = OxmlElement('w:rPr'); rs = OxmlElement('w:rStyle'); rs.set(qn('w:val'), 'Hyperlink'); rpr.append(rs); nr.append(rpr)
t = OxmlElement('w:t'); t.text = 'trang web P.Office'; nr.append(t); h.append(nr); p._p.append(h)
p.add_run(' và ')
# dấu trang + liên kết trong
bs = OxmlElement('w:bookmarkStart'); bs.set(qn('w:id'), '7'); bs.set(qn('w:name'), 'muc_bang'); p._p.append(bs)
p.add_run('bảng bên dưới')
be = OxmlElement('w:bookmarkEnd'); be.set(qn('w:id'), '7'); p._p.append(be)
p.add_run('.')
pc = doc.add_paragraph('Câu này có nhận xét của người duyệt.')
doc.add_comment(pc.runs, text='Cần bổ sung số liệu.', author='Lê Chi', initials='LC')

# theo dõi thay đổi: chèn và xóa
p = doc.add_paragraph('Tiến độ dự kiến ')
ins = OxmlElement('w:ins'); ins.set(qn('w:id'), '101'); ins.set(qn('w:author'), 'Nguyễn An'); ins.set(qn('w:date'), '2026-12-14T09:20:00Z')
r = OxmlElement('w:r'); t = OxmlElement('w:t'); t.set(qn('xml:space'), 'preserve'); t.text = 'sáu tháng '; r.append(t); ins.append(r); p._p.append(ins)
dl = OxmlElement('w:del'); dl.set(qn('w:id'), '102'); dl.set(qn('w:author'), 'Trần Bình'); dl.set(qn('w:date'), '2026-12-14T10:05:00Z')
r = OxmlElement('w:r'); t = OxmlElement('w:delText'); t.set(qn('xml:space'), 'preserve'); t.text = 'một năm '; r.append(t); dl.append(r); p._p.append(dl)
p.add_run('kể từ ngày ký.')

# ngắt trang
doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

doc.add_heading('2. Bảng và hình', level=1)
tbl = doc.add_table(rows=4, cols=3); tbl.style = 'Table Grid'; tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr = tbl.rows[0].cells
for i, t in enumerate(['Hạng mục', 'Thời gian', 'Phụ trách']):
    hdr[i].text = t; hdr[i].paragraphs[0].runs[0].bold = True
    sh = OxmlElement('w:shd'); sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), 'D9E2F3'); hdr[i]._tc.get_or_add_tcPr().append(sh)
rows = [('Khảo sát', 'Tháng 1', 'An'), ('Thiết kế', 'Tháng 2', 'Bình'), ('Xây dựng', 'Tháng 3–6', 'Chi')]
for ri, row in enumerate(rows, 1):
    for ci, t in enumerate(row): tbl.rows[ri].cells[ci].text = t
# gộp ô: cột Phụ trách hàng 2-3
a = tbl.cell(2, 2); b = tbl.cell(3, 2); a.merge(b); a.text = 'Bình, Chi'
for ci, w in enumerate([Cm(5), Cm(4), Cm(4)]):
    for cell in tbl.columns[ci].cells: cell.width = w
# hàng tiêu đề lặp
trPr = tbl.rows[0]._tr.get_or_add_trPr(); th = OxmlElement('w:tblHeader'); trPr.append(th)

doc.add_paragraph('Bảng 1. Tiến độ', style='Caption')

# ảnh PNG sinh bằng PIL
img = Image.new('RGB', (240, 120), (60, 129, 181)); d = ImageDraw.Draw(img); d.rectangle([20, 20, 220, 100], outline=(255, 255, 255), width=4)
buf = io.BytesIO(); img.save(buf, format='PNG'); buf.seek(0)
doc.add_picture(buf, width=Cm(6))
doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_paragraph('Hình 1. Minh họa', style='Caption')

# chú thích cuối trang: thêm thủ công phần footnotes
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
fn_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
          '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
          '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
          '<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Nguồn: Phòng Kế hoạch.</w:t></w:r></w:p></w:footnote>'
          '</w:footnotes>').encode('utf-8')
fn_part = Part(PackURI('/word/footnotes.xml'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml', fn_xml, doc.part.package)
doc.part.relate_to(fn_part, RT.FOOTNOTES)
p = doc.add_paragraph('Số liệu lấy từ báo cáo quý')
r = OxmlElement('w:r'); rpr = OxmlElement('w:rPr'); va = OxmlElement('w:vertAlign'); va.set(qn('w:val'), 'superscript'); rpr.append(va); r.append(rpr)
fr = OxmlElement('w:footnoteReference'); fr.set(qn('w:id'), '1'); r.append(fr); p._p.append(r)
p.add_run('.')

# section ngang, tiếp theo trang mới
new = doc.add_section()
new.orientation = WD_ORIENT.LANDSCAPE; new.page_width = Mm(297); new.page_height = Mm(210)
doc.add_heading('3. Phụ lục (trang ngang)', level=1)
p = doc.add_paragraph('Đoạn trong section ngang, giãn dòng đôi.'); p.paragraph_format.line_spacing = 2
# biểu đồ giả lập: hình vẽ (shape) qua mc:AlternateContent để kiểm tra "giữ nguyên"
ac = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">'
      '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1800000" cy="720000"/><wp:docPr id="99" name="Hộp văn bản 1"/>'
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="720000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
      '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Chữ trong hộp văn bản</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>'
      '</mc:Choice><mc:Fallback><w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/></mc:Fallback></mc:AlternateContent>')
from lxml import etree
p = doc.add_paragraph('Hộp văn bản: ')
r = OxmlElement('w:r'); r.append(etree.fromstring(ac)); p._p.append(r)

doc.save(os.path.join(HERE, 'sample1.docx'))
print('ok sample1.docx')
