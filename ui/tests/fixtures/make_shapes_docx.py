# Tệp mẫu thể thức văn bản hành chính (NĐ 30/2020) có hình vẽ lưu ĐÚNG như Word:
#  - đường kẻ dưới tên cơ quan và dưới Tiêu ngữ: Word 2010+ (mc:AlternateContent → wps:wsp prst="line" + VML v:line dự phòng),
#    neo trong ô bảng (layoutInCell), vị trí theo cột/đoạn (posOffset)
#  - đường kẻ dưới trích yếu: VML kiểu cũ v:line (tệp chuyển từ .doc)
#  - đường kẻ dưới chức vụ ký: VML v:shape type #_x0000_t32 (Straight Arrow Connector của Word 2003)
#  - hộp văn bản "Mẫu số 01" (wps txbx, căn phải theo lề, cách mép trên trang), hộp "DỰ THẢO" VML v:rect + v:textbox
#  - nhóm hai đường (wpg:wgp) – đường đôi, hình chữ nhật tô màu, elip, mũi tên (tailEnd), hình nội dòng (wp:inline)
#  - con dấu: ảnh neo nằm sau chữ (behindDoc) đè lên chữ ký trong bảng ký tên
#  - đoạn có viền dưới (w:pBdr), chữ hoa bằng thuộc tính (w:caps), giãn ký tự, tab có dấu chấm dẫn
import sys, io
import docx
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lxml import etree

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
      'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" '
      'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
      'xmlns:w10="urn:schemas-microsoft-com:office:word"')
WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'
EMU = 12700  # 1 pt
did = [10]

def frag(xml):
    return etree.fromstring(f'<w:r {NS}><w:rPr><w:noProof/></w:rPr>{xml}</w:r>')

def anchor(inner, cx, cy, h, v, wrap='<wp:wrapNone/>', behind=0, name='Shape', z=251659264, uri=WPS):
    did[0] += 1
    return (f'<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="{z}" behindDoc="{behind}" '
            f'locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>{h}{v}'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap}'
            f'<wp:docPr id="{did[0]}" name="{name} {did[0]}"/><wp:cNvGraphicFramePr/>'
            f'<a:graphic><a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic></wp:anchor>')

def pos(axis, rel, off=None, align=None):
    t = 'positionH' if axis == 'h' else 'positionV'
    return f'<wp:{t} relativeFrom="{rel}">' + (f'<wp:align>{align}</wp:align>' if align else f'<wp:posOffset>{off}</wp:posOffset>') + f'</wp:{t}>'

def line_wsp(cx, cy=0, color='<a:schemeClr val="tx1"/>', w=6350, extra=''):
    return (f'<wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="{w}"><a:solidFill>{color}</a:solidFill>{extra}</a:ln></wps:spPr>'
            '<wps:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef>'
            '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></wps:style><wps:bodyPr/></wps:wsp>')

def word_line(par, xoff, yoff, cx, vml_from, vml_to):
    """Đường thẳng vẽ bằng Chèn › Hình dạng › Đường thẳng của Word 2016 (có VML dự phòng)."""
    a = anchor(line_wsp(cx), cx, 0, pos('h', 'column', xoff), pos('v', 'paragraph', yoff), name='Straight Connector')
    par._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{a}</w:drawing></mc:Choice><mc:Fallback><w:pict>'
                       f'<v:line id="Straight Connector {did[0]}" o:spid="_x0000_s10{did[0]}" style="position:absolute;z-index:251659264;visibility:visible;'
                       'mso-wrap-style:square;mso-position-horizontal:absolute;mso-position-horizontal-relative:text;mso-position-vertical:absolute;'
                       f'mso-position-vertical-relative:text" from="{vml_from}" to="{vml_to}" strokecolor="black [3213]" strokeweight=".5pt"><v:stroke joinstyle="miter"/></v:line>'
                       '</w:pict></mc:Fallback></mc:AlternateContent>'))

def build(path, seal_png):
    d = docx.Document()
    st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(14)
    st.paragraph_format.space_after = Pt(0); st.paragraph_format.line_spacing = 1.0
    sec = d.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = Mm(20), Mm(20), Mm(30), Mm(15)
    body = d.element.body

    # ---- hộp văn bản "Mẫu số 01" căn phải theo lề, cách mép trên trang 8 mm (đặt trong đoạn đầu)
    p0 = d.add_paragraph()
    tb = ('<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1080000" cy="288000"/></a:xfrm>'
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="lt1"/></a:solidFill>'
          '<a:ln w="6350"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></wps:spPr>'
          '<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>Mẫu số 01</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
          '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr></wps:wsp>')
    p0._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(tb, 1080000, 288000, pos("h", "margin", align="right"), pos("v", "page", 288000), name="Text Box")}</w:drawing></mc:Choice>'
                      '<mc:Fallback><w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/>'
                      '<v:shape id="Text Box 2" o:spid="_x0000_s1030" type="#_x0000_t202" style="position:absolute;margin-left:0;margin-top:22.7pt;width:85.05pt;height:22.7pt;z-index:251660288;mso-position-horizontal:right;mso-position-horizontal-relative:margin;mso-position-vertical-relative:page" fillcolor="white [3201]" strokeweight=".5pt">'
                      '<v:textbox><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>Mẫu số 01</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>'))

    # ---- bảng tiêu đề 2 cột không viền: tên cơ quan | Quốc hiệu, Tiêu ngữ
    t = d.add_table(rows=1, cols=2)
    t.autofit = False
    for i, wmm in enumerate([70, 95]):
        t.columns[i].width = Mm(wmm)
        t.rows[0].cells[i].width = Mm(wmm)
    c0, c1 = t.rows[0].cells
    p = c0.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('TỔNG CÔNG TY ABC'); r.font.size = Pt(13)
    p = c0.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('CÔNG TY XYZ'); r.bold = True; r.font.size = Pt(13)
    word_line(p, 720000, 228600, 1080000, '56.7pt,18pt', '141.75pt,18pt')
    p = c0.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.add_run('Số: 123/QĐ-XYZ').font.size = Pt(13)
    p = c1.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('Cộng hòa xã hội chủ nghĩa Việt Nam'); r.bold = True; r.font.size = Pt(12)
    r.font.all_caps = True
    p = c1.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('Độc lập - Tự do - Hạnh phúc'); r.bold = True; r.font.size = Pt(13)
    word_line(p, 900000, 228600, 2160000, '70.85pt,18pt', '240.95pt,18pt')
    p = c1.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('Hà Nội, ngày 07 tháng 11 năm 2026'); r.italic = True; r.font.size = Pt(13)

    d.add_paragraph()
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('QUYẾT ĐỊNH'); r.bold = True
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run('Về việc ban hành Quy chế làm việc'); r.bold = True
    # ---- VML kiểu cũ (tệp .doc chuyển sang): v:line theo from/to, vị trí tương đối đoạn
    p._p.append(frag('<w:pict><v:line id="_x0000_s1026" style="position:absolute;z-index:251661312;mso-position-horizontal-relative:text;mso-position-vertical-relative:text" '
                     'from="155.9pt,19.5pt" to="297.65pt,19.5pt" strokeweight=".5pt"/></w:pict>'))
    d.add_paragraph()
    p = d.add_paragraph('Căn cứ Luật Doanh nghiệp ngày 17 tháng 6 năm 2020;'); p.paragraph_format.first_line_indent = Mm(10); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p = d.add_paragraph('Theo đề nghị của Trưởng phòng Hành chính.'); p.paragraph_format.first_line_indent = Mm(10)
    # ---- đoạn có viền dưới, chữ giãn ký tự, tab có dấu chấm dẫn
    p = d.add_paragraph(); r = p.add_run('QUYẾT ĐỊNH:'); r.bold = True; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r._r.get_or_add_rPr().append(etree.fromstring('<w:spacing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:val="40"/>'))
    p = d.add_paragraph('Họ và tên người nhận:\t')
    p._p.get_or_add_pPr().append(etree.fromstring('<w:tabs xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tab w:val="right" w:leader="dot" w:pos="9071"/></w:tabs>'))
    p = d.add_paragraph('Đoạn có viền dưới như đường kẻ ngang.')
    p._p.get_or_add_pPr().append(etree.fromstring('<w:pBdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>'))

    # ---- hình khác: nhóm hai đường (đường đôi), chữ nhật tô màu, elip, mũi tên, hình nội dòng
    p = d.add_paragraph('Các hình vẽ khác:')
    grp = ('<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1440000" cy="38100"/><a:chOff x="0" y="0"/><a:chExt cx="1440000" cy="38100"/></a:xfrm></wpg:grpSpPr>'
           + line_wsp(1440000).replace('<a:off x="0" y="0"/>', '<a:off x="0" y="0"/>', 1)
           + line_wsp(1440000).replace('<a:off x="0" y="0"/>', '<a:off x="0" y="38100"/>', 1)
           + '</wpg:wgp>')
    p._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wpg"><w:drawing>{anchor(grp, 1440000, 38100, pos("h", "column", 2160000), pos("v", "paragraph", 120000), name="Group", uri=WPG)}</w:drawing></mc:Choice></mc:AlternateContent>'))
    rect = ('<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="450000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:prstDash val="dash"/></a:ln></wps:spPr>'
            '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>'
            '<wps:bodyPr rot="0" anchor="ctr"/></wps:wsp>')
    ell = ('<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="720000" cy="450000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></wps:spPr>'
           '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>'
           '<wps:bodyPr rot="0" anchor="ctr"/></wps:wsp>')
    p = d.add_paragraph('Hình chữ nhật, elip và mũi tên đặt cạnh nhau ở dòng này.')
    p._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(rect, 900000, 450000, pos("h", "column", 0), pos("v", "paragraph", 300000), name="Rectangle")}</w:drawing></mc:Choice></mc:AlternateContent>'))
    p._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(ell, 720000, 450000, pos("h", "column", 1260000), pos("v", "paragraph", 300000), name="Oval")}</w:drawing></mc:Choice></mc:AlternateContent>'))
    arrow = line_wsp(1080000, 0, '<a:srgbClr val="1F4E79"/>', 19050, '<a:tailEnd type="triangle"/>')
    p._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(arrow, 1080000, 0, pos("h", "column", 2340000), pos("v", "paragraph", 525000), name="Straight Arrow Connector")}</w:drawing></mc:Choice></mc:AlternateContent>'))
    for _ in range(3): d.add_paragraph()
    p = d.add_paragraph('Hình nội dòng ')
    inl = ('<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="360000" cy="180000"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
           '<wp:docPr id="90" name="Inline Rect"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="' + WPS + '">'
           '<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="360000" cy="180000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>'
           '<a:solidFill><a:srgbClr val="70AD47"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline>')
    p._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{inl}</w:drawing></mc:Choice></mc:AlternateContent>'))
    p.add_run(' giữa dòng chữ.')
    # ---- hộp "DỰ THẢO" VML kiểu cũ (v:rect + v:textbox), nằm trước chữ, cách lề trái 300pt
    p = d.add_paragraph()
    p._p.append(frag('<w:pict><v:rect id="_x0000_s1040" style="position:absolute;margin-left:300pt;margin-top:4pt;width:90pt;height:24pt;z-index:251662336;'
                     'mso-position-horizontal-relative:margin;mso-position-vertical-relative:text" strokecolor="red" strokeweight="1.5pt" filled="f">'
                     '<v:textbox inset="1pt,1pt,1pt,1pt"><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>DỰ THẢO</w:t></w:r></w:p></w:txbxContent></v:textbox>'
                     '<w10:wrap anchorx="margin"/></v:rect></w:pict>'))
    p.add_run('Đoạn có hộp DỰ THẢO kiểu cũ.')

    # ---- bảng ký tên 2 cột + con dấu nằm sau chữ
    d.add_paragraph()
    t2 = d.add_table(rows=1, cols=2)
    k0, k1 = t2.rows[0].cells
    for cell, a, b in ((k0, 'NƠI NHẬN', ''), (k1, 'GIÁM ĐỐC', 'Nguyễn Văn A')):
        p = cell.paragraphs[0]; r = p.add_run(a); r.bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if b else WD_ALIGN_PARAGRAPH.LEFT
        if b:
            for _ in range(4): cell.add_paragraph().alignment = WD_ALIGN_PARAGRAPH.CENTER
            p = cell.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run(b); r.bold = True
    # VML connector (Word 2003): đường ngắn dưới chức vụ ký
    p = k1.paragraphs[0]
    p._p.append(frag('<w:pict><v:shapetype id="_x0000_t32" coordsize="21600,21600" o:spt="32" o:oned="t" path="m,l21600,21600e" filled="f"><v:path arrowok="t" fillok="f" o:connecttype="none"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>'
                     '<v:shape id="_x0000_s1050" type="#_x0000_t32" style="position:absolute;margin-left:90pt;margin-top:19pt;width:60pt;height:0;z-index:251663360;mso-position-horizontal-relative:text;mso-position-vertical-relative:text" o:connectortype="straight"/></w:pict>'))
    # con dấu: chèn ảnh nội dòng bằng python-docx rồi đổi sang neo nằm sau chữ
    p = k1.paragraphs[1]
    run = p.add_run(); run.add_picture(seal_png, width=Mm(32))
    inline = run._r.find('.//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}inline')
    graphic = inline.find('{http://schemas.openxmlformats.org/drawingml/2006/main}graphic')
    ext = inline.find('{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent')
    cx, cy = ext.get('cx'), ext.get('cy')
    anc = etree.fromstring(f'<wp:anchor {NS} distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251664384" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
                           f'<wp:simplePos x="0" y="0"/>{pos("h", "column", 360000)}{pos("v", "paragraph", -120000)}<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
                           '<wp:docPr id="95" name="Con dau"/><wp:cNvGraphicFramePr/></wp:anchor>')
    anc.append(graphic)
    inline.getparent().replace(inline, anc)
    d.add_paragraph()
    d.save(path)

def seal():
    from PIL import Image, ImageDraw
    im = Image.new('RGBA', (240, 240), (0, 0, 0, 0)); g = ImageDraw.Draw(im)
    g.ellipse((6, 6, 234, 234), outline=(220, 30, 30, 220), width=10)
    g.ellipse((40, 40, 200, 200), outline=(220, 30, 30, 200), width=5)
    g.polygon([(120, 80), (130, 110), (162, 110), (136, 128), (146, 160), (120, 140), (94, 160), (104, 128), (78, 110), (110, 110)], fill=(220, 30, 30, 220))
    b = io.BytesIO(); im.save(b, 'PNG'); b.seek(0); return b

if __name__ == '__main__':
    build(sys.argv[1], seal())
