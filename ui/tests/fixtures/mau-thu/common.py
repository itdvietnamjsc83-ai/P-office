"""Hàm dùng chung cho bộ tệp mẫu vận hành thử (22/12/2026): XML thô cho phần python-docx không có (trường, hình, hộp chữ, section…)."""
import io
from docx.oxml.ns import qn
from lxml import etree
from PIL import Image, ImageDraw

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
      'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"')
WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
EMU_CM = 360000
_id = [100]

LOREM = ('Dự án chuyển đổi số được triển khai nhằm nâng cao hiệu quả quản lý, điều hành và cung cấp dịch vụ công trực tuyến '
         'cho người dân, doanh nghiệp; bảo đảm kết nối, chia sẻ dữ liệu giữa các hệ thống thông tin theo khung kiến trúc '
         'Chính phủ điện tử, an toàn thông tin theo cấp độ và tiết kiệm chi phí đầu tư.')
PANGRAM = 'Tiếng Việt: Ăn quả nhớ kẻ trồng cây – ĐƯỜNG ĐI KHÓ ƯỚC Ỡ Ẫ Ợ ỷ ỹ; số 0123456789; ký hiệu ©®™ € ± × ÷ ≤ ≥ ≠ → ∑ √ ∞ ½ ¾ §.'


def el(xml):
    return etree.fromstring(xml.replace('<ROOT', f'<w:root {NS}').replace('</ROOT>', '</w:root>'))[0] if xml.startswith('<ROOT') else etree.fromstring(xml)


def run_xml(inner):
    return etree.fromstring(f'<w:r {NS}>{inner}</w:r>')


def add_field(par, instr, cached='1'):
    """Trường Word (PAGE, NUMPAGES, TOC…) dạng fldChar có giá trị lưu sẵn."""
    p = par._p
    p.append(run_xml('<w:fldChar w:fldCharType="begin"/>'))
    p.append(run_xml(f'<w:instrText xml:space="preserve"> {instr} </w:instrText>'))
    p.append(run_xml('<w:fldChar w:fldCharType="separate"/>'))
    p.append(run_xml(f'<w:t>{cached}</w:t>'))
    p.append(run_xml('<w:fldChar w:fldCharType="end"/>'))


def png(w, h, color, text='', border=(30, 30, 30)):
    im = Image.new('RGB', (w, h), color)
    d = ImageDraw.Draw(im)
    d.rectangle([0, 0, w - 1, h - 1], outline=border, width=3)
    for i in range(0, w, 40):
        d.line([(i, 0), (i, h)], fill=tuple(max(0, c - 25) for c in color))
    d.ellipse([w // 4, h // 4, 3 * w // 4, 3 * h // 4], outline=(200, 30, 30), width=4)
    if text:
        d.text((10, 10), text, fill=(0, 0, 0))
    b = io.BytesIO(); im.save(b, 'PNG'); b.seek(0)
    return b


def _anchor(inner, cx, cy, h, v, wrap, behind=0, uri=WPS, name='Shape'):
    _id[0] += 1
    return (f'<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="{251659264 + _id[0]}" '
            f'behindDoc="{behind}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>{h}{v}'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>{wrap}'
            f'<wp:docPr id="{_id[0]}" name="{name} {_id[0]}"/><wp:cNvGraphicFramePr/>'
            f'<a:graphic><a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic></wp:anchor>')


def posH(rel, off=None, align=None):
    return f'<wp:positionH relativeFrom="{rel}">' + (f'<wp:align>{align}</wp:align>' if align else f'<wp:posOffset>{off}</wp:posOffset>') + '</wp:positionH>'


def posV(rel, off=None, align=None):
    return f'<wp:positionV relativeFrom="{rel}">' + (f'<wp:align>{align}</wp:align>' if align else f'<wp:posOffset>{off}</wp:posOffset>') + '</wp:positionV>'


WRAPS = {
    'square': '<wp:wrapSquare wrapText="bothSides"/>',
    'tight': '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>',
    'topbottom': '<wp:wrapTopAndBottom/>',
    'none': '<wp:wrapNone/>',
}


def float_picture(doc, par, stream, cx_cm, cy_cm, wrap='square', h=None, v=None, behind=0):
    """Ảnh nổi (wp:anchor) – dựng ảnh nội dòng bằng python-docx rồi đổi inline → anchor."""
    run = par.add_run()
    run.add_picture(stream, width=int(cx_cm * EMU_CM), height=int(cy_cm * EMU_CM))
    inline = run._r.find('.//' + qn('wp:inline'))
    graphic = inline.find(qn('a:graphic'))
    cx, cy = int(cx_cm * EMU_CM), int(cy_cm * EMU_CM)
    xml = _anchor('', cx, cy, h or posH('column', 0), v or posV('paragraph', 0), WRAPS[wrap] if not behind else WRAPS['none'], behind, name='Picture')
    anc = etree.fromstring(f'<w:drawing {NS}>{xml}</w:drawing>')[0]
    g = anc.find(qn('a:graphic')); anc.replace(g, graphic)
    inline.getparent().replace(inline, anc)
    return run


def shape(par, prst, cx_cm, cy_cm, fill='4472C4', line='1F3864', text=None, wrap='none', h=None, v=None, behind=0, tail=False):
    cx, cy = int(cx_cm * EMU_CM), int(cy_cm * EMU_CM)
    fill_x = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else '<a:noFill/>'
    ln = f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill>' + ('<a:tailEnd type="triangle"/>' if tail else '') + '</a:ln>'
    tx = ''
    if text:
        tx = ('<wps:txbx><w:txbxContent>' + ''.join(f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="000000"/><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">{t}</w:t></w:r></w:p>' for t in text.split('\n')) + '</w:txbxContent></wps:txbx>')
    cnv = '<wps:cNvCnPr/>' if prst in ('line', 'straightConnector1') else '<wps:cNvSpPr/>'
    inner = (f'<wps:wsp>{cnv}<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>'
             f'{fill_x}{ln}</wps:spPr>{tx}<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="ctr"><a:noAutofit/></wps:bodyPr></wps:wsp>')
    a = _anchor(inner, cx, cy, h or posH('column', 0), v or posV('paragraph', 0), WRAPS[wrap], behind)
    par._p.append(etree.fromstring(f'<w:r {NS}><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{a}</w:drawing></mc:Choice>'
                                   f'<mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>'))


def set_cols(section, n, space_cm=1.0, sep=False):
    sp = section._sectPr
    for c in sp.findall(qn('w:cols')):
        sp.remove(c)
    c = etree.SubElement(sp, qn('w:cols'))
    c.set(qn('w:num'), str(n)); c.set(qn('w:space'), str(int(space_cm * 567)))
    if sep:
        c.set(qn('w:sep'), '1')


def shade(cell_or_par, fill):
    tcPr = cell_or_par._tc.get_or_add_tcPr()
    s = etree.SubElement(tcPr, qn('w:shd')); s.set(qn('w:val'), 'clear'); s.set(qn('w:color'), 'auto'); s.set(qn('w:fill'), fill)


def ppr_xml(par, xml):
    pPr = par._p.get_or_add_pPr()
    pPr.append(etree.fromstring(f'<w:x {NS}>{xml}</w:x>')[0])


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    etree.SubElement(trPr, qn('w:tblHeader'))


def cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    etree.SubElement(trPr, qn('w:cantSplit'))
