"""Một tài liệu đủ loại đối tượng, kể cả đối tượng nằm trong đối tượng (tự dựng), để thử: chọn gì thì các nút theo đúng thứ đó (C24)."""
import sys, io, struct, zlib
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as VA
from docx.oxml import parse_xml
def png(w=60, h=40):
    raw = b''.join(b'\0' + b'\x30\x90\x60' * w for _ in range(h)); ch = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d))
    return io.BytesIO(b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + ch(b'IDAT', zlib.compress(raw)) + ch(b'IEND', b''))
d = Document(); s = d.styles['Normal']; s.font.name = 'Times New Roman'; s.font.size = Pt(13)
def P(c, text, al=None, b=False, i=False, u=False, f=None, z=None, st=None):
    p = c.add_paragraph(style=st) if st else c.add_paragraph(); r = p.add_run(text); r.bold = b; r.italic = i; r.underline = u
    if f: r.font.name = f
    if z: r.font.size = Pt(z)
    if al is not None: p.alignment = al
    return p
def fill(cell, text, **k): p = P(cell, text, **k); q = cell.paragraphs[0]; q._p.getparent().remove(q._p); return p
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"'
n = [100]
def sp(text, prst, clr, w, h, x=None, al='center', rpr=''):
    xf = f'<a:xfrm><a:off x="{x or 0}" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
    f = f'<a:solidFill><a:srgbClr val="{clr}"/></a:solidFill>' if clr else '<a:noFill/><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
    n[0] += 1; nv = f'<wps:cNvPr id="{n[0]}" name="h{n[0]}"/><wps:cNvSpPr/>' if x is not None else '<wps:cNvSpPr/>'
    return f'<wps:wsp>{nv}<wps:spPr>{xf}<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{f}</wps:spPr><wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="{al}"/></w:pPr><w:r><w:rPr>{rpr}</w:rPr><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr anchor="ctr"/></wps:wsp>'
def draw(p, body, w, h, kind):
    n[0] += 1; uri = f'http://schemas.microsoft.com/office/word/2010/wordprocessing{kind}'
    p._p.append(parse_xml(f'<w:r {W}><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{w}" cy="{h}"/><wp:docPr id="{n[0]}" name="Hình {n[0]}"/><a:graphic><a:graphicData uri="{uri}">{body}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'))
def grp(p, ts, w, h, rpr=''):
    k = len(ts); cw = w // k; body = ''.join(sp(t, 'roundRect', c, cw - 90000, h, i * cw, rpr=rpr) for i, (t, c) in enumerate(ts))
    draw(p, f'<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/><a:chOff x="0" y="0"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm></wpg:grpSpPr>{body}</wpg:wgp>', w, h, 'Group')
P(d, 'Đoạn trái thường'); P(d, 'Đoạn giữa đậm', AL.CENTER, b=True, z=16); P(d, 'Đoạn phải nghiêng', AL.RIGHT, i=True, f='Arial')
P(d, 'Mục dấu đầu dòng', st='List Bullet'); P(d, 'Mục đánh số', st='List Number'); P(d, 'Đề mục lớn', st='Heading 1')
P(d, 'Trước hình', AL.CENTER, b=True)
p = d.add_paragraph(); p.alignment = AL.LEFT; grp(p, [('Yêu cầu', '4F81BD'), ('Khảo sát', 'C0504D')], 3600000, 700000, '<w:b/><w:sz w:val="28"/>')
p = d.add_paragraph(); p.alignment = AL.RIGHT; draw(p, sp('Hình tím', 'roundRect', '7030A0', 1800000, 600000, rpr='<w:i/><w:sz w:val="32"/>'), 1800000, 600000, 'Shape')
p = d.add_paragraph(); p.alignment = AL.CENTER; draw(p, sp('Hộp chữ', 'rect', '', 1800000, 500000, al='right', rpr='<w:u w:val="single"/>'), 1800000, 500000, 'Shape')
p = d.add_paragraph(); p.alignment = AL.RIGHT; p.add_run().add_picture(png(), width=Cm(3))
t = d.add_table(3, 3, style='Table Grid')
fill(t.cell(0, 0), 'Ô đậm giữa', al=AL.CENTER, b=True); fill(t.cell(0, 1), 'Ô đậm phải', al=AL.RIGHT, b=True); fill(t.cell(0, 2), 'Ô đậm trái', b=True, i=True)
fill(t.cell(1, 0), 'Ô gạch chấm', st='List Bullet'); fill(t.cell(1, 1), 'Ô thường'); fill(t.cell(1, 2), 'Ô cỡ lớn', z=20, f='Arial')
c = t.cell(2, 0); c.vertical_alignment = VA.CENTER; c.paragraphs[0].alignment = AL.RIGHT; c.paragraphs[0].add_run().add_picture(png(), width=Cm(2))
c = t.cell(2, 1); c.paragraphs[0].alignment = AL.CENTER; grp(c.paragraphs[0], [('Một', '9BBB59'), ('Hai', '8064A2')], 1500000, 400000)
c = t.cell(2, 2); k = c.add_table(1, 2); k.style = 'Table Grid'; fill(k.cell(0, 0), 'Bảng con', al=AL.CENTER, i=True); fill(k.cell(0, 1), 'Con hai', al=AL.CENTER, i=True)
P(d, 'Đoạn cuối tài liệu')
d.save(sys.argv[1])
