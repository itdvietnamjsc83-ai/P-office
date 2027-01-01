# Hai tệp để thử chép giữa hai tài liệu: cùng có kiểu "Chung" (cỡ khác nhau) và một ảnh; chỉ tệp nguồn có kiểu "Riêng",
# hai kiểu đánh số chung một danh sách nhiều cấp, bảng không viền.   python3 make_copy_pair.py <nguồn.docx> <đích.docx>
import sys, struct, zlib, io
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

def png(rgb):
    ck = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d))
    return io.BytesIO(b'\x89PNG\r\n\x1a\n' + ck(b'IHDR', struct.pack('>IIBBBBB', 8, 8, 8, 2, 0, 0, 0)) + ck(b'IDAT', zlib.compress((b'\0' + bytes(rgb) * 8) * 8)) + ck(b'IEND', b''))

def make(out, name, size, rgb, src):
    d = Document(); n = d.styles['Normal']; n.font.name = 'Times New Roman'; n.font.size = Pt(13)
    s = d.styles.add_style('Chung', WD_STYLE_TYPE.PARAGRAPH); s.font.size = Pt(size); s.quick_style = True
    if src:
        r = d.styles.add_style('Rieng', WD_STYLE_TYPE.PARAGRAPH); r.font.size = Pt(20); r.quick_style = True
        num = d.part.numbering_part.element
        a = parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="77"><w:multiLevelType w:val="multilevel"/>'
            '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Muc1"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl>'
            '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Muc2"/><w:lvlText w:val="%1.%2."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>')
        num.insert(0, a); num.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="77"><w:abstractNumId w:val="77"/></w:num>'))
        for k in (1, 2):
            m = d.styles.add_style(f'Muc{k}', WD_STYLE_TYPE.PARAGRAPH); m.quick_style = True; m.font.bold = True
            m.element.get_or_add_pPr().append(parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{k - 1}"/><w:numId w:val="77"/></w:numPr>'))
    d.add_paragraph(f'{name} đầu')
    if src: d.add_paragraph('Mục lớn', style='Muc1'); d.add_paragraph('Mục nhỏ', style='Muc2')
    d.add_paragraph(f'{name} kiểu chung', style='Chung')
    if src: d.add_paragraph('Đoạn kiểu riêng', style='Rieng')
    d.add_picture(png(rgb), width=Cm(3 if src else 2))
    if src:
        t = d.add_table(2, 2)
        for i, c in enumerate(t._cells): c.text = f'Ô {i + 1}'
    d.add_paragraph(f'{name} cuối')
    d.save(out)

make(sys.argv[1], 'Nguồn', 16, (255, 0, 0), True)
make(sys.argv[2], 'Đích', 12, (0, 0, 255), False)
