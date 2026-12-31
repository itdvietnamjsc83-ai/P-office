"""Trang chiếu đủ loại đối tượng (tự dựng) để thử nút hiện đúng thứ đang chọn: tiêu đề, danh sách, hình có chữ, hình trống, nhóm, đường nối, ảnh, bảng."""
import sys, struct, zlib, io
from pptx import Presentation
from pptx.util import Pt, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
P = Presentation(); P.slide_width = Cm(33.867); P.slide_height = Cm(19.05)
s = P.slides.add_slide(P.slide_layouts[1]); s.shapes.title.text = 'Tiêu đề trang'
b = s.placeholders[1]; b.left, b.top, b.width, b.height = Cm(1), Cm(4), Cm(12), Cm(6)
b.text_frame.text = 'Mục một'; q = b.text_frame.add_paragraph(); q.text = 'Mục hai đậm'; q.runs[0].font.bold = True
def put(sh, text, al, sz, font, bold=False, it=False):
    sh.text_frame.text = text; p = sh.text_frame.paragraphs[0]; p.alignment = al; f = p.runs[0].font; f.size = Pt(sz); f.name = font; f.bold = bold; f.italic = it
def box(x, y, w, h, kind=MSO_SHAPE.RECTANGLE): return s.shapes.add_shape(kind, Cm(x), Cm(y), Cm(w), Cm(h))
put(box(14, 4, 5, 3), 'Hình phải', PP_ALIGN.RIGHT, 20, 'Arial', bold=True)
put(box(20, 4, 5, 3), 'Hình trái', PP_ALIGN.LEFT, 20, 'Arial', it=True)
box(26, 4, 5, 3, MSO_SHAPE.OVAL)
g = s.shapes.add_group_shape()
for i, (t, sz) in enumerate((('Con một', 16), ('Con hai', 24))): put(g.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(14 + 6 * i), Cm(8), Cm(5), Cm(2)), t, PP_ALIGN.CENTER, sz, 'Arial')
s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Cm(26), Cm(9), Cm(31), Cm(9))
raw = b''.join(b'\0' + b'\x3c\x81\xb5' * 40 for _ in range(30)); ch = lambda k, d: struct.pack('>I', len(d)) + k + d + struct.pack('>I', zlib.crc32(k + d))
s.shapes.add_picture(io.BytesIO(b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', 40, 30, 8, 2, 0, 0, 0)) + ch(b'IDAT', zlib.compress(raw)) + ch(b'IEND', b'')), Cm(1), Cm(12), Cm(6), Cm(4))
t = s.shapes.add_table(2, 2, Cm(14), Cm(12), Cm(14), Cm(4)).table
for r in range(2):
    for c in range(2): t.cell(r, c).text = f'Bảng {r + 1}{c + 1}'
P.save(sys.argv[1])
