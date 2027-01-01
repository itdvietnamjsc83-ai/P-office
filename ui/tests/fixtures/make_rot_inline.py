"""Ảnh cùng dòng xoay 270° (sơ đồ ngang đặt dọc trang) như báo cáo NCKT 284 trang: wp:extent là cỡ TRƯỚC khi xoay, rộng hơn vùng chữ."""
import io
import struct
import sys
import zlib
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Mm


def png(w, h):
    ch = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d))
    return io.BytesIO(b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + ch(b'IDAT', zlib.compress((b'\0' + b'\x5b\x9b\xd5' * w) * h)) + ch(b'IEND', b''))


d = Document()
s = d.sections[0]
s.page_width, s.page_height = Mm(210), Mm(297)
s.left_margin, s.right_margin, s.top_margin, s.bottom_margin = Mm(30), Mm(20), Mm(20), Mm(20)
for i in range(6):
    d.add_paragraph(f'Đoạn trước {i + 1}')
for k, (w, h) in enumerate(((230, 120), (100, 50))):
    p = d.add_paragraph()
    p.add_run().add_picture(png(23, 12), Mm(w), Mm(h))
    p._p.find('.//' + qn('a:xfrm')).set('rot', '16200000')
    d.add_paragraph(f'Đoạn sau ảnh {k + 1}')
d.save(sys.argv[1])
